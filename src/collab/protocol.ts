/**
 * Wire protocol between collaboration clients and a hub (sequencer).
 *
 * The hub is format-agnostic: it assigns a global sequence number to every
 * batch of operations, stores the log and relays presence. All transformation
 * and conflict handling happens in the clients, deterministically, so every
 * client that applies the log ends up with the same document.
 */

/**
 * The revision of the operations a client speaks: raised when operations change so that a client from before cannot
 * apply them, or would hold another document after them. A room's copies all speak one revision, the highest that
 * joined it (see `CollabHub`): a client of a lower one is refused, and told to load the newer editor.
 *
 * - 1: XLSX and PPTX operations carry their content (a slide's text as paragraphs, what an undo takes back), comments
 *   are kept as the file gives them back
 * - 2: the automatic dates of a PPT or ODP file are converted to fields that say when the file was saved, not when it
 *   was opened, and footers and fields of notes they lost before are in them (each copy converts the upload itself);
 *   a change of a DOCX table leaves the paragraphs in its cells to each copy, and says where the text of a paragraph it
 *   cut or joined went, and an edit names the section breaks it replaces
 * - 3: a cell edit says what each of its cells was read as where it was typed (a number and its format, a boolean, an
 *   error, text, a formula), with the forms Excel reads (times, dates, a leading apostrophe), and nothing of it is read
 *   again; an array formula written over whole is gone, so a formula typed later in its first cell fills that cell
 *   only, and an edit that would cut through an array, a table or a PivotTable is refused where it is made; a
 *   presentation notes what is deleted from a slide and its saves leave that out, a copy of a slide does not take it
 *   along, and a new shape does not take a deleted one's id
 * - 4: cells cut and pasted take along what says where they are (defined names, conditional formats, data validations,
 *   links, comments, the cells charts draw); a sort takes the links of its rows with them; a deleted sheet is taken
 *   out of charts, conditional formats, sparklines and links; a conditional format's threshold that names a cell
 *   follows it whatever its type
 * - 5: a header cell of a table written renames the column, in the table and in all that names it, and holds text; rows
 *   and columns inserted or deleted change the table's counts, filter, sort and formulas, and a table with no cells
 *   left is gone
 * - 6: a clear, fill, paste, format or replacement leaves the rows a filter hides as they are, and says which they were
 *   (`skip`); a sort leaves rows hidden by hand in place too, and takes the data validations of its rows with them
 * - 7: in a presentation a duplicated slide takes its speaker notes, and a duplicated chart or diagram parts of its own;
 *   a shape inside `mc:AlternateContent` is moved, deleted and edited; a table or chart is not turned; a line's weight
 *   or dash writes no colour of its own; an equation is an item of a text, as a field is, and text operations carry it
 * - 8: rows or columns deleted through the first cell of a conditional format write its formulas for the first cell
 *   left, where they became `#REF!`
 * - 9: the filter of a table hides rows from commands as the sheet's does, and `SUBTOTAL` takes a hidden row of a table
 *   for filtered out only where the table has a filter; a row inserted above a totals row is in the table's filter
 * - 10: a Markdown file opens as another document (it is read as CommonMark: other paragraphs, so other paragraph ids).
 *   The history of a Markdown room made before cannot be applied to it: see `MARKDOWN_REV`
 * - 11: a duplicated sheet takes links, printer settings, the background picture and its local names; a 3-D reference
 *   goes on when an end sheet is deleted; a form control's anchors follow rows and columns; an undated comment is
 *   written without an empty date; an operation on a deleted sheet does nothing to the one that took its name
 * - 12: a shared undo of a spreadsheet or a presentation follows the rows, columns and sheets or slides changed since
 *   (`revert` says `follows`)
 * - 13: the first resize of a diagram notes on its frame the size its saved drawing was laid out for
 * - 14: a formula typed that works on an array where one value goes is a dynamic array formula; `IFS`, `SWITCH`,
 *   `LOOKUP`, `INDEX` and `OFFSET` work on each element of an array; `INDIRECT` reads names and structured
 *   references; a rename of a sheet computes the formulas computed at every change; a sort refuses what a formula fills only
 *   where it is made, and empties and fills again what one has filled wherever it is applied
 * - 15: an undo or a redo takes no cell for an empty one without a format, and leaves a format an empty cell was given
 * - 16: a row or a column inserted takes the formats and the height or width of the one above it or to its left
 * - 17: a link of a document to a place in it (`#name`) is written as `w:anchor`, not as an address outside; a relative
 *   link of an OpenDocument text is read from the folder of the file (each copy converts the upload itself)
 * - 18: a note of an OpenDocument text with a label of its own begins with it, where it began with a number (each copy
 *   converts the upload itself)
 * - 24: the text of a shape that grows to it carries the size it takes (`size`), and the shape gets it
 * - 25: a table grows by an operation of its own (`sheet` op `table`), made where a cell was typed beside it; taking a
 *   growth back gives up only what it took, and keeps a column a formula names
 * - 26: an RTF file opens as another document (text, fields, paragraphs and tables of it that were misread or
 *   dropped), so an operation made against the old reading does not fit the new one
 * - 27: more characters of Wingdings are read as Unicode in an RTF file, some of them as others than before (each copy
 *   converts the upload itself)
 * - 28: a table of a document whose grid held only placeholders gets a grid, and widths of its cells, with the first change
 * - 29: Replace works on a percentage as it is shown and typed (150%), not on the number held for it (1.5)
 * - 30: a text of several lines gives its row no height under what the largest font of the row needs
 * - 31: a circular reference is iterated (`calcPr iterate`, from zero in a room) or shows 0, where it was `#REF!`; what
 *   is in one follows from the references the formulas ask for, a spill's cells being its formula's: a circle through one
 *   shows 0 and is never iterated; a sheet added, duplicated, moved or renamed computes what reads sheets by their order
 *   again, and a duplicated one all its formulas
 * - 32: the data validations a sheet keeps in its extension list are read: a list set or removed on their cells takes
 *   those cells out of them, where it left them and put its own beside them
 * - 33: another paper size of a document leaves its landscape sections landscape (and portrait ones portrait)
 * - 34: bold (or another toggle property) of a character style over a paragraph style that is bold too is written on the
 *   run of a DOC, RTF or OpenDocument text, where Word turns it off (each copy converts the upload itself)
 * - 35: a DOC or RTF file opens with all its drawings (lines, shapes, fills, groups, watermarks), so as other blocks
 *   than before
 * - 36: a DOC or RTF file opens as another document (comments, fields without a result, table and section settings
 *   and embedded objects that were dropped), so an operation made against the old reading may not fit the new one; an
 *   edit of a VML picture is written, and a replaced picture loses the old one's cut
 * - 37: a fill goes on with names of days and months, quarters, ordinals and dates whole months apart (`names`: those
 *   of the language it was made in)
 * - 38: rows frozen in a sheet that was scrolled are the ones from its first row in view on, and freezing others writes
 *   the view as not scrolled
 * - 39: a CSV or text file in Windows-1252 with Italian or Catalan words such as `può` is not read as Vietnamese (each
 *   copy reads the upload itself)
 * - 40: the sheet of an opened CSV file is called what an import and a rename would call it: an apostrophe at either end
 *   of the name, and what a sheet name cannot have, is `_` (each copy reads the upload itself)
 * - 41: rows that a kept criterion of a filter hides (a comparison, a top 10, dates, a color) stay hidden when values are
 *   chosen in another column
 * - 42: a Ctrl+Z at the end of a CSV, text or HTML file (DOS) is no row and no paragraph (each copy reads the upload
 *   itself)
 * - 43: footnotes and endnotes are counted again after an edit (each copy counts them itself)
 * - 44: in a sheet longer than Excel's (a large text file) a whole column that is cleared, filled, sorted or
 *   formatted runs to the last row, and the rows a filter hid there are named; a format of whole columns of a sheet
 *   read by pages is that of all their rows; a range in a formula that ends past row 1,048,576 ends there, not with
 *   the sheet; rows inserted or deleted there move the merges, row heights, filter and references past that row with
 *   the rest; what a revert says of rows past it is taken, and follows rows
 *   inserted and deleted meanwhile; in the state of a spreadsheet a cell a dynamic array filled
 *   counts as the empty one it is elsewhere, and a format of whole columns makes the column's format before its cells'
 * - 45: a paragraph of a document says the look of its mark (`ParaDirty.mark`): of an empty line, and of a list's number
 * - 46: lists that share a definition count together, those with a start of their own too (each copy numbers them itself),
 *   and a file converted has more definitions for the lists that count apart
 * - 47: what a cell holds goes with it: a copied cell carries its rich text, picture, link and one-cell array mark, a
 *   paste or a fill replaces those of the target, and empties what the empty end of the copied block is pasted on
 *   (`size`); a sort takes pictures and runs with their rows; a cleared cell loses its link, and an address typed over
 *   a linked cell becomes the link
 * - 48: a paragraph of a document keeps the tracked change of its mark (Enter and joins with Track changes on), which is
 *   written and put together with other changes
 * - 49: an HTML file opens as another document (its tables as tables, what a browser does not show left out, a `<br>`
 *   that ends a block no line of its own). The history of a room of one made before cannot be applied to it: see
 *   `HTML_REV`
 * - 50: a date typed into a cell with a number format gives the cell the date's format; a replacement carries the signs
 *   its maker sees numbers with (`opts.shown`) and matches and replaces in them
 * - 51: formulas compute other values from the same operations: one of a file without an array mark takes one value of a
 *   range where one value goes, inside functions too; the relative parts of a defined name move with the cell that uses
 *   it; references to other workbooks read the values the file keeps; a `_xludf.` function and a name the workbook
 *   does not have are errors IFERROR catches, in every formula; the fits and add-in functions take arrays in a
 *   formula without the mark; a table column with brackets in its name is read; rows hidden or shown by hand compute
 *   SUBTOTAL and AGGREGATE again
 * - 52: in a document, a format goes on symbols, note marks, equations and fields too; Automatic color, No highlight
 *   and superscript or subscript turned off are written as such; a right-to-left paragraph saves left and right as the other of start and end; an indent or space
 *   that is set takes the place of one given in characters, lines or as automatic
 * - 53: a slide's shape that grows to its text is sized by its text rectangle (`size` is what the text takes without
 *   the rectangle's margins), and one flipped vertically keeps the side
 *   its text begins at, which is the other one
 * - 54: a picture inserted as SVG comes with its raster, and both are written (`svg` of an image operation)
 * - 55: deleting all data rows of a table leaves the first of them, empty; a duplicated sheet has copies of its tables,
 *   comments, drawings and pivot tables
 * - 56: a fill or an outline of a group goes to the shapes it holds, a weight or a dash brings back a line that says
 *   "no line", a vertical alignment says its table cell, a table resized scales its columns and rows (`rows`), and a
 *   duplicate of a placeholder without a place of its own gets one
 * - 57: a filled series repeats the formats of its source cells in turn, where it gave every new cell that of the last
 * - 58: in a document, the cells of a table look as their places in it do after a command that moves them (what the
 *   table style gives its first row, bands and columns is worked out again, their paragraphs included)
 * - 59: the sheet of a text file (CSV, TSV) can be duplicated, where that made nothing
 * - 60: a whole column stays one when rows are inserted or deleted in it meanwhile
 * - 61: a fill counts the numbered texts of a mixed block on; a change of what a cell asks of its row takes away a
 *   height the file gave without saying it was set by hand; two lines typed in a cell write no row height; a paint format
 *   gives a block of formats (`patch.block`); Wrap text on merged cells sends their heights as one operation (`rowHeights`)
 * - 62: a link of a sheet whose relationship names a place in the workbook (`#Other!A1`) follows the changes of sheets,
 *   rows and columns as one with that `location`
 * - 63: a formula with a text that is a date with the day first only (`"<=31/12/2026"`) reads all its dates so
 * - 64: a run of a document stands where the file's run `in` names does (content controls), comment ranges are on every
 *   kind of run and on page breaks, a field's marks say so (`fc`), and a link made by a HYPERLINK field is removed or
 *   changed with the field
 * - 65: in a document, a size, an alternative text or a new picture of a group or a drawing canvas goes to what is the
 *   drawing's own, and its members keep theirs
 * - 66: a tracked change comes with its time in UTC beside that of its author's clock, a comment with the zone of that
 *   clock, and both are written; a time of a document that names no zone is not taken for UTC; a legacy comment of a
 *   presentation has its time in UTC
 * - 67: a list item made on a deeper level (pasted, or moved in after it was made) adds the levels its list lacks
 * - 68: a paragraph of a slide's text can carry a link to an address (`oeLink`), which gets its relationship where the
 *   paragraph is written; an edit of a text can say the scale by which it now shrinks to fit (`size.shrink`), which is
 *   written into the shape
 * - 69: a number entered with a format of its own (`fmt` with `value`: today's date by a key) gives its cell that format
 * - 70: a document converted from DOC, RTF or ODT says in its settings whether the spaces of two paragraphs are added up
 * - 71: a classic PowerPoint comment that answers another is a reply in its thread (deleted with it); the text of a Word
 *   comment has its hyphens and symbols
 * - 72: `<sup>` and `<sub>` in a Markdown file are raised and lowered text, not text, so the places in its paragraphs are
 *   others (each copy reads the upload itself; see `MARKDOWN_REV`)
 * - 73: what a reader does not implement in `mc:AlternateContent` is read from its Fallback: ink of a document is a
 *   picture, whose new size or words go to the ink too; on a slide ink is moved with its picture
 * - 74: a fill or an outline of a slide's object shown from its `mc:Fallback` goes to the Fallback's shape too
 * - 75: a defined name reads the dates in its texts by its own (see 63), not by those of the formula that uses it;
 *   a LAMBDA written without any reads as the formula that calls it
 * - 76: a form feed and a vertical tab in a Markdown file are a character each of its document (each copy reads the
 *   upload itself; see `MARKDOWN_REV`)
 * - 77: Mermaid, PlantUML and Graphviz texts are drawn as other pictures (lines that are now read, a note of those that
 *   are not), and some that could not be drawn are: a Markdown, HTML or diagram file with one opens as another document
 *   (each copy reads the upload itself; see `MARKDOWN_REV`, `HTML_REV` and `DIAGRAM_REV`)
 * - 78: a PPT, DOC or RTF file opens with its flipped shapes turned the other way, its gradients the way they run and
 *   its pictures recolored, so with other places and looks of them than before (each copy converts the upload itself)
 * - 79: the first formula typed whose dates may be read in two orders (`">=01/12/2026"` alone) says which for the
 *   workbook: that of the locale it was typed in
 * - 80: a web page saved as one file (MHTML) opens as another document, with its pictures (each copy converts the upload
 *   itself). The history of a room of an HTML file made before is not applied to it: see `HTML_REV`
 * - 81: a check box or a drop-down list of a form in a document is one character, where each of its field's marks was one
 * - 82: a formula that a protected sheet hides is #N/A for FORMULATEXT, is not changed by Replace, and goes as its value
 *   when its cell is cut and pasted on a sheet that is not protected
 * - 83: a file embedded in a document (`w:altChunk`) is paragraphs and tables of it, where it was nothing
 * - 84: a sort takes the conditional formats of its cells with them
 * - 85: Replace works on a date as it is shown or typed, on a number as it is shown where nothing is rounded, and reads
 *   `*`, `?` and `~` as wildcards
 * - 86: a workbook converted from XLS has its charts of every kind but surfaces, its chart sheets and its charts in
 *   groups, so it has other drawings than before (each copy converts the upload itself)
 * - 87: a `shapes` operation of a presentation can format all the text of a shape (`format`), group shapes and take a group
 *   apart (`group`, `ungroup`), paste shapes (`paste`); a slide copy says where it goes, a slide
 *   gets another layout (`layout`), and a new slide takes the layout of the one before it
 * - 88: a paragraph of a document says its right indent, that of its first line, and a line height in points
 *   (`ParaDirty.indR`, `indFirst`, `lineRule`)
 * - 89: in a document, a content control bound to a property or to custom XML shows the value kept there when it is opened
 * - 90: a column break of a document cuts its paragraph in two parts, as a page break does (it was a character of it)
 * - 91: a sheet is hidden or shown (`book` operation `hide`)
 * - 92: groups of rows and columns are folded (`sheet` operation `outline`)
 * - 93: a cell holds 32,767 characters at most: a formula that gives more is `#VALUE!`, and a longer field of a CSV file
 *   is cut (each copy reads the upload itself); a Numbers sheet without a table is a sheet of the workbook too
 * - 94: a formula typed into a cell without a format takes that of the amounts it computes with (`=A1*2`, `=SUM(…)`);
 *   the merged cells of a pasted table that would meet a table, an array or a pivot table are left out
 * - 95: a table of a document says of a row the file hides that it is shown (`TableSpec.rows`), and no command puts text
 *   into a hidden row
 * - 96: a paragraph hidden whole takes no number in its list
 * - 97: INDIRECT of an array of addresses gives a reference for each, and an error given to a function in place of a
 *   range (`#REF!`) is its result
 * - 98: an answer typed over the prompt of a content control is saved as one: the control does not say any more that it
 *   shows its prompt, and the text is not in the prompt's style
 * - 99: in a table cell, a paragraph typed, joined, pasted or put back beside a content control or a bookmark has one
 *   place in the file, in or out of it, however the edits of two people met
 * - 100: two formats given to the same text or paragraphs of a document at once are put together by attribute
 *   (`given` of `text` and `paras`)
 * - 101: a list made in a document that no paragraph is in any more is not saved, nor the levels a list of the file was
 *   given for one
 * - 102: the results of a what-if data table are computed with the sheet: an older client keeps those of the file
 * - 103: a header or footer changed in its dialog keeps the paragraphs and runs of what was not changed, and the
 *   alignment, bold and size of its lines come with the change only when they are changed (a size of 0 takes it away)
 * - 104: "Clear formatting" of a document takes off all that is set on the text (`RunSet.clear`), and a numbered item
 *   begins a new list at 1 (`ParaDirty.restart`)
 * - 105: rows or columns deleted with the formula of a spilled array in them take along what it filled
 * - 106: rows or columns deleted over the first cell of a conditional format or a validation: its formula is that of a
 *   cell further in where the first one left loses what it reads (`A2<>A1`)
 * - 107: the separator of a CSV file is told from its first rows, `sep=` names it and is no row, and it may be `|`: some
 *   files open as another table (each copy reads the upload itself). The history of a room of one of those made before
 *   cannot be applied to it: see `CSV_REV`
 * - 108: tables pasted in a document while someone deletes across another table or pastes in the same paragraph are both
 *   kept, and a paragraph with a page break in it that is typed in, split or joined meanwhile (`docx-both`)
 * - 109: in a document, accepting or rejecting all tracked changes takes those of headers, notes, tables of contents, tables
 *   in cells and formats too (`docx.settle`), and those of table rows and cells (`tc`); a comment op that leaves the text
 *   of its comment as it was says so (`kept`), and takes the text the comment has where it is applied (none there: nothing)
 * - 110: the widths of many columns come as one operation (`widen` with no edit it is a part of), which is moved with the
 *   columns others insert or delete meanwhile; `rowHeight` without `px` takes the heights of rows away
 * - 111: a footnote of a Markdown file is a mark in the text and a note of its own (it was text, and a paragraph for the
 *   definition), so older operations do not apply to the document: see `MARKDOWN_REV`
 * - 112: a paragraph made of a heading or another by Enter, while someone's table on its way splits that one, keeps the
 *   style and alignment given to it since (`blocksOverStarts`)
 * - 113: a cell format says indent, shrink, reading order, pattern, protection and the lines of a range one by one
 *   (`FmtPatch`): a copy of before would leave them out. On a protected sheet a format given, painted or cleared leaves
 *   each cell locked or hidden as it was: a copy of before would take that from the format given. In a document, of two
 *   texts put in at one place the new text of a tracked change that struck what is before it comes first (`mergeParas`)
 * - 114: in a document, a change of a table (a row added, cells merged) sequenced after edits that replaced the paragraphs
 *   of a cell takes those they left for that cell (`cellsFollow`): the cell no longer gets its old text back
 * - 115: a tracked move is reviewed as one change, made in the hub's order by every copy from the document it has
 *   then (`review` ops); a save takes out the ranges of a move that was reviewed
 * - 116: a web or mail address typed into a cell is saved as its link, with the look of one
 *   (`CellInput.link`), and a sheet has the operation `link`
 * - 117: in a document, lines pasted over one while someone deletes across a table leave the id that line had on one
 *   paragraph, not on two (`ofRow`): a copy of before would go on with both
 * - 118: in a document, tracked replacements say which of the author's insertions they removed, and undoing a change
 *   of case keeps letters outside the Basic Multilingual Plane whole
 * - 119: in a presentation, taking back a change made only in cells of a table carries those cells (`PRec.cells`), not the
 *   whole table: a copy of before does not read `cells`
 * - 120: in a document, an operation on a paragraph that a merge left with half a field (a page break of somebody else in
 *   it) is made: it was left out by a copy that knew already that such a paragraph cannot be edited
 * - 121: a copy that reads a very large CSV in pages applies what only a sheet held whole can do (rows and columns
 *   inserted or deleted, rows sorted or written past what it may hold), and nobody asks for the first while their own
 *   copy reads it so: see `WHOLE_REV`
 * - 122: *Replace* in a cell whose text has parts with fonts of their own keeps those parts (`replaceInRuns`): a copy of
 *   before would make the cell plain. A sheet that hides the rows its file does not list (`zeroHeight`) hides them, its
 *   digest tells which were shown since, and unhiding all from a row on says so of the sheet
 * - 123: the links of text boxes and form controls on other sheets follow the rows, columns and cells of the one they name
 * - 124: a duration of 24 hours or more typed in a cell is a number (`[h]:mm:ss`, also over a time of day), and one filled
 *   down goes on by an hour: a copy of before would show the first as a time of day and fill by a day. In a document, a
 *   paragraph keeps its page break when the insertion before it is rejected in the review of a move. *Replace* leaves
 *   `0.250` a text where the point groups thousands: a copy of before would make 250 of it
 * - 125: what a filter and *Replace* find in cells whose number format hides or signs a number (`""`, `[<0]`, a negative time
 *   counted from 1904), and what is computed of totals among totals and of dates past the year 9999, is as Excel has it: a
 *   copy of before would hide other rows
 */
export const OPS_REV = 125

/**
 * The first revision at which rows and columns inserted or deleted in a CSV read in pages are refused before they go to
 * the room. An operation of before may have come from such a copy, and then came to nothing in it and in every other
 * that read the file so: it does so still in one that reads it in pages. (Who had the sheet whole moved the rows.)
 */
export const WHOLE_REV = 121

/**
 * The lowest revision whose operations apply to the document a Markdown file opens as now. A client editing one says so
 * when it joins (`hello.needs`), and `compact` refuses an older history of one.
 */
export const MARKDOWN_REV = 111

/** the same for the document a Mermaid, PlantUML or DOT file opens as */
export const DIAGRAM_REV = 77

/** the same for the document an HTML file opens as */
export const HTML_REV = 80

/**
 * The same for a CSV or TSV file that opens as another table now (`OpenResult.readAnew`): another separator, or a `sep=`
 * line that was its first row. Every other one reads as it did, and its room goes on.
 */
export const CSV_REV = 107

/** what a client that edits this document needs of the operations a room holds (0: any) */
export const needsRev = (info: { imported?: string; kind?: string; readAnew?: boolean } | undefined): number =>
  info?.readAnew ? CSV_REV : info?.imported === 'markdown' ? MARKDOWN_REV : info?.imported === 'mermaid' || info?.imported === 'plantuml' || info?.imported === 'graphviz' ? DIAGRAM_REV : info?.imported === 'html' && info.kind === 'docx' ? HTML_REV : 0

export interface UserInfo {
  /** stable user id (optional, for the host app) */
  id?: string
  name: string
  /** CSS color; the hub assigns one when missing */
  color?: string
}

export interface PeerInfo extends UserInfo {
  /** per-room connection id, assigned by the hub */
  site: number
  color: string
  presence?: unknown
}

/** A batch of operations as stored in the hub log. */
export interface Batch<Op = unknown> {
  seq: number
  site: number
  /** last seq the author had applied when creating the batch */
  base: number
  /** client generated id (dedupes resends after reconnects) */
  id: string
  ops: Op[]
  /** when the hub sequenced it (ms since epoch) */
  time?: number
  /** author: user id, else name */
  user?: string
  /** the revision of the client that made it (`OPS_REV`; none: a client from before revisions) */
  rev?: number
}

/** A batch the way every client applies it: its ops transformed against the concurrent batches sequenced before it. */
export interface Entry<Op = unknown> {
  seq: number
  site: number
  ops: Op[]
  /**
   * the batch's id: what a client that joined from a snapshot tells the hub it last applied (`hello.last`). Absent in
   * the contexts of snapshots stored before it was kept.
   */
  id?: string
}

/**
 * The document materialized at `seq` (see `compact`): a file containing every batch up to `seq`,
 * plus the canonical batches right before it (`ctx`) that clients joining from that file need to
 * merge batches still based on older states.
 */
export interface Snapshot<Op = unknown> {
  seq: number
  ctx: Entry<Op>[]
  /**
   * The operations that bring the room's base file to this snapshot's document: a snapshot that has them is joined by
   * opening that file (the upload, seq 0), not the snapshot's own, and applying them first. A DOCX room's: its
   * operations name paragraphs and runs as the uploaded file has them, which a file saved from a snapshot does not
   * keep (see `docxInit`). `[]` is a snapshot of that kind too, at which nothing changed.
   */
  init?: Op[]
  /**
   * The fingerprint (`Adapter.digest`) of the room's base file, as a copy holds it once opened: with `init`, that of the
   * file it applies to. A client says by it whether changes it made before the first batch are of this room (see
   * `UnsentHead.file`).
   */
  origin?: string
  /** the highest revision among the batches it holds (`Batch.rev`; none: 0): a client of a lower one cannot join the room */
  rev?: number
}

/**
 * Operations too large to go in one message (a server closes the connection on a message past its limit, and the client
 * would send it again for ever): `s` is piece `at` of the `of` their JSON was cut into. The pieces come in order, on one
 * connection, with other messages between them or not; the hub reads the whole as if it had come at once. Sent only to a
 * hub that says how much it takes so (`welcome.parts`). It stands where the operations do, and is no list: a server that
 * refuses `ops` messages itself refuses these, and one that looks through their operations fails instead of finding none.
 */
export interface OpsPart {
  at: number
  of: number
  s: string
}

export type ClientMsg =
  /**
   * Joins a room. `base`: on the first join, the snapshot the client joins from (default 0, the original upload), whose
   * file it opened (the upload, for a snapshot that has `init`). On a reconnect: `have`, the last batch it applied,
   * and `last`, that batch's id (the hub checks it holds that batch at `have`: a hub that lost batches and numbered
   * others in their place would otherwise be taken for the same history); `site` and `key`, the site it had and the
   * key the hub gave with it, to have that site again. `init`: the client can join from a snapshot that has `init`
   * (see `Snapshot.init`); one that does not say is refused such a snapshot. `rev`: the revision of the operations it
   * speaks (`OPS_REV`; a client from before revisions says none, and is of revision 0). `needs`: the lowest revision of
   * stored operations that apply to its document (see `MARKDOWN_REV`); a room that holds older ones refuses it, and
   * stays as it is for the clients that made them.
   */
  | { t: 'hello'; room: string; user: UserInfo; have?: number; last?: string; site?: number; key?: string; base?: number; init?: boolean; rev?: number; needs?: number }
  /** `ops`: the operations, or a part of them (see `OpsPart`) */
  | { t: 'ops'; id: string; base: number; ops: unknown[] | OpsPart }
  | { t: 'presence'; data: unknown }
  /**
   * A fingerprint of the document as the client holds it after batch `seq`, with no change of its own pending (see
   * `Adapter.digest`): the hub compares those of the same `seq` and tells a client whose copy differs (`diverged`).
   * `failed`: an operation could not be applied to it since the last one: the hub asks what the document should be
   * (`HubOptions.arbiter`) without waiting for the others. (One from before that takes it as any other.)
   */
  | { t: 'digest'; seq: number; d: string; failed?: boolean }

/** the characters of one part: at three bytes each still under 1 MB, which is what the strictest servers take */
export const PART = 256 * 1024
/** those of the smallest one: a batch whose connection keeps closing is sent in smaller and smaller ones */
export const SMALLEST_PART = 8 * 1024
/**
 * What a hub puts together of one message's parts, in characters: a full column of a sheet put back by an undo (about 53
 * million) goes through. It bounds what a connection makes the hub hold, and how long reading it holds everybody up.
 */
export const MAX_PARTS = 64 * 1024 * 1024
/** how long a hub waits for the next part (ms) before it lets go of those it has: a line of 25 kbit/s brings one in that */
export const PART_WAIT = 5 * 60_000
/** what it says then: the batch in flight is sent again, from its first part */
export const PARTS_LOST = 'The rest of a change did not come; send it again'

/**
 * A batch that was named (on the device, see unsent.ts) and then cut goes in pieces, whose ids say which: `X/0+2` the
 * first two operations of `X`, `X/2` those from there to its end, which is where what is typed next still goes. So a
 * page that finds `X` in a record, and pieces of it in the room, knows what of it arrived.
 */
export interface Piece {
  root: string
  /** its operations: from this number of the root to before that */
  from: number
  to: number
}
export function pieceOf(id: string): Piece {
  const m = /^(.+)\/(\d+)(?:\+(\d+))?$/.exec(id)
  if (!m) return { root: id, from: 0, to: Infinity }
  return { root: m[1], from: +m[2], to: m[3] === undefined ? Infinity : +m[2] + +m[3] }
}
export function pieceId({ root, from, to }: Piece): string {
  return to === Infinity ? (from ? `${root}/${from}` : root) : `${root}/${from}+${to - from}`
}

/** why an edit larger than that is not made: said where it was asked for */
export const TOO_LARGE = 'This change is too large for a shared document, so it was not made.'

const count = (v: unknown): v is number => typeof v === 'number' && Number.isInteger(v) && v >= 0
const optCount = (v: unknown): v is number | undefined => v === undefined || count(v)
const optText = (v: unknown): v is string | undefined => v === undefined || (typeof v === 'string' && v.length > 0 && v.length <= 200)

/** (so many and no more, none of them empty: parts that add up to nothing would fill the hub all the same) */
function checkPart(raw: unknown): OpsPart | null {
  const p = (raw ?? {}) as Record<string, unknown>
  return count(p.at) && count(p.of) && p.at < p.of && p.of <= 10_000 && typeof p.s === 'string' && p.s ? { at: p.at, of: p.of, s: p.s } : null
}

/**
 * A message as a client may send it, or null: what arrives on a connection is whatever its sender wrote. A hub reads
 * every message through this, so that one that is not of the protocol neither throws in the server nor reaches a room
 * (a batch whose `ops` is not a list would stop every client of the room that applies it).
 */
export function checkClientMsg(raw: unknown): ClientMsg | null {
  if (!raw || typeof raw !== 'object') return null
  const m = raw as Record<string, unknown>
  if (m.t === 'hello') {
    const u = m.user as Record<string, unknown> | null | undefined
    if (typeof m.room !== 'string' || !m.room || m.room.length > 1024 || !u || typeof u !== 'object') return null
    if (!optCount(m.have) || !optCount(m.site) || !optCount(m.base) || !optText(m.last) || !optText(m.key)) return null
    if (m.init !== undefined && typeof m.init !== 'boolean') return null
    if (!optCount(m.rev) || !optCount(m.needs)) return null
    const user: UserInfo = { name: typeof u.name === 'string' ? u.name.slice(0, 200) : '' }
    if (typeof u.id === 'string') user.id = u.id.slice(0, 200)
    if (typeof u.color === 'string') user.color = u.color.slice(0, 64)
    return {
      t: 'hello', room: m.room, user,
      ...(m.have !== undefined ? { have: m.have } : {}),
      ...(m.last !== undefined ? { last: m.last } : {}),
      ...(m.site !== undefined ? { site: m.site } : {}),
      ...(m.key !== undefined ? { key: m.key } : {}),
      ...(m.base !== undefined ? { base: m.base } : {}),
      ...(m.init ? { init: true } : {}),
      ...(m.rev ? { rev: m.rev } : {}),
      ...(m.needs ? { needs: m.needs } : {}),
    }
  }
  if (m.t === 'digest') return count(m.seq) && typeof m.d === 'string' && m.d && m.d.length <= 200 ? { t: 'digest', seq: m.seq, d: m.d, ...(m.failed === true ? { failed: true } : {}) } : null
  if (m.t === 'ops') {
    const ops = Array.isArray(m.ops) ? m.ops : checkPart(m.ops)
    return typeof m.id === 'string' && m.id && m.id.length <= 200 && count(m.base) && ops ? { t: 'ops', id: m.id, base: m.base, ops } : null
  }
  if (m.t === 'presence') return { t: 'presence', data: m.data }
  return null
}

export type HubMsg =
  /**
   * `log` holds every batch with seq > `from`; `ctx` the joined snapshot's context, `init` and `origin` what brings the
   * base file to it (first join from a snapshot; see `Snapshot`); `reset` when the hub can't continue from the client's state (history lost or dropped, or another
   * history than the client's); `key`, what gives the client its `site` again when it reconnects; `digest`, the hub
   * compares fingerprints: a client sends its `digest` only then (a hub from before them refuses the message as
   * malformed, which stops the client); `parts`, the characters of one batch's operations the hub takes in parts (see `OpsPart`)
   */
  | { t: 'welcome'; site: number; key?: string; digest?: boolean; parts?: number; seq: number; from: number; log: Batch[]; peers: PeerInfo[]; reset?: boolean; ctx?: Entry[]; init?: unknown[]; origin?: string }
  | { t: 'batch'; b: Batch }
  /** the client's copy of the document after `seq` is not the one the others hold (their `digest`s differ) */
  | { t: 'diverged'; seq: number }
  | { t: 'presence'; site: number; data: unknown }
  | { t: 'join'; peer: PeerInfo }
  | { t: 'leave'; site: number }
  | { t: 'error'; message: string }

export const PEER_COLORS = ['#1a73e8', '#e8710a', '#188038', '#d93025', '#9334e6', '#c5221f', '#007b83', '#b06000', '#3f51b5', '#e52592']

/** a batch came once more from a client that had it from the room already, and did not see that it is its own */
export const ALREADY = 'This change is in the shared document already; reopen the document'
/** what a hub says to a sender whose operations it refuses for what they are: sent again, they are refused again */
export const TOO_OLD = 'Operation is too old to merge; reopen the document'
export const MALFORMED = 'Malformed message'
export const REFUSED_OPS: readonly string[] = [TOO_OLD, MALFORMED]
