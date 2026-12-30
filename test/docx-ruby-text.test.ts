/** The guide text of a ruby (furigana, pinyin) in what is made of a document: text, Markdown and a web page (#326) */
import { expect, test } from 'bun:test'
import { docxBodyHtml, docxToMarkdown, docxToText } from '../src/react/file/text'
import type { Block } from '../src/core/docx/types'

const blocks: Block[] = [{ t: 'p', ps: {}, runs: [{ t: 'ref', text: '漢字', s: { i: false }, ruby: { text: 'かん<じ', s: { sz: 5 } } }, { t: 'text', text: 'を読む', s: {} }] }] as unknown as Block[]

test('the guide text is after its base in parentheses, over it in a web page', () => {
  expect(docxToText(blocks).trim()).toBe('漢字(かん<じ)を読む')
  expect(docxToMarkdown(blocks).trim()).toBe('漢字(かん\\<じ)を読む')
  expect(docxBodyHtml(blocks)).toContain('<ruby>漢字<rp>(</rp><rt>かん&lt;じ</rt><rp>)</rp></ruby>を読む')
})
