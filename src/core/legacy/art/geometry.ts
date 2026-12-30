/** MSOSPT shape types and freeforms ([MS-ODRAW]) → DrawingML geometry. */
import { msoArray, P, type Props } from './props'

/** MSOSPT shape type → DrawingML preset geometry */
const PRESETS: Record<number, string> = {
  1: 'rect', 2: 'roundRect', 3: 'ellipse', 4: 'diamond', 5: 'triangle', 6: 'rtTriangle', 7: 'parallelogram', 8: 'trapezoid', 9: 'hexagon',
  10: 'octagon', 11: 'plus', 12: 'star5', 13: 'rightArrow', 14: 'rightArrow', 15: 'homePlate', 16: 'cube', 17: 'wedgeRoundRectCallout',
  18: 'star16', 19: 'arc', 20: 'line', 21: 'plaque', 22: 'can', 23: 'donut', 32: 'straightConnector1', 33: 'bentConnector2',
  34: 'bentConnector3', 35: 'bentConnector4', 36: 'bentConnector5', 37: 'curvedConnector2', 38: 'curvedConnector3', 39: 'curvedConnector4',
  40: 'curvedConnector5', 41: 'callout1', 42: 'callout2', 43: 'callout3', 44: 'accentCallout1', 45: 'accentCallout2', 46: 'accentCallout3',
  47: 'borderCallout1', 48: 'borderCallout2', 49: 'borderCallout3', 50: 'accentBorderCallout1', 51: 'accentBorderCallout2',
  52: 'accentBorderCallout3', 53: 'ribbon', 54: 'ribbon2', 55: 'chevron', 56: 'pentagon', 57: 'noSmoking', 58: 'star8', 59: 'star16',
  60: 'star32', 61: 'wedgeRectCallout', 62: 'wedgeRoundRectCallout', 63: 'wedgeEllipseCallout', 64: 'wave', 65: 'foldedCorner',
  66: 'leftArrow', 67: 'downArrow', 68: 'upArrow', 69: 'leftRightArrow', 70: 'upDownArrow', 71: 'irregularSeal1', 72: 'irregularSeal2',
  73: 'lightningBolt', 74: 'heart', 75: 'rect', 76: 'quadArrow', 77: 'leftArrowCallout', 78: 'rightArrowCallout', 79: 'upArrowCallout',
  80: 'downArrowCallout', 81: 'leftRightArrowCallout', 82: 'upDownArrowCallout', 83: 'quadArrowCallout', 84: 'bevel', 85: 'leftBracket',
  86: 'rightBracket', 87: 'leftBrace', 88: 'rightBrace', 89: 'leftUpArrow', 90: 'bentUpArrow', 91: 'bentArrow', 92: 'star24',
  93: 'stripedRightArrow', 94: 'notchedRightArrow', 95: 'blockArc', 96: 'smileyFace', 97: 'verticalScroll', 98: 'horizontalScroll',
  99: 'circularArrow', 100: 'circularArrow', 101: 'uturnArrow', 102: 'curvedRightArrow', 103: 'curvedLeftArrow', 104: 'curvedUpArrow',
  105: 'curvedDownArrow', 106: 'cloudCallout', 107: 'ellipseRibbon', 108: 'ellipseRibbon2', 109: 'flowChartProcess',
  110: 'flowChartDecision', 111: 'flowChartInputOutput', 112: 'flowChartPredefinedProcess', 113: 'flowChartInternalStorage',
  114: 'flowChartDocument', 115: 'flowChartMultidocument', 116: 'flowChartTerminator', 117: 'flowChartPreparation',
  118: 'flowChartManualInput', 119: 'flowChartManualOperation', 120: 'flowChartConnector', 121: 'flowChartPunchedCard',
  122: 'flowChartPunchedTape', 123: 'flowChartSummingJunction', 124: 'flowChartOr', 125: 'flowChartCollate', 126: 'flowChartSort',
  127: 'flowChartExtract', 128: 'flowChartMerge', 129: 'flowChartOfflineStorage', 130: 'flowChartOnlineStorage',
  131: 'flowChartMagneticTape', 132: 'flowChartMagneticDisk', 133: 'flowChartMagneticDrum', 134: 'flowChartDisplay', 135: 'flowChartDelay',
  176: 'flowChartAlternateProcess', 177: 'flowChartOffpageConnector', 178: 'callout1', 179: 'accentCallout1', 180: 'borderCallout1',
  181: 'accentBorderCallout1', 182: 'leftRightUpArrow', 183: 'sun', 184: 'moon', 185: 'bracketPair', 186: 'bracePair', 187: 'star4',
  188: 'doubleWave', 189: 'actionButtonBlank', 190: 'actionButtonHome', 191: 'actionButtonHelp', 192: 'actionButtonInformation',
  193: 'actionButtonForwardNext', 194: 'actionButtonBackPrevious', 195: 'actionButtonEnd', 196: 'actionButtonBeginning',
  197: 'actionButtonReturn', 198: 'actionButtonDocument', 199: 'actionButtonSound', 200: 'actionButtonMovie', 202: 'rect',
}

/** the preset geometry of a shape type (WordArt and unknown types: a rectangle) */
export const presetOf = (spt: number): string => PRESETS[spt] ?? 'rect'

/** shape types drawn as lines (connectors) */
export const isLineType = (spt: number) => spt === 20 || (spt >= 32 && spt <= 40)

/**
 * Adjust values (in the shape's 21600 coordinate space) → DrawingML guide values, for the presets whose meaning maps
 * directly; others keep their defaults.
 */
export function adjustments(spt: number, props: Props, w: number, h: number): string {
  const adj = (i: number) => props.get(P.adjustValue + i)
  const gd = (name: string, v: number) => `<a:gd name="${name}" fmla="val ${Math.round(v)}"/>`
  const ss = Math.max(1, Math.min(w, h))
  const a = adj(0)
  switch (spt) {
    case 2:
    case 176:
      return a === undefined ? '' : gd('adj', Math.max(0, Math.min(50000, ((a | 0) / 21600) * 100000)))
    case 5:
      return a === undefined ? '' : gd('adj', Math.max(0, Math.min(100000, ((a | 0) / 21600) * 100000)))
    case 13:
    case 14:
    case 66: {
      // head length (x of the head's base) and shaft (y of its top edge)
      const head = adj(0)
      const shaft = adj(1)
      let out = ''
      if (shaft !== undefined) out += gd('adj1', Math.max(0, Math.min(100000, ((21600 - 2 * (shaft | 0)) / 21600) * 100000)))
      else out += gd('adj1', 50000)
      if (head !== undefined) {
        const len = spt === 66 ? head | 0 : 21600 - (head | 0)
        out += gd('adj2', Math.max(0, ((len / 21600) * w * 100000) / ss))
      }
      return out
    }
    case 67:
    case 68: {
      const head = adj(0)
      const shaft = adj(1)
      let out = ''
      if (shaft !== undefined) out += gd('adj1', Math.max(0, Math.min(100000, ((21600 - 2 * (shaft | 0)) / 21600) * 100000)))
      else out += gd('adj1', 50000)
      if (head !== undefined) {
        const len = spt === 68 ? head | 0 : 21600 - (head | 0)
        out += gd('adj2', Math.max(0, ((len / 21600) * h * 100000) / ss))
      }
      return out
    }
  }
  return ''
}

/**
 * An arc (shape type 19): part of an ellipse from the start to the end angle (clockwise degrees, adjust values 1
 * and 2). Its frame is the box of the arc itself, not of the whole ellipse, so the path is written in that box.
 */
export function arcPath(props: Props, filled: boolean): string {
  const angle = (pid: number, def: number) => {
    const v = props.get(pid)
    const a = v === undefined ? def : (v | 0) / 65536
    return ((a % 360) + 360) % 360
  }
  const st = angle(P.adjustValue, 270)
  const en = angle(P.adjustValue + 1, 0)
  let sweep = (en - st + 360) % 360
  if (sweep < 1e-6) sweep = 360
  const R = 21600
  const at = (deg: number): [number, number] => [R * Math.cos((deg * Math.PI) / 180), R * Math.sin((deg * Math.PI) / 180)]
  const pts = [at(st), at(st + sweep)]
  for (let k = Math.ceil(st / 90) * 90; k < st + sweep; k += 90) pts.push(at(k))
  const minX = Math.min(...pts.map((p) => p[0]))
  const minY = Math.min(...pts.map((p) => p[1]))
  const w = Math.max(1, Math.round(Math.max(...pts.map((p) => p[0])) - minX))
  const h = Math.max(1, Math.round(Math.max(...pts.map((p) => p[1])) - minY))
  const pt = (p: [number, number]) => `<a:pt x="${Math.round(p[0] - minX)}" y="${Math.round(p[1] - minY)}"/>`
  const arc = `<a:moveTo>${pt(pts[0])}</a:moveTo><a:arcTo wR="${R}" hR="${R}" stAng="${Math.round(st * 60000)}" swAng="${Math.round(sweep * 60000)}"/>`
  const line = `<a:path w="${w}" h="${h}" fill="none">${arc}</a:path>`
  const pie = filled ? `<a:path w="${w}" h="${h}" stroke="0">${arc}<a:lnTo>${pt([0, 0])}</a:lnTo><a:close/></a:path>` : ''
  return custGeom(pie + line)
}

/** a freeform: vertices and segments (in the geometry's coordinate space) → custGeom path commands */
export function freeformPath(props: Props): { d: string; w: number; h: number; closed: boolean } | undefined {
  const verts = msoArray(props.complex(P.pVertices)).map((e) => (e.length >= 8 ? [i32(e, 0), i32(e, 4)] : [i16(e, 0), i16(e, 2)]))
  if (!verts.length) return undefined
  const left = props.int(P.geoLeft, 0)
  const top = props.int(P.geoTop, 0)
  const w = Math.max(1, props.int(P.geoRight, 21600) - left)
  const h = Math.max(1, props.int(P.geoBottom, 21600) - top)
  const pt = (k: number) => {
    const v = verts[Math.min(k, verts.length - 1)]
    return `<a:pt x="${clampCoord(v[0] - left)}" y="${clampCoord(v[1] - top)}"/>`
  }
  let segs = msoArray(props.complex(P.pSegmentInfo)).map((e) => e[0] | (e[1] << 8))
  if (!segs.length) segs = [0x4000, 0x2000 | (verts.length - 1), 0x8000]
  let d = ''
  let k = 0
  let closed = false
  for (const s of segs) {
    if (k >= verts.length && (s >> 13) !== 3 && (s >> 13) !== 4) break
    const type = s >> 13
    const count = s & 0x1fff
    switch (type) {
      case 0: // lineTo
        for (let i = 0; i < Math.max(1, count) && k < verts.length; i++) d += `<a:lnTo>${pt(k++)}</a:lnTo>`
        break
      case 1: // curveTo
        for (let i = 0; i < Math.max(1, count) && k + 2 < verts.length; i++) {
          d += `<a:cubicBezTo>${pt(k)}${pt(k + 1)}${pt(k + 2)}</a:cubicBezTo>`
          k += 3
        }
        break
      case 2: // moveTo
        d += `<a:moveTo>${pt(k++)}</a:moveTo>`
        break
      case 3: // close
        d += '<a:close/>'
        closed = true
        break
      case 4: // end
        break
      case 5: {
        // escapes: some consume vertices
        const esc = (s >> 8) & 0x1f
        const n = s & 0xff
        if (esc === 0x09) {
          // quadratic Bézier
          for (let i = 0; i < Math.max(1, n / 2) && k + 1 < verts.length; i++) {
            d += `<a:quadBezTo>${pt(k)}${pt(k + 1)}</a:quadBezTo>`
            k += 2
          }
        } else k += n
        break
      }
    }
  }
  if (!d.startsWith('<a:moveTo>')) d = `<a:moveTo>${pt(0)}</a:moveTo>` + d
  return { d, w, h, closed }
}

const clampCoord = (v: number) => Math.max(-27273042, Math.min(27273042, Math.round(v)))
const i16 = (b: Uint8Array, k: number) => ((b[k] | (b[k + 1] << 8)) << 16) >> 16
const i32 = (b: Uint8Array, k: number) => b[k] | (b[k + 1] << 8) | (b[k + 2] << 16) | (b[k + 3] << 24)

const custGeom = (paths: string) => `<a:custGeom><a:avLst/><a:gdLst/><a:ahLst/><a:cxnLst/><a:rect l="l" t="t" r="r" b="b"/><a:pathLst>${paths}</a:pathLst></a:custGeom>`

/** the geometry of a shape of the frame `w` × `h`: an arc, a freeform, or a preset with its adjust values */
export function geomXml(spt: number, props: Props, w: number, h: number, filled: boolean): string {
  if (spt === 19) return arcPath(props, filled)
  const free = spt === 0 ? freeformPath(props) : undefined
  if (free) return custGeom(`<a:path w="${free.w}" h="${free.h}">${free.d}</a:path>`)
  return `<a:prstGeom prst="${presetOf(spt)}"><a:avLst>${adjustments(spt, props, w, h)}</a:avLst></a:prstGeom>`
}
