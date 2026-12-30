/** Which Windows code page a text file without a declared encoding is in: Vietnamese (1258) or Western (1252). */
import { describe, expect, test } from 'bun:test'
import { isWindows1258 } from '../src/core/encoding'
import { decodeText } from '../src/core/plain'
import { encoderOf } from '../src/core/textfile'
import { Engine } from '../src/core/worker/engine'

const western = encoderOf('windows-1252')!
const vietnamese = encoderOf('windows-1258')!
const isVi = (b: Uint8Array | null) => isWindows1258(b!)

describe('Windows-1252 text with ò and ì after vowels (#737)', () => {
  test('the CSV of the issue, opened', async () => {
    const eng = new Engine(() => {})
    const csv = 'name,note\nAda,"Può pagare a rate, ciò è già deciso"\nBruno,Iniziò a São Paulo\n'
    await eng.open(new Blob([western(csv) as Uint8Array<ArrayBuffer>]), { name: 'notes.csv' })
    await (eng as any).xlsx.loadSheet(0, () => {})
    const text = async (r: number, c: number) => ((await eng.call('xlsx.cell', [0, r, c])) as { value: string }).value
    expect(await text(1, 1)).toBe('Può pagare a rate, ciò è già deciso')
    expect(await text(2, 1)).toBe('Iniziò a São Paulo')
  })

  test('a text file', () => {
    for (const s of ['Può darsi.\n', 'Il corso iniziò lunedì; il signor Rossi contribuì.\n', 'PUÒ, CIÒ, COSTITUÌ\n', 'Un studi de biòleg i geòleg\n', 'Bílaþjónusta, BÍLAÞJÓNUSTA\n']) {
      expect(decodeText(western(s)!)).toBe(s)
    }
  })

  test('each of these words alone', () => {
    const it = 'può ciò giò iniziò studiò mangiò cominciò cambiò lasciò spiò inviò continuò effettuò valutò situò creò ideò costituì restituì attribuì contribuì diminuì annoiò salpò'
    const ca = 'això biòleg biòpsia diòxid geòleg geògraf teòric període audiòmetre ràdio'
    const all = `${it} ${ca}`.split(' ')
    for (const w of [...all, ...all.map((x) => x.toUpperCase()), ...all.map((x) => x[0].toUpperCase() + x.slice(1))]) expect([w, isVi(western(w))]).toEqual([w, false])
  })

  test('a name that could be a Vietnamese word does not turn the text around it', () => {
    const s = 'Liò Antonio, però Viò Marta e Nicolò\nciò che può\n'
    expect(decodeText(western(s)!)).toBe(s)
  })
})

describe('Vietnamese stays Vietnamese', () => {
  test('words with a mark after a plain vowel, each alone', () => {
    const vi =
      'chị bị thị tị cụ cũng củ của cả bản bảng tỉnh tỷ quản quả quạt quạ quỹ quý lý kỹ ký mỹ hạnh phạm mạnh đạt đạo hoạt hoạch loạn ngoại toại thoả khoẻ toẹt mã xã sản phẩm địa chỉ nghị nghĩa nghỉ gì giả giảm gọi học ngọc trọng ngõ hẹn đẹp kẹo mẹ lịch chịu đọc nhạc nhãn hãng rẻ vẽ sĩ trĩ huỵch khuỷu khuỵu soọc lũy tuỵ thuỷ ý ổn ảnh ạ'
    const bad: string[] = []
    for (const w of vi.split(' ')) {
      for (const x of [w, w.toUpperCase(), w[0].toUpperCase() + w.slice(1)]) {
        const b = vietnamese(x)!
        // (à, á, é… are the same letters in both)
        if (new TextDecoder('windows-1252').decode(b) !== x && !isVi(b)) bad.push(x)
      }
    }
    expect(bad).toEqual([])
  })

  test('with Italian or company names among it, and words written together', () => {
    for (const s of ['Họ tên,Công ty\nNguyễn Văn Đức,Però S.p.A.\nPhạm Thị Hạnh,Può Srl\n', 'nguyễn_văn_đức.docx\nHợpĐồngThuêNhà.docx\nBảngLương.xlsx\n', 'Chị Lan, Phạm Hạnh\n']) {
      expect(decodeText(vietnamese(s)!)).toBe(s)
    }
  })
})

test('5 MB with a mark in each word is told quickly', () => {
  const s = western('ciò può iniziò '.repeat(350_000))!
  const t = performance.now()
  expect(isVi(s)).toBe(false)
  // (40 ms here)
  expect(performance.now() - t).toBeLessThan(2000)
})
