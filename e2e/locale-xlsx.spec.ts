import { describe, expect, test } from 'bun:test'
import { useBrowser, viewer } from './harness'

useBrowser()

describe('locale: XLSX', () => {
  test('status, toolbar and sheet tab menu in German', async () => {
    const v = await viewer({ src: 'samples/sample.xlsx', texts: 'de', editable: true })
    await v.page.locator('.de-ebar').first().waitFor()
    expect(await v.status()).toMatch(/Zeilen × \d+ Spalten/)
    expect(await v.btn('Fett').count()).toBe(1)
    expect(await v.btn('Rahmenlinien').count()).toBe(1)

    await v.page.locator('.de-tab[role=tab]').first().click({ button: 'right' })
    const menu = v.page.locator('.de-ctx')
    await menu.waitFor()
    expect(await menu.innerText()).toContain('Blatt löschen')
    await v.page.keyboard.press('Escape')
    expect(v.errors).toEqual([])
  })

  test('a date in a formula that could be either is read as the cells of the first who types one read theirs', async () => {
    for (const [locale, day] of [['en-GB', '5'], ['en-US', '12']] as const) {
      const v = await viewer({ src: 'samples/sample.xlsx', editable: true, locale })
      await v.page.locator('.de-ebar').first().waitFor()
      await v.typeCell('J10', '05/12/2026')
      await v.typeCell('J11', '=DAY("05/12/2026")')
      await v.waitShown('J11', day)
      await v.typeCell('J12', '=DAY(J10)')
      await v.waitShown('J12', day)
      expect(v.errors).toEqual([])
    }
  })
})
