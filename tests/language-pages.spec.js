// Intact's page in each language, for search engines (docs/i18n-family.md §7, src/pageLanguages.js):
// a copy of the page in each language's folder (/intact/ja/), with its language, title and
// description in it before any script runs; the folder deciding the interface's language; the
// Language menu moving to the copy in the language chosen; and the copies kept from search engines
// until a speaker has reviewed them.
import { test, expect } from '@playwright/test'
import assert from 'node:assert/strict'
import { readdirSync } from 'node:fs'
import { INDEXED_LANGUAGES, PAGE_LANGUAGES, appRoot, languageCopyPath, pageLanguage } from '../src/pageLanguages.js'
import { languagePage, sitemap } from '../vite.config.js'

const FAMILY_LANGUAGE = 'family.language'
const stored = (page) => page.evaluate((key) => localStorage.getItem(key), FAMILY_LANGUAGE)
const HEADING = { en: 'Change what you need. Keep the rest intact.', id: 'Ubah yang perlu. Sisanya tetap utuh.', ja: '必要なところだけ変える。 残りはそのまま。' }

test.describe('the copies, as built', () => {
  test.beforeEach(({}, testInfo) => test.skip(testInfo.project.name !== 'chromium', 'in Node: once is enough'))

  const SHELL = '<html lang="en">\n  <head>\n    <meta name="description" content="x" />\n    <link rel="icon" href="./favicon.ico" />\n    <title>x</title>\n    <script type="module" src="./assets/index.js"></script>\n  </head>\n</html>'
  const SITE = 'https://example.org/intact/'

  test('are the translations there are; only reviewed ones are indexed', () => {
    const translations = readdirSync(new URL('../src/locales/', import.meta.url)).filter((f) => f.endsWith('.json') && f !== 'en.json').map((f) => f.slice(0, -5)).sort()
    assert.deepEqual([...PAGE_LANGUAGES].sort(), translations)
    for (const lang of INDEXED_LANGUAGES) assert.ok(PAGE_LANGUAGES.includes(lang))
  })

  test('the folder names the language, wherever the app is served from', () => {
    assert.equal(pageLanguage('/intact/ja/'), 'ja')
    assert.equal(pageLanguage('/intact/ja/index.html'), 'ja')
    assert.equal(pageLanguage('/ja/'), 'ja')
    assert.equal(pageLanguage('/intact/'), '')
    assert.equal(pageLanguage('/intact/fr/'), '')
    assert.equal(appRoot('/intact/ja/index.html'), '/intact/')
    assert.equal(appRoot('/intact/'), '/intact/')
    assert.equal(languageCopyPath('/intact/', 'ja'), '/intact/ja/')
    assert.equal(languageCopyPath('/intact/ja/', 'id'), '/intact/id/')
    assert.equal(languageCopyPath('/intact/ja/', 'en'), '/intact/')
    assert.equal(languageCopyPath('/intact/ja/', 'en-XA'), '/intact/', 'the pseudo-language has no copy')
  })

  test('a copy is in its language, finds the app one folder up, and is kept from search engines until reviewed', () => {
    const { fileName, html } = languagePage(SHELL, 'ja', { siteUrl: SITE, indexed: [] })
    assert.equal(fileName, 'ja/index.html')
    assert.match(html, /<html lang="ja">/)
    assert.match(html, /<title>Intact — プライベートな .docx エディター<\/title>/)
    assert.match(html, /<meta name="description" content="ブラウザーで .docx を修正し/)
    assert.match(html, /<meta property="og:locale" content="ja_JP" \/>/)
    assert.match(html, /href="\.\.\/favicon\.ico"/)
    assert.match(html, /src="\.\.\/assets\/index\.js"/)
    assert.match(html, /<meta name="robots" content="noindex" \/>/)
    assert.doesNotMatch(html, /canonical|hreflang/)
    const english = languagePage(SHELL, '', { siteUrl: SITE, indexed: [] })
    assert.equal(english.fileName, 'index.html')
    assert.match(english.html, /<link rel="canonical" href="https:\/\/example\.org\/intact\/" \/>/)
    assert.doesNotMatch(english.html, /hreflang|noindex|og:locale:alternate/)
    assert.match(english.html, /src="\.\/assets\/index\.js"/)
    assert.doesNotMatch(sitemap(SITE, []), /\/ja\/|xhtml/)
  })

  test('once reviewed, every copy names itself canonical and all the copies, English as the default (§7.4)', () => {
    const { html } = languagePage(SHELL, 'ja', { siteUrl: SITE, indexed: ['ja'] })
    assert.doesNotMatch(html, /noindex/)
    assert.match(html, /<link rel="canonical" href="https:\/\/example\.org\/intact\/ja\/" \/>/)
    assert.match(html, /<link rel="alternate" hreflang="en" href="https:\/\/example\.org\/intact\/" \/>/)
    assert.match(html, /<link rel="alternate" hreflang="ja" href="https:\/\/example\.org\/intact\/ja\/" \/>/)
    assert.match(html, /<link rel="alternate" hreflang="x-default" href="https:\/\/example\.org\/intact\/" \/>/)
    assert.doesNotMatch(html, /hreflang="id"/, 'not reviewed')
    assert.match(html, /<meta property="og:locale:alternate" content="en_US" \/>/)
    const english = languagePage(SHELL, '', { siteUrl: SITE, indexed: ['ja'] }).html
    assert.match(english, /<link rel="alternate" hreflang="ja" href="https:\/\/example\.org\/intact\/ja\/" \/>/)
    assert.match(english, /<meta property="og:locale:alternate" content="ja_JP" \/>/)
    // Without the site's address (a self-hosted build), no address is named.
    assert.doesNotMatch(languagePage(SHELL, 'ja', { siteUrl: '', indexed: ['ja'] }).html, /canonical|hreflang/)
    const xml = sitemap(SITE, ['ja'])
    assert.match(xml, /<loc>https:\/\/example\.org\/intact\/ja\/<\/loc>/)
    assert.match(xml, /xmlns:xhtml/)
    assert.equal(xml.match(/hreflang="x-default"/g).length, 2)
    assert.doesNotMatch(xml, /\/id\//)
  })
})

test.describe('the copies, served', () => {
  test.use({ locale: 'en-GB' })

  test('each is served in its language before any script runs', async ({ request }) => {
    const html = await (await request.get('./ja/')).text()
    expect(html).toContain('<html lang="ja">')
    expect(html).toContain('<title>Intact — プライベートな .docx エディター</title>')
    // Reviewed (INDEXED_LANGUAGES): put before search engines.
    expect(html).not.toContain('noindex')
    expect(html).toContain('<meta property="og:locale:alternate" content="en_US" />')
    expect(html).toMatch(/src="\.\.\/assets\/index-[^"]+\.js"/)
    expect(html).toContain('http-equiv="Content-Security-Policy"')
    const id = await (await request.get('./id/')).text()
    expect(id).toContain('<title>Intact — editor .docx yang privat</title>')
  })

  test('the folder decides: the Japanese page is in Japanese whatever the family chose, without errors', async ({ page }) => {
    const errors = []
    page.on('pageerror', (e) => errors.push(e.message))
    page.on('console', (m) => m.type() === 'error' && errors.push(m.text()))
    await page.addInitScript((key) => localStorage.getItem(key) ?? localStorage.setItem(key, 'id'), FAMILY_LANGUAGE)
    await page.goto('./ja/')
    await expect(page.locator('html')).toHaveAttribute('lang', 'ja')
    await expect(page.getByRole('heading', { level: 1 })).toHaveText(HEADING.ja)
    await expect(page).toHaveTitle('Intact — プライベートな .docx エディター')
    await expect(page.locator('select.language')).toHaveValue('ja')
    expect(await stored(page), 'the family’s choice is left as it was').toBe('id')
    // About, in the same copy.
    await page.getByRole('link', { name: 'このアプリについて' }).click()
    await expect(page).toHaveURL(/\/ja\/#\/about$/)
    await expect(page.locator('html')).toHaveAttribute('lang', 'ja')
    // ?lang= comes first.
    await page.goto('./ja/?lang=en')
    await expect(page.getByRole('heading', { level: 1 })).toHaveText(HEADING.en)
    expect(errors).toEqual([])
  })

  test('the Language menu goes to the copy in the language chosen, and saves it for the family', async ({ page }) => {
    await page.goto('./')
    const menu = page.locator('select.language')
    await menu.selectOption('ja')
    await expect(page).toHaveURL(/\/ja\/(#\/)?$/)
    await expect(page.locator('html')).toHaveAttribute('lang', 'ja')
    await expect(page).toHaveTitle('Intact — プライベートな .docx エディター')
    expect(await stored(page)).toBe('ja')
    await menu.selectOption('id')
    await expect(page).toHaveURL(/\/id\/(#\/)?$/)
    await expect(page.locator('html')).toHaveAttribute('lang', 'id')
    // "Same as the browser" (English here) goes back to the English page.
    await menu.selectOption('')
    await expect(page).toHaveURL(/localhost:4173\/(#\/)?$/)
    await expect(page.locator('html')).toHaveAttribute('lang', 'en')
    await expect(page).toHaveTitle('Intact — private .docx editor')
    expect(await stored(page)).toBe('')
    // Reloading keeps the language the address says.
    await menu.selectOption('ja')
    await page.reload()
    await expect(page.locator('html')).toHaveAttribute('lang', 'ja')
  })

  test('offline, a copy opens in its language', async ({ page, context, browserName }) => {
    test.skip(browserName !== 'chromium', 'service workers with offline emulation are checked in Chromium')
    await page.goto('./ja/')
    await page.evaluate(() => navigator.serviceWorker.ready)
    await expect.poll(() => page.evaluate(() => !!navigator.serviceWorker.controller)).toBe(true)
    // The service worker is the app's own, beside the English page, and keeps both copies.
    const { script, cached } = await page.evaluate(async () => {
      const keys = await caches.keys()
      const cache = await caches.open(keys.find((k) => k.startsWith('intact-')))
      return { script: new URL(navigator.serviceWorker.controller.scriptURL).pathname, cached: (await cache.keys()).map((r) => new URL(r.url).pathname) }
    })
    expect(script).toBe('/sw.js')
    expect(cached).toEqual(expect.arrayContaining(['/', '/id/', '/ja/']))
    await context.setOffline(true)
    await page.goto('./id/')
    await expect(page.locator('html')).toHaveAttribute('lang', 'id')
    await expect(page.getByRole('heading', { level: 1 })).toHaveText(HEADING.id)
    await context.setOffline(false)
  })
})
