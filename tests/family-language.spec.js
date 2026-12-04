// The family's rules for the interface language (src/familyLanguage.js, docs/i18n-family.md §2):
// the same in Plumb, Intact, Unsaid and Unsent, and tested the same way in each.
//
// The rules' unit tests run once, in Node (they need no browser); the browser tests below check
// that Intact's Language menu, ?lang= and another tab follow them.
import { test, expect } from '@playwright/test'
import assert from 'node:assert/strict'
import {
  LANGUAGE_KEY,
  LANGUAGE_NAMES,
  PSEUDO,
  adoptLanguage,
  addressLanguage,
  bestLanguage,
  onLanguageChanged,
  resolveLanguage,
  saveLanguage,
  savedLanguage,
} from '../src/familyLanguage.js'

// localStorage, as the four apps share it on their one origin.
const items = new Map()
globalThis.localStorage = {
  getItem: (k) => (items.has(k) ? items.get(k) : null),
  setItem: (k, v) => items.set(k, String(v)),
  removeItem: (k) => items.delete(k),
}

const FAMILY = ['en', 'id', 'ja']

test.describe('the rules', () => {
  test.beforeEach(({}, testInfo) => {
    test.skip(testInfo.project.name !== 'chromium', 'in Node: once is enough')
    items.clear()
  })

  test('the key is the one all four apps use', () => {
    assert.equal(LANGUAGE_KEY, 'family.language')
    assert.deepEqual(
      [LANGUAGE_NAMES.en, LANGUAGE_NAMES.id, LANGUAGE_NAMES.ja, LANGUAGE_NAMES[PSEUDO]],
      ['English', 'Bahasa Indonesia', '日本語', 'Pseudo (testing)'],
    )
  })

  test('first the address, then the family’s choice, then the browser, then English', () => {
    const browser = ['id-ID', 'en']
    assert.equal(resolveLanguage('ja', FAMILY, { browser, search: '?lang=id' }), 'id', 'the address, for this page')
    assert.equal(resolveLanguage('ja', FAMILY, { browser, search: '' }), 'ja', 'the family’s choice')
    assert.equal(resolveLanguage('', FAMILY, { browser, search: '' }), 'id', 'no choice: the browser’s')
    assert.equal(resolveLanguage('', FAMILY, { browser: ['de-DE', 'fr'], search: '' }), 'en', 'else English')
    assert.equal(resolveLanguage('', FAMILY, { browser: [], search: '' }), 'en')
  })

  test('an address asking for a language this app hasn’t is ignored; a choice of one shows English', () => {
    assert.equal(resolveLanguage('id', FAMILY, { browser: [], search: '?lang=xx' }), 'id')
    assert.equal(resolveLanguage('', FAMILY, { browser: ['ja'], search: '?lang=' }), 'ja')
    assert.equal(resolveLanguage('ja', ['en', 'id'], { browser: ['id'], search: '' }), 'en', 'chosen, but not here yet')
  })

  test('the same language in another region, or under its old code, is the language', () => {
    assert.equal(bestLanguage(['ja-JP'], FAMILY), 'ja')
    assert.equal(bestLanguage(['in-ID'], FAMILY), 'id', 'Indonesian’s old code')
    assert.equal(bestLanguage(['pt'], ['en', 'pt-BR']), 'pt-BR')
    assert.equal(resolveLanguage('', FAMILY, { browser: [], search: '?lang=ja-JP' }), 'ja')
    assert.equal(resolveLanguage('JA', FAMILY, { browser: [], search: '' }), 'ja')
  })

  test('the pseudo-language, from the address or the choice, in any build', () => {
    assert.equal(resolveLanguage('', FAMILY, { browser: ['ja'], search: '?lang=en-XA' }), PSEUDO)
    assert.equal(resolveLanguage(PSEUDO, FAMILY, { browser: ['ja'], search: '' }), PSEUDO)
  })

  test('the address is read from ?lang=', () => {
    assert.equal(addressLanguage('?lang=ja&x=1'), 'ja')
    assert.equal(addressLanguage('?x=1'), '')
    assert.equal(addressLanguage(''), '')
  })

  test('the choice is saved for the family; nothing saved is not the same as “the browser’s”', () => {
    assert.equal(savedLanguage(), null, 'nobody has chosen')
    saveLanguage('')
    assert.equal(savedLanguage(), '', 'the browser’s, chosen')
    saveLanguage('ja')
    assert.equal(items.get('family.language'), 'ja')
  })

  test('an app’s earlier setting is adopted once, and never over the family’s choice', () => {
    adoptLanguage('')
    assert.equal(savedLanguage(), null, 'an empty setting is no choice')
    adoptLanguage('id')
    assert.equal(savedLanguage(), 'id')
    adoptLanguage('ja')
    assert.equal(savedLanguage(), 'id', 'the family’s choice stands')
    saveLanguage('')
    adoptLanguage('ja')
    assert.equal(savedLanguage(), '', '“the browser’s” is a choice too')
  })

  test('storage that can’t be used leaves the browser to decide', () => {
    const saved = globalThis.localStorage
    globalThis.localStorage = { getItem: () => { throw new Error('blocked') }, setItem: () => { throw new Error('blocked') } }
    try {
      assert.equal(savedLanguage(), null)
      assert.doesNotThrow(() => saveLanguage('ja'))
    } finally {
      globalThis.localStorage = saved
    }
  })

  test('a choice made in another tab, of any of the apps, is passed on', () => {
    const listeners = new Set()
    const had = [globalThis.addEventListener, globalThis.removeEventListener]
    globalThis.addEventListener = (type, fn) => type === 'storage' && listeners.add(fn)
    globalThis.removeEventListener = (type, fn) => listeners.delete(fn)
    try {
      const heard = []
      const stop = onLanguageChanged((choice) => heard.push(choice))
      items.set('family.language', 'ja')
      for (const fn of listeners) fn({ key: 'family.language' })
      for (const fn of listeners) fn({ key: 'editor.prefs.v1' })
      items.delete('family.language')
      for (const fn of listeners) fn({ key: null }) // storage cleared
      assert.deepEqual(heard, ['ja', ''])
      stop()
      assert.equal(listeners.size, 0)
    } finally {
      ;[globalThis.addEventListener, globalThis.removeEventListener] = had
    }
  })
})

// In the browser: Intact follows the rules.
const FAMILY_LANGUAGE = 'family.language'
const stored = (page, key) => page.evaluate((k) => localStorage.getItem(k), key)

test.describe('Intact', () => {
  test.use({ locale: 'en-GB' })

  test('the Language menu chooses for the family: saved under its key', async ({ page }) => {
    await page.goto('./')
    await page.getByRole('combobox', { name: 'Language' }).selectOption('id')
    await expect(page.locator('html')).toHaveAttribute('lang', 'id')
    expect(await stored(page, FAMILY_LANGUAGE)).toBe('id')
    await page.getByRole('combobox', { name: 'Bahasa' }).selectOption('')
    await expect(page.locator('html')).toHaveAttribute('lang', 'en')
    expect(await stored(page, FAMILY_LANGUAGE)).toBe('')
  })

  test('a language another family app chose applies, on opening and in a tab already open', async ({ page, context }) => {
    await page.addInitScript((key) => localStorage.getItem(key) ?? localStorage.setItem(key, 'id'), FAMILY_LANGUAGE)
    await page.goto('./')
    await expect(page.getByRole('heading', { level: 1 })).toHaveText('Ubah yang perlu. Sisanya tetap utuh.')
    // Another app, in another tab on the same origin, chooses English (any page of the origin stands
    // in for it: what counts is the shared key).
    const other = await context.newPage()
    await other.goto('./')
    await other.evaluate((key) => localStorage.setItem(key, 'en'), FAMILY_LANGUAGE)
    await expect(page.getByRole('heading', { level: 1 })).toHaveText('Change what you need. Keep the rest intact.')
    await expect(page.locator('html')).toHaveAttribute('lang', 'en')
  })

  test('Japanese chosen in another family app is Intact\'s language too', async ({ page }) => {
    await page.addInitScript((key) => localStorage.setItem(key, 'ja'), FAMILY_LANGUAGE)
    await page.goto('./')
    await expect(page.locator('html')).toHaveAttribute('lang', 'ja')
    await expect(page.getByRole('heading', { level: 1 })).toHaveText('必要なところだけ変える。 残りはそのまま。')
    expect(await stored(page, FAMILY_LANGUAGE)).toBe('ja')
  })

  test('a family choice Intact has no translation for shows English, and stays the family\'s', async ({ page }) => {
    await page.addInitScript((key) => localStorage.setItem(key, 'ko'), FAMILY_LANGUAGE)
    await page.goto('./')
    await expect(page.locator('html')).toHaveAttribute('lang', 'en')
    await expect(page.getByRole('heading', { level: 1 })).toHaveText('Change what you need. Keep the rest intact.')
    expect(await stored(page, FAMILY_LANGUAGE)).toBe('ko')
  })

  test('?lang= in the address is for that page only, and never saved', async ({ page }) => {
    await page.goto('./?lang=id')
    await expect(page.getByRole('heading', { level: 1 })).toHaveText('Ubah yang perlu. Sisanya tetap utuh.')
    expect(await stored(page, FAMILY_LANGUAGE)).toBeNull()
    await page.goto('./')
    await expect(page.getByRole('heading', { level: 1 })).toHaveText('Change what you need. Keep the rest intact.')
  })

  test('the language Intact saved before the family had one becomes the family’s, once', async ({ page }) => {
    await page.addInitScript(() => {
      if (sessionStorage.getItem('seeded')) return
      sessionStorage.setItem('seeded', '1')
      localStorage.setItem('intact.lang', 'id')
    })
    await page.goto('./')
    await expect(page.locator('html')).toHaveAttribute('lang', 'id')
    expect(await stored(page, FAMILY_LANGUAGE)).toBe('id')
  })
})
