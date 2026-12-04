// The catalog check (docs/i18n-family.md §6): the messages the code shows, the English catalog made
// from them (src/locales/en.json, `npm run i18n:extract`), and the translations checked against it.
// It reads files only, so it runs once, in Node, not in each browser.
import { test, expect } from '@playwright/test';
import fs from 'node:fs';
import { englishCatalog, readCatalog } from '../scripts/i18n-messages.mjs';

test.beforeEach(({}, testInfo) => test.skip(testInfo.project.name !== 'chromium', 'files only: once is enough'));

const TRANSLATIONS = ['id', 'ja'];
const en = readCatalog('en');
const placeholders = (message) => [...message.matchAll(/\{\{\s*(\w+)\s*\}\}/g)].map((m) => m[1]).sort();

test('the English catalog is the messages the code shows (npm run i18n:extract)', () => {
  expect(en).toEqual(englishCatalog(TRANSLATIONS));
});

test('every English message is its own key, with placeholders written {{name}}', () => {
  for (const [key, message] of Object.entries(en)) {
    expect(message, key).toBe(key);
    expect(key, 'a placeholder written {name}, the old way').not.toMatch(/(?<![{$\\])\{[A-Za-z_]\w*\}(?!\})/);
  }
});

for (const lang of TRANSLATIONS) {
  test(`${lang}: every message is one the code shows, with the same placeholders`, () => {
    const catalog = readCatalog(lang);
    for (const [key, message] of Object.entries(catalog)) {
      expect(Object.hasOwn(en, key), `${lang}.json translates a message the code no longer shows: ${key}`).toBe(true);
      expect(typeof message === 'string' && message.trim() !== '', key).toBe(true);
      expect(placeholders(message), key).toEqual(placeholders(key));
    }
  });

  test(`${lang}: the messages not translated yet are exactly those listed, so a new one is translated before it merges`, () => {
    const listed = JSON.parse(fs.readFileSync(new URL('./i18n-untranslated.json', import.meta.url), 'utf8'))[lang] ?? [];
    const catalog = readCatalog(lang);
    const untranslated = Object.keys(en).filter((key) => !Object.hasOwn(catalog, key)).sort();
    expect(untranslated, 'not translated and not on the list (translate it), or on the list but translated or gone (take it off)').toEqual([...listed].sort());
  });
}
