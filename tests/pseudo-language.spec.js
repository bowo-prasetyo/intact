// The pseudo-language (docs/i18n-family.md §6): with ?lang=en-XA every message Intact shows comes
// out accented, a third longer and in ⟦brackets⟧ (src/i18n.js), so visible text outside brackets
// was never made translatable. The screens listed here are checked; the list grows, screen by
// screen, until it is every screen (the rest are in English for now: see README, Limitations).
// Next: the ribbon's tools, the status bar, then the dialogs (Help, Comments, Review your changes…).
import { test, expect } from '@playwright/test';
import { buildDocx } from './helpers.js';

// Words that are rightly the same in every language: the family's names, keys, file types, the
// standards and Word's own names a message quotes, and the numbering patterns shown as examples.
const NAMES = new Set([
  'Intact', 'Unsent', 'Unsaid', 'Plumb', 'Word', 'Microsoft', 'docx', 'dotx', 'docm', 'dotm', 'PDF', 'Ctrl', 'Shift', 'Alt', 'Esc', 'Cmd', 'Tab',
  'Pasal', 'BAB', 'Aa', 'pt', 'cm', 'mm', 'MLA', 'APA', 'F4', 'A4', 'A5', 'Letter', 'Legal', 'Folio', 'Normal',
]);

// Text on screen and in titles, labels and placeholders that has letters outside ⟦…⟧, apart from
// the document itself, its name and the names above.
async function untranslated(page, root = 'body') {
  return page.evaluate(([names, root]) => {
    const allowed = new Set(names);
    // The user's own text: the document, its name, styles and fonts (the document's own), and the
    // language names in the Language menu (each in its own language).
    const USER = [
      '.docx-page', '.doc-name', 'select.language option', '.style-preview', '[data-style]', 'select[aria-label*="font" i] option',
      '.brand span',
    ].join(',');
    const bad = (text) => {
      const rest = text.replace(/⟦[^⟧]*⟧/g, ' ');
      return (rest.match(/[A-Za-z]{2,}/g) ?? []).some((w) => !allowed.has(w));
    };
    const visible = (el) => el && el.getClientRects().length > 0 && getComputedStyle(el).visibility !== 'hidden';
    const out = [];
    const scope = document.querySelector(root);
    const walker = document.createTreeWalker(scope, NodeFilter.SHOW_TEXT);
    for (let n = walker.nextNode(); n; n = walker.nextNode()) {
      const el = n.parentElement;
      if (!el || el.closest(USER) || el.closest('script, style, svg') || !visible(el)) continue;
      if (bad(n.textContent)) out.push(n.textContent.trim());
    }
    for (const el of scope.querySelectorAll('[title], [aria-label], [placeholder]')) {
      if (el.closest(USER) || !visible(el)) continue;
      for (const attr of ['title', 'aria-label', 'placeholder']) {
        const v = el.getAttribute(attr);
        if (v && bad(v)) out.push(`${attr}: ${v}`);
      }
    }
    return [...new Set(out)];
  }, [[...NAMES], root]);
}

test('the start page is all translatable', async ({ page }) => {
  await page.goto('./?lang=en-XA');
  await expect(page.locator('html')).toHaveAttribute('lang', 'en-XA');
  await expect(page.getByRole('heading', { level: 1 })).toHaveText(/^⟦/);
  expect(await untranslated(page)).toEqual([]);
});

test.describe('with the ribbon', () => {
  test.use({ storageState: { cookies: [], origins: [{ origin: 'http://localhost:4173', localStorage: [{ name: 'intact.ribbon', value: '1' }] }] } });

  test('the editor\'s header and the ribbon\'s tabs are all translatable', async ({ page }) => {
    await page.goto('./?lang=en-XA');
    await page.setInputFiles('input[type=file]', { name: 'letter.docx', mimeType: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document', buffer: await buildDocx('<w:p><w:r><w:t>Dear Sam,</w:t></w:r></w:p>') });
    await expect(page.locator('.docx-page')).toBeVisible();
    expect(await untranslated(page, '.app-header')).toEqual([]);
    await expect(page.getByRole('tab')).toHaveCount(7);
    for (const tab of await page.getByRole('tab').all()) {
      await expect(tab).toHaveText(/^⟦/);
      await expect(tab).toHaveAttribute('title', /^⟦/);
    }
  });
});
