// Keyboard-only editing and navigation workflows. Use a real DOM selection so the tests exercise
// the same caret and keyboard event path as a user, rather than merely focusing a paragraph element.
import { test, expect } from '@playwright/test';
import { buildDocx, openInEditor, download } from './helpers.js';

const DOC = '<w:p><w:r><w:t>Keyboard editing starts here.</w:t></w:r></w:p>'
  + '<w:p><w:pPr><w:pStyle w:val="Heading1"/></w:pPr><w:r><w:t>Section one</w:t></w:r></w:p>'
  + '<w:p><w:r><w:t>Section content.</w:t></w:r></w:p>';

async function caretIn(page, text, offset = 0) {
  await page.evaluate(([needle, at]) => {
    const root = document.querySelector('.docx-page');
    const walker = document.createTreeWalker(root, NodeFilter.SHOW_TEXT);
    for (let node = walker.nextNode(); node; node = walker.nextNode()) {
      const index = node.data.indexOf(needle);
      if (index < 0) continue;
      const range = document.createRange();
      range.setStart(node, index + at);
      range.collapse(true);
      root.focus();
      const selection = getSelection();
      selection.removeAllRanges();
      selection.addRange(range);
      return;
    }
    throw new Error('Text not found: ' + needle);
  }, [text, offset]);
}

test('keyboard-only edit, undo, redo and save retain the intended content', async ({ page }) => {
  await openInEditor(page, await buildDocx(DOC));
  await caretIn(page, 'Keyboard editing starts here.', 'Keyboard editing starts here.'.length);
  await page.keyboard.type(' via keyboard');
  await expect(page.locator('.docx-page > p').first()).toContainText('via keyboard');
  await page.keyboard.press('ControlOrMeta+z');
  await expect(page.locator('.docx-page > p').first()).not.toContainText('via keyboard');
  await page.keyboard.press('ControlOrMeta+Shift+z');
  await expect(page.locator('.docx-page > p').first()).toContainText('via keyboard');
  const { xml } = await download(page);
  expect(xml).toContain('Keyboard editing starts here. via keyboard');
});

test('toolbar is reachable by keyboard and exposes named controls', async ({ page }) => {
  await openInEditor(page, await buildDocx(DOC));
  const toolbar = page.getByRole('toolbar').first();
  await expect(toolbar).toBeVisible();
  await page.keyboard.press('Alt+F10');
  await expect(toolbar.locator(':focus')).toBeFocused();
  await expect(toolbar.getByRole('button', { name: 'Undo' })).toHaveCount(1);
  await expect(toolbar.getByRole('button', { name: 'Redo' })).toHaveCount(1);
  await page.keyboard.press('Escape');
});

test('document outline is keyboard navigable and marks the current heading', async ({ page }) => {
  await openInEditor(page, await buildDocx(DOC));
  // Use the persistent status-bar control: the ribbon's View-tab control is not
  // present in the accessibility tree until that tab is selected.
  const toggle = page.locator('button.nav-toggle');
  await expect(toggle).toBeVisible();
  await toggle.focus();
  await page.keyboard.press('Enter');
  const headings = page.getByRole('navigation', { name: 'Headings' });
  await expect(headings).toBeVisible();
  const heading = headings.getByRole('button', { name: 'Section one' });
  await expect(heading).toBeVisible();
  await heading.focus();
  await page.keyboard.press('Enter');
  await expect(heading).toHaveAttribute('aria-current', 'location');
  await expect(page.locator('.docx-page')).toBeFocused();
});
