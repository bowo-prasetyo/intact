// Keyboard-only editing and navigation workflows: no pointer interaction after opening the document.
import { test, expect } from '@playwright/test';
import { buildDocx, openInEditor, download } from './helpers.js';

const DOC = '<w:p><w:r><w:t>Keyboard editing starts here.</w:t></w:r></w:p>'
  + '<w:p><w:pPr><w:pStyle w:val="Heading1"/></w:pPr><w:r><w:t>Section one</w:t></w:r></w:p>'
  + '<w:p><w:r><w:t>Section content.</w:t></w:r></w:p>';

test('keyboard-only edit, undo, redo and save retain the intended content', async ({ page }) => {
  await openInEditor(page, await buildDocx(DOC));
  const paragraph = page.locator('.docx-page > p').first();
  await paragraph.focus();
  await page.keyboard.press('ControlOrMeta+End');
  await page.keyboard.type(' via keyboard');
  await expect(paragraph).toContainText('via keyboard');
  await page.keyboard.press('ControlOrMeta+z');
  await expect(paragraph).not.toContainText('via keyboard');
  await page.keyboard.press('ControlOrMeta+Shift+z');
  await expect(paragraph).toContainText('via keyboard');
  const { xml } = await download(page);
  expect(xml).toContain('Keyboard editing starts here. via keyboard');
});

test('the toolbar is reachable by keyboard and exposes named controls', async ({ page }) => {
  await openInEditor(page, await buildDocx(DOC));
  const toolbar = page.getByRole('toolbar').first();
  await expect(toolbar).toBeVisible();
  await page.keyboard.press('Alt+F10');
  await expect(toolbar.locator(':focus')).toBeFocused();
  await expect(toolbar.getByRole('button', { name: 'Undo' })).toHaveCount(1);
  await expect(toolbar.getByRole('button', { name: 'Redo' })).toHaveCount(1);
  await page.keyboard.press('Escape');
  await expect(page.locator('.docx-page').first()).toBeFocused();
});

test('document outline navigation is exposed as a named navigation landmark', async ({ page }) => {
  await openInEditor(page, await buildDocx(DOC));
  const open = page.getByRole('button', { name: /navigation pane|headings/i }).first();
  await expect(open).toBeVisible();
  await open.focus();
  await page.keyboard.press('Enter');
  const headings = page.getByRole('navigation', { name: 'Headings' });
  await expect(headings).toBeVisible();
  await expect(headings.getByRole('button', { name: 'Section one' })).toBeVisible();
  await headings.getByRole('button', { name: 'Section one' }).focus();
  await page.keyboard.press('Enter');
  await expect(page.locator('.statusbar [role=status]')).toContainText(/Section one|Heading/i);
});
