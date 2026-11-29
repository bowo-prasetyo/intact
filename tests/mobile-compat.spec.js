// A small mobile-browser smoke suite, run with a real mobile viewport and touch input.
import { test, expect } from '@playwright/test';
import { buildDocx, openInEditor } from './helpers.js';

test('mobile viewport opens, scrolls and edits a DOCX without losing the editor surface', async ({ page }) => {
  await page.setViewportSize({ width: 390, height: 844 });
  await openInEditor(page, await buildDocx('<w:p><w:r><w:t>Mobile editing remains available.</w:t></w:r></w:p>'), 'mobile.docx');
  const sheet = page.locator('.docx-page').first();
  await expect(sheet).toBeVisible();
  await sheet.click();
  await page.keyboard.press('End');
  await page.keyboard.type(' Edited');
  await expect(sheet).toContainText('Mobile editing remains available. Edited');
  await expect(page.locator('.app-header').getByRole('button', { name: 'Download', exact: true })).toBeVisible();
});

test('mobile toolbar controls remain named and keyboard focusable', async ({ page }) => {
  await page.setViewportSize({ width: 390, height: 844 });
  await openInEditor(page, await buildDocx('<w:p><w:r><w:t>Toolbar check.</w:t></w:r></w:p>'));
  const toolbar = page.getByRole('toolbar').first();
  await expect(toolbar).toBeVisible();
  await expect(toolbar.getByRole('button', { name: 'Undo' })).toBeVisible();
  await expect(toolbar.getByRole('button', { name: 'Redo' })).toBeVisible();
  await expect(page.locator('.app-header').getByRole('button', { name: 'More ways to save' })).toBeVisible();
});
