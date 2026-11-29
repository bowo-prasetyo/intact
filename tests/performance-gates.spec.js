// Performance and session-stability gates. Budgets are intentionally broad enough for shared CI
// runners; measurements are retained in annotations and logs so they can be tightened from data.
import { test, expect } from '@playwright/test';
import { buildDocx, openInEditor, download } from './helpers.js';

test('400-paragraph open/edit/save stays within the regression budget', async ({ page }, info) => {
  test.setTimeout(120_000);
  const count = 400;
  const body = Array.from({ length: count }, (_, i) => '<w:p><w:r><w:t>Performance paragraph ' + (i + 1) + ' with realistic text to retain through a save.</w:t></w:r></w:p>').join('');
  const fixture = await buildDocx(body);
  let started = Date.now();
  await openInEditor(page, fixture, 'performance-400.docx');
  const openMs = Date.now() - started;
  await expect(page.locator('.docx-page > p')).toHaveCount(count);
  const target = page.locator('.docx-page > p').nth(199);
  await target.click();
  await page.keyboard.press('End');
  await page.keyboard.type(' [benchmarked]');
  started = Date.now();
  const saved = await download(page);
  const saveMs = Date.now() - started;
  info.annotations.push({ type: 'open-ms', description: String(openMs) }, { type: 'save-ms', description: String(saveMs) });
  console.log('Performance gate ' + info.project.name + ': open=' + openMs + 'ms save=' + saveMs + 'ms');
  expect(openMs, 'opening a 400-paragraph document').toBeLessThan(45_000);
  expect(saveMs, 'saving a 400-paragraph document').toBeLessThan(45_000);
  expect(await saved.zip.file('word/document.xml').async('string')).toContain('[benchmarked]');
});

test('a long editing session survives repeated open/edit/save/close cycles', async ({ page }) => {
  test.setTimeout(120_000);
  const fixture = await buildDocx('<w:p><w:r><w:t>Session stability baseline.</w:t></w:r></w:p>');
  for (let i = 0; i < 6; i++) {
    await openInEditor(page, fixture, 'session-' + i + '.docx');
    const p = page.locator('.docx-page > p').first();
    await p.click();
    await page.keyboard.press('End');
    await page.keyboard.type(' edit-' + i);
    const saved = await download(page);
    expect(await saved.zip.file('word/document.xml').async('string')).toContain('edit-' + i);
    await page.getByRole('button', { name: 'Close' }).click();
    await expect(page.locator('.docx-page')).toHaveCount(0);
  }
});

test('chromium heap remains bounded across repeated document lifecycles', async ({ page, browserName }) => {
  test.skip(browserName !== 'chromium', 'Heap measurements require Chromium DevTools Protocol.');
  test.setTimeout(120_000);
  const cdp = await page.context().newCDPSession(page);
  await cdp.send('Runtime.enable');
  await cdp.send('HeapProfiler.enable');
  const fixture = await buildDocx('<w:p><w:r><w:t>Heap lifecycle fixture.</w:t></w:r></w:p>');
  const samples = [];
  for (let i = 0; i < 5; i++) {
    await openInEditor(page, fixture, 'heap-' + i + '.docx');
    await page.locator('.docx-page > p').click();
    await page.keyboard.press('End');
    await page.keyboard.type(' lifecycle-' + i);
    await page.getByRole('button', { name: 'Close' }).click();
    await expect(page.locator('.docx-page')).toHaveCount(0);
    await cdp.send('HeapProfiler.collectGarbage');
    const usage = await cdp.send('Runtime.getHeapUsage');
    samples.push(usage.usedSize);
  }
  const growth = Math.max(...samples.slice(2)) - Math.min(...samples.slice(0, 2));
  console.log('Chromium post-GC heap samples: ' + samples.join(', ') + '; retained growth=' + growth);
  expect(growth, 'retained JS heap should not grow without bound across closed documents').toBeLessThan(48 * 1024 * 1024);
  await cdp.detach();
});
