// The family (src/family.js): Unsent hands Intact a Word document over Intact's own tab protocol
// (tabs.js), and Intact offers Unsent a file it can't open. The test build sets the family's origin
// to this server; the other app's side is played by a page of the same origin.
import { test, expect } from '@playwright/test';
import { readFileSync } from 'node:fs';
import { buildDocx, openInEditor } from './helpers.js';

const para = (text) => `<w:p><w:r><w:t>${text}</w:t></w:r></w:p>`;

test('a Word document handed over by Unsent opens, as from another tab', async ({ page, context }) => {
  const bytes = [...await buildDocx(para('Dear hiring manager'))];
  // Unsent's side (src/family/handoff.ts there): it answers on Intact's channel, sending the name too.
  const unsent = await context.newPage();
  await unsent.goto('./');
  await unsent.evaluate((bytes) => {
    const ch = new BroadcastChannel('intact-tabs');
    const file = new File([new Uint8Array(bytes)], 'Cover_letter.docx', { type: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document' });
    ch.onmessage = ({ data }) => { if (data?.want === 'token-from-unsent') ch.postMessage({ token: 'token-from-unsent', file, name: file.name }); };
  }, bytes);
  await page.goto('./#/?receive=token-from-unsent');
  await expect(page.locator('.docx-page')).toHaveText('Dear hiring manager');
  await expect(page).toHaveTitle('Cover_letter.docx – Intact');
});

test('a PDF dropped on the start page is offered to Unsent, and handed over', async ({ page, context }) => {
  await page.goto('./');
  const dt = await page.evaluateHandle(() => {
    const dt = new DataTransfer();
    dt.items.add(new File(['%PDF-1.7\n%%EOF\n'], 'scan.pdf', { type: 'application/pdf' }));
    return dt;
  });
  await page.locator('.home').dispatchEvent('drop', { dataTransfer: dt });
  await expect(page.getByRole('alert')).toContainText('scan.pdf isn’t a Word document, so Intact can’t open it. Unsent, from the same family');
  const offer = page.getByTestId('unsent-offer');
  const [tab] = await Promise.all([context.waitForEvent('page'), offer.getByRole('button', { name: 'Open it in Unsent' }).click()]);
  const token = /^http:\/\/localhost:4173\/unsent\/#receive=([\w-]+)$/.exec(tab.url())?.[1];
  expect(token).toBeTruthy();
  // Unsent's side, asking on its channel as its start page does.
  const got = await tab.evaluate((token) => new Promise((resolve) => {
    const ch = new BroadcastChannel('unsent-tabs');
    const timer = setTimeout(() => resolve(null), 5000);
    ch.onmessage = async ({ data }) => {
      if (data?.token !== token) return;
      clearTimeout(timer);
      resolve({ name: data.name, text: await data.file.text() });
    };
    ch.postMessage({ want: token });
  }), token);
  expect(got).toEqual({ name: 'scan.pdf', text: '%PDF-1.7\n%%EOF\n' });
});

test('an old .doc file gets the Word message, not Unsent', async ({ page }) => {
  await page.goto('./');
  const dt = await page.evaluateHandle(() => {
    const dt = new DataTransfer();
    dt.items.add(new File(['x'], 'old.doc', { type: 'application/msword' }));
    return dt;
  });
  await page.locator('.home').dispatchEvent('drop', { dataTransfer: dt });
  await expect(page.getByRole('alert')).toContainText('Please choose a Word file');
  await expect(page.getByTestId('unsent-offer')).toHaveCount(0);
});

test('a Markdown file dropped on the start page is offered to Plumb, and handed over', async ({ page, context }) => {
  await page.goto('./');
  const dt = await page.evaluateHandle(() => {
    const dt = new DataTransfer();
    dt.items.add(new File(['# Notes\n'], 'notes.md', { type: 'text/markdown' }));
    return dt;
  });
  await page.locator('.home').dispatchEvent('drop', { dataTransfer: dt });
  await expect(page.getByRole('alert')).toContainText('notes.md isn’t a Word document, so Intact can’t open it. Plumb, its sibling, edits text files');
  const [tab] = await Promise.all([context.waitForEvent('page'), page.getByTestId('unsent-offer').getByRole('button', { name: 'Open it in Plumb' }).click()]);
  const token = /^http:\/\/localhost:4173\/plumb\/#\/\?receive=([\w-]+)$/.exec(tab.url())?.[1];
  expect(token).toBeTruthy();
  const got = await tab.evaluate((token) => new Promise((resolve) => {
    const ch = new BroadcastChannel('plumb-tabs');
    const timer = setTimeout(() => resolve(null), 5000);
    ch.onmessage = async ({ data }) => {
      if (data?.token !== token) return;
      clearTimeout(timer);
      resolve({ name: data.name, text: await data.file.text() });
    };
    ch.postMessage({ want: token });
  }), token);
  expect(got).toEqual({ name: 'notes.md', text: '# Notes\n' });
});

test('the About page names the family', async ({ page }) => {
  await page.goto('./#/about');
  const family = page.locator('h2#family + p');
  await expect(family.getByRole('link', { name: 'Unsent' })).toHaveAttribute('href', 'http://localhost:4173/unsent/');
  await expect(family.getByRole('link', { name: 'Unsaid' })).toHaveAttribute('href', 'http://localhost:4173/unsaid/');
  await expect(family.getByRole('link', { name: 'Plumb' })).toHaveAttribute('href', 'http://localhost:4173/plumb/');
});

test('the About page links to Instruments, the page of all the apps', async ({ page }) => {
  await page.goto('./#/about');
  const link = page.locator('p.instruments').getByRole('link', { name: 'Instruments, all apps by Bowo Prasetyo' });
  await expect(link).toHaveAttribute('href', 'https://bowo-prasetyo.github.io/projects/');
  await expect(link.locator('svg')).toHaveAttribute('aria-hidden', 'true');
});

test('the link to Instruments opens its page in the interface’s language', async ({ page }) => {
  const instruments = page.locator('p.instruments a');
  for (const [folder, href] of [['', 'https://bowo-prasetyo.github.io/projects/'], ['id/', 'https://bowo-prasetyo.github.io/projects/id/'], ['ja/', 'https://bowo-prasetyo.github.io/projects/ja/']]) {
    await page.goto(`./${folder}#/about`);
    await expect(instruments, folder || 'English').toHaveAttribute('href', href);
  }
  // A language chosen in the menu (on the start page, which has it) is the one About links to.
  await page.goto('./');
  await page.locator('select.language').selectOption('id');
  await page.evaluate(() => { location.hash = '#/about'; });
  await expect(instruments).toHaveAttribute('href', 'https://bowo-prasetyo.github.io/projects/id/');
  // The pseudo-language is English underneath: the English page.
  await page.goto('./?lang=en-XA#/about');
  await expect(instruments).toHaveAttribute('href', 'https://bowo-prasetyo.github.io/projects/');
});

test('family-pages.json lists the home of every app Intact links or hands files to', () => {
  const list = JSON.parse(readFileSync(new URL('../src/family-pages.json', import.meta.url), 'utf8'));
  expect(list.self).toBe('intact');
  expect(list.page).toContain('{slug}');
  for (const app of ['unsent', 'unsaid', 'plumb']) expect(list.links[app], app).toContain('');
});

test('the unsaved-changes list says clearing the shared site’s data removes it, for all four apps', async ({ page }) => {
  await openInEditor(page, await buildDocx(para('The fee is due.')), 'fees.docx');
  await page.locator('.docx-page p').first().click();
  await page.keyboard.press('End');
  await page.keyboard.type(' Pay by Friday.');
  await expect(page.locator('.statusbar .draft-status')).toHaveText('Changes kept on this device');
  await page.reload();
  const note = page.getByRole('region', { name: 'Unsaved changes on this device' }).getByTestId('shared-site-note');
  await expect(note).toContainText('Intact shares its web address with Unsent, Unsaid and Plumb, so clearing that site’s data');
});
