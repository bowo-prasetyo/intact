// Independent package-level checks after round-trip saves. These assertions deliberately inspect
// the ZIP/OOXML package rather than relying on Intact's own parser to validate its output.
import { test, expect } from '@playwright/test';
import JSZip from 'jszip';
import path from 'node:path';
import fs from 'node:fs';
import { buildDocx, openInEditor, download, KITCHEN_SINK } from './helpers.js';

const DIR = path.join(process.cwd(), 'tests/fixtures');
const FIXTURES = fs.readdirSync(DIR).filter((n) => n.endsWith('.docx'));

async function validatePackage(page, zip) {
  const names = Object.keys(zip.files).filter((n) => !zip.files[n].dir);
  expect(names).toContain('[Content_Types].xml');
  expect(names).toContain('_rels/.rels');
  expect(names).toContain('word/document.xml');

  const parsed = await page.evaluate(async (sources) => {
    const parse = (xml, name) => {
      const doc = new DOMParser().parseFromString(xml, 'application/xml');
      const errors = doc.getElementsByTagName('parsererror');
      if (errors.length) throw new Error(name + ': ' + errors[0].textContent);
      return doc;
    };
    const types = parse(sources.types, '[Content_Types].xml');
    const defaults = new Set([...types.getElementsByTagNameNS('*', 'Default')].map((e) => e.getAttribute('Extension').toLowerCase()));
    const overrides = new Set([...types.getElementsByTagNameNS('*', 'Override')].map((e) => decodeURIComponent(e.getAttribute('PartName').replace('/', ''))));
    const missingTypes = sources.names.filter((n) => n !== '[Content_Types].xml' && !overrides.has(n) && !defaults.has(n.split('.').pop().toLowerCase()));
    const malformed = [];
    for (const [name, xml] of Object.entries(sources.xml)) {
      try { parse(xml, name); } catch (e) { malformed.push(String(e.message)); }
    }
    const dangling = [];
    const duplicateIds = [];
    for (const [name, xml] of Object.entries(sources.rels)) {
      const doc = parse(xml, name);
      const ids = [...doc.getElementsByTagNameNS('*', 'Relationship')].map((e) => e.getAttribute('Id'));
      if (new Set(ids).size !== ids.length) duplicateIds.push(name);
      const base = name.includes('_rels/') ? name.slice(0, name.indexOf('_rels/')) : '';
      for (const rel of doc.getElementsByTagNameNS('*', 'Relationship')) {
        if (rel.getAttribute('TargetMode') === 'External') continue;
        const target = decodeURIComponent(rel.getAttribute('Target'));
        const resolved = target.startsWith('/') ? target.slice(1) : new URL(target, 'https://package.invalid/' + base).pathname.slice(1);
        if (!sources.names.includes(resolved)) dangling.push(name + ' -> ' + target + ' (' + resolved + ')');
      }
    }
    const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
    const main = parse(sources.xml['word/document.xml'], 'word/document.xml');
    const root = main.documentElement;
    const body = root.getElementsByTagNameNS(W, 'body')[0];
    const sections = body ? [...body.getElementsByTagNameNS(W, 'sectPr')] : [];
    const docPr = [...main.getElementsByTagNameNS('http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing', 'docPr')].map((e) => e.getAttribute('id'));
    return { missingTypes, malformed, dangling, duplicateIds, root: root.localName, namespace: root.namespaceURI, hasBody: !!body, sectionCount: sections.length, duplicateDrawingIds: new Set(docPr).size !== docPr.length };
  }, {
    names,
    types: await zip.file('[Content_Types].xml').async('string'),
    xml: Object.fromEntries(await Promise.all(names.filter((n) => n.endsWith('.xml') || n.endsWith('.rels')).map(async (n) => [n, await zip.file(n).async('string')]))),
    rels: Object.fromEntries(await Promise.all(names.filter((n) => n.endsWith('.rels')).map(async (n) => [n, await zip.file(n).async('string')]))),
  });
  expect(parsed.malformed, 'all XML parts are well-formed').toEqual([]);
  expect(parsed.missingTypes, 'every package part has a content type').toEqual([]);
  expect(parsed.dangling, 'all internal relationships resolve to package parts').toEqual([]);
  expect(parsed.duplicateIds, 'relationship IDs are unique within each relationship part').toEqual([]);
  expect(parsed.root).toBe('document');
  expect(parsed.namespace).toBe('http://schemas.openxmlformats.org/wordprocessingml/2006/main');
  expect(parsed.hasBody).toBe(true);
  expect(parsed.sectionCount).toBeGreaterThan(0);
  expect(parsed.duplicateDrawingIds, 'drawing non-visual IDs are unique').toBe(false);
}

test('the edited kitchen-sink package remains independently well-formed and referentially complete', async ({ page }) => {
  await openInEditor(page, await buildDocx(KITCHEN_SINK));
  const last = page.locator('.docx-page > p').last();
  await last.click();
  await page.keyboard.press('End');
  await page.keyboard.type(' integrity');
  const { zip } = await download(page);
  await validatePackage(page, zip);
});

for (const name of FIXTURES) {
  test('independent OOXML validation: ' + name, async ({ page }) => {
    const input = fs.readFileSync(path.join(DIR, name));
    await openInEditor(page, input, name);
    const { zip } = await download(page);
    await validatePackage(page, zip);
  });
}

test('repeated edit/save cycles preserve every unrelated package part', async ({ page }) => {
  await openInEditor(page, await buildDocx(KITCHEN_SINK));
  let previous = (await download(page)).zip;
  for (let cycle = 0; cycle < 3; cycle++) {
    await page.getByRole('button', { name: 'Close' }).click();
    await openInEditor(page, await previous.generateAsync({ type: 'nodebuffer' }), 'repeat.docx');
    const p = page.locator('.docx-page > p').last();
    await p.click();
    await page.keyboard.press('End');
    await page.keyboard.type(' cycle' + (cycle + 1));
    const saved = await download(page);
    await validatePackage(page, saved.zip);
    expect(await saved.zip.file('word/document.xml').async('string')).toContain('cycle' + (cycle + 1));
    previous = saved.zip;
  }
});
