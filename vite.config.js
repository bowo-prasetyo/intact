import { readFileSync, readdirSync, statSync } from 'node:fs';
import { createHash } from 'node:crypto';
import { join, relative } from 'node:path';
import { defineConfig } from 'vite';
import vue from '@vitejs/plugin-vue';
import { INDEXED_LANGUAGES, PAGE_DESCRIPTION, PAGE_LANGUAGES, PAGE_TITLE, indexedLanguages, isIndexedLanguage, ogLocale } from './src/pageLanguages.js';

const pkg = JSON.parse(readFileSync(new URL('./package.json', import.meta.url), 'utf8'));

// The Content Security Policy of the built app: the "Private" promise, enforced by the browser.
// Nothing but the app's own files loads, and the page can't connect anywhere (connect-src 'none'):
// a document opened here can't be sent off, by the app or by anything injected into it. Pictures and
// fonts come from the document as blob: or data: URLs. Styles are inline (the document's formatting
// is applied as style attributes and a generated stylesheet), so 'unsafe-inline' is needed for
// styles, never for scripts. Self-hosters can send it as a header too, with frame-ancestors (which
// a <meta> can't set): see "Self-hosting" in the README.
export const CSP = [
  "default-src 'none'",
  "script-src 'self'",
  "style-src 'self' 'unsafe-inline'",
  "img-src 'self' blob: data:",
  "font-src 'self' blob: data:",
  "media-src 'self' blob: data:",
  "connect-src 'none'",
  "worker-src 'self'",
  "manifest-src 'self'",
  "base-uri 'none'",
  "form-action 'none'",
  "object-src 'none'",
  "frame-src 'none'",
].join('; ');

/** Every file under `dir`, as paths relative to it. */
function filesIn(dir) {
  const out = [];
  for (const name of readdirSync(dir)) {
    const path = join(dir, name);
    if (statSync(path).isDirectory()) out.push(...filesIn(path).map((p) => `${name}/${p}`));
    else out.push(relative(dir, path));
  }
  return out;
}

// SITE_URL: the site's public address, ending in "/" (https://<user>.github.io/<repo>/), for
// canonical links, hreflang links and sitemap.xml. The deploy workflow sets it; a build without it
// (a self-hosted copy, the tests) names no address and writes no sitemap.
const SITE_URL = process.env.SITE_URL ? process.env.SITE_URL.replace(/\/?$/, '/') : '';

const escapeHtml = (s) => s.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');
const readCatalog = (lang) => JSON.parse(readFileSync(new URL(`./src/locales/${lang}.json`, import.meta.url), 'utf8'));

/** The copy of the page in `lang` ('' for English): its folder, its title and description, and its <head>. */
export function languagePage(shell, lang, { siteUrl = SITE_URL, indexed = INDEXED_LANGUAGES, catalog = lang ? readCatalog(lang) : {} } = {}) {
  const tr = (english) => catalog[english] || english;
  const path = lang ? `${lang}/` : '';
  const alternates = indexedLanguages(indexed).length > 1 ? indexedLanguages(indexed) : [];
  const head = [
    `<meta property="og:type" content="website" />`,
    `<meta property="og:site_name" content="Intact" />`,
    `<meta property="og:title" content="${escapeHtml(tr(PAGE_TITLE))}" />`,
    `<meta property="og:description" content="${escapeHtml(tr(PAGE_DESCRIPTION))}" />`,
    `<meta property="og:locale" content="${ogLocale(lang)}" />`,
  ];
  if (!isIndexedLanguage(lang, indexed)) {
    // Not reviewed yet (§7.9): reachable, but kept from search engines.
    head.push('<meta name="robots" content="noindex" />');
  } else {
    for (const l of alternates) if (l !== (lang || 'en')) head.push(`<meta property="og:locale:alternate" content="${ogLocale(l)}" />`);
    if (siteUrl) {
      head.push(`<link rel="canonical" href="${escapeHtml(siteUrl + path)}" />`, `<meta property="og:url" content="${escapeHtml(siteUrl + path)}" />`);
      // Every copy names all of them, and English as the default (§7.4).
      for (const l of alternates) head.push(`<link rel="alternate" hreflang="${l}" href="${escapeHtml(siteUrl + (l === 'en' ? '' : `${l}/`))}" />`);
      if (alternates.length) head.push(`<link rel="alternate" hreflang="x-default" href="${escapeHtml(siteUrl)}" />`);
    }
  }
  let html = shell
    .replace(/<html lang="[^"]*">/, () => `<html lang="${lang || 'en'}">`)
    .replace(/<title>[^<]*<\/title>/, () => `<title>${escapeHtml(tr(PAGE_TITLE))}</title>`)
    .replace(/(<meta name="description" content=")[^"]*(")/, (_, open, close) => `${open}${escapeHtml(tr(PAGE_DESCRIPTION))}${close}`)
    .replace(/\n\s*<\/head>/, () => `\n${head.map((tag) => `    ${tag}\n`).join('')}  </head>`);
  // The app's files are beside the English page: one folder up from a copy.
  if (lang) html = html.replace(/(\s(?:src|href)=")\.\//g, '$1../');
  return { fileName: `${path}index.html`, html };
}

/** sitemap.xml: the page and its copies put before search engines, each naming all of them (§7.4). */
export function sitemap(siteUrl, indexed = INDEXED_LANGUAGES) {
  const languages = indexedLanguages(indexed);
  const url = (l) => escapeHtml(siteUrl + (l === 'en' ? '' : `${l}/`));
  const links = languages.length > 1 ? [...languages.map((l) => [l, url(l)]), ['x-default', url('en')]].map(([l, href]) => `\n    <xhtml:link rel="alternate" hreflang="${l}" href="${href}" />`).join('') : '';
  const entries = languages.map((l) => `  <url>\n    <loc>${url(l)}</loc>${links}\n  </url>`).join('\n');
  return `<?xml version="1.0" encoding="UTF-8"?>\n<urlset xmlns="http://www.sitemaps.org/schemas/sitemap/0.9"${links ? ' xmlns:xhtml="http://www.w3.org/1999/xhtml"' : ''}>\n${entries}\n</urlset>\n`;
}

/**
 * Production only: writes the page's copy in each language of PAGE_LANGUAGES, in its folder
 * (id/index.html, ja/index.html: docs/i18n-family.md §7), with the English page's <head> filled in
 * the same way; and, with SITE_URL, sitemap.xml and robots.txt.
 */
function languagePages() {
  return {
    name: 'intact-language-pages',
    apply: 'build',
    // After Vite has written index.html into the bundle.
    enforce: 'post',
    generateBundle(_, bundle) {
      const index = bundle['index.html'];
      const shell = String(index.source);
      index.source = languagePage(shell, '').html;
      for (const lang of PAGE_LANGUAGES) {
        const { fileName, html } = languagePage(shell, lang);
        this.emitFile({ type: 'asset', fileName, source: html });
      }
      if (SITE_URL) {
        this.emitFile({ type: 'asset', fileName: 'sitemap.xml', source: sitemap(SITE_URL) });
        this.emitFile({ type: 'asset', fileName: 'robots.txt', source: `User-agent: *\nAllow: /\nSitemap: ${SITE_URL}sitemap.xml\n` });
      }
    },
  };
}

/**
 * Production only: puts the CSP in index.html, and writes sw.js, the service worker that keeps the
 * app's own files for offline use (see src/sw-template.js). The dev server needs inline scripts
 * and a websocket for hot reloading, so it runs without either.
 */
function hardening() {
  return {
    name: 'intact-hardening',
    apply: 'build',
    transformIndexHtml(html) {
      return html.replace('<meta charset="UTF-8" />', `<meta charset="UTF-8" />\n    <meta http-equiv="Content-Security-Policy" content="${CSP}" />`);
    },
    generateBundle(_, bundle) {
      const publicFiles = filesIn('public');
      // Each language's copy of the page too (written later, by languagePages), at the address it is
      // opened at: ja/index.html as ./ja/. Two small files, so a copy opens offline as it is.
      const files = ['./', ...PAGE_LANGUAGES.map((l) => `${l}/`), ...publicFiles, ...Object.keys(bundle)].filter((f) => f !== 'sw.js').sort();
      const version = createHash('sha256').update(`${pkg.version}\n${files.join('\n')}`).digest('hex').slice(0, 12);
      const template = readFileSync('src/sw-template.js', 'utf8');
      this.emitFile({
        type: 'asset',
        fileName: 'sw.js',
        source: template
          .replace('__VERSION__', version)
          .replace('__FILES__', JSON.stringify(files.map((f) => (f === './' ? f : `./${f}`))))
          .replace('__PAGE_LANGUAGES__', JSON.stringify(PAGE_LANGUAGES)),
      });
    },
  };
}

// `base: './'` makes the build work from any GitHub Pages sub-path (https://<user>.github.io/<repo>/).
export default defineConfig({
  base: './',
  plugins: [vue(), languagePages(), hardening()],
  // FEEDBACK_URL: where the About page's Feedback link goes (the project's public issue form). A
  // self-hosted build can send people to its own form instead, or show no link, with an empty value:
  // FEEDBACK_URL= npm run build. The link is a plain link the person follows; Intact sends nothing.
  define: {
    __APP_VERSION__: JSON.stringify(pkg.version),
    __FEEDBACK_URL__: JSON.stringify(process.env.FEEDBACK_URL ?? 'https://github.com/bowo-prasetyo/intact/issues/new?template=feedback.yml'),
  },
});
