// The messages Intact's code shows (see src/i18n.js): Intact's message key is its English text, so
// the English catalog, src/locales/en.json, is found in the code rather than written by hand. A
// message is a string literal given to t(): t('Page setup'), or each choice of one,
// t(n === 1 ? '1 page' : '{{n}} pages'), or tn(n, '1 page', '{{n}} pages'); or a literal marked msg('…') in a table that t() is
// given later. `npm run i18n:extract` writes en.json; tests/i18n-catalog.spec.js checks it is up to
// date, and checks the translations against it.
import fs from 'node:fs';
import path from 'node:path';

const ROOT = path.resolve(path.dirname(new URL(import.meta.url).pathname), '..');
const SRC = path.join(ROOT, 'src');

export const catalogPath = (lang) => path.join(SRC, 'locales', `${lang}.json`);
export const readCatalog = (lang) => JSON.parse(fs.readFileSync(catalogPath(lang), 'utf8'));

function sourceFiles(dir, out = []) {
  for (const name of fs.readdirSync(dir)) {
    const p = path.join(dir, name);
    if (fs.statSync(p).isDirectory()) sourceFiles(p, out);
    else if (/\.(js|vue)$/.test(name)) out.push(p);
  }
  return out;
}

// From `i`, just after an opening bracket, to its closing one, past quotes and nested brackets.
function untilClosing(s, i) {
  let depth = 1;
  let quote = null;
  for (let j = i; j < s.length; j++) {
    const c = s[j];
    if (quote) {
      if (c === '\\') j++;
      else if (c === quote) quote = null;
    } else if (c === "'" || c === '"' || c === '`') quote = c;
    else if ('([{'.includes(c)) depth++;
    else if (')]}'.includes(c) && !--depth) return s.slice(i, j);
  }
  return s.slice(i);
}

// A call's first argument: up to its first comma outside quotes and brackets.
function firstArgument(args) {
  let depth = 0;
  let quote = null;
  for (let j = 0; j < args.length; j++) {
    const c = args[j];
    if (quote) {
      if (c === '\\') j++;
      else if (c === quote) quote = null;
    } else if (c === "'" || c === '"' || c === '`') quote = c;
    else if ('([{'.includes(c)) depth++;
    else if (')]}'.includes(c)) depth--;
    else if (c === ',' && !depth) return args.slice(0, j);
  }
  return args;
}

const unescape = (raw) => raw.replace(/\\(.)/g, '$1');
const ENTITIES = { amp: '&', lt: '<', gt: '>', quot: '"', apos: "'", nbsp: '\u00a0' };
const decodeEntities = (raw) => raw.replace(/&(\w+);/g, (m, name) => ENTITIES[name] ?? m);
const literalsIn = (code) => [...code.matchAll(/'((?:[^'\\\n]|\\.)*)'/g)].map((m) => unescape(m[1]));

/** Every message the code shows, each with the files it is in: Map(message -> Set(file)). */
export function messagesInCode() {
  const found = new Map();
  const add = (message, file) => {
    if (!found.has(message)) found.set(message, new Set());
    found.get(message).add(path.relative(ROOT, file));
  };
  for (const file of sourceFiles(SRC)) {
    if (file.includes(`${path.sep}locales${path.sep}`) || file.endsWith(`${path.sep}i18n.js`) || file.endsWith(`${path.sep}T.vue`)) continue;
    const s = fs.readFileSync(file, 'utf8');
    const vue = file.endsWith('.vue');
    for (const m of s.matchAll(/(?<![\w$.])t\(/g)) {
      // In a template's attribute, the browser's entities (&quot;, &gt;) are decoded before the code runs.
      for (const literal of literalsIn(firstArgument(untilClosing(s, m.index + 2)))) add(vue ? decodeEntities(literal) : literal, file);
    }
    // tn(n, one, many, vars): a count's two messages, its second and third arguments.
    for (const m of s.matchAll(/(?<![\w$.])tn\(/g)) {
      const args = untilClosing(s, m.index + 3);
      const first = firstArgument(args);
      const rest = args.slice(first.length + 1);
      const one = firstArgument(rest);
      const many = firstArgument(rest.slice(one.length + 1));
      for (const literal of [...literalsIn(one), ...literalsIn(many)]) add(literal, file);
    }
    for (const m of s.matchAll(/(?<![\w$.])msg\(\s*'((?:[^'\\\n]|\\.)*)'\s*\)/g)) add(unescape(m[1]), file);
    // A message with markup, in a template: <T k="…" /> (components/T.vue), an attribute's entities decoded.
    for (const m of s.matchAll(/<T\s+k="([^"]*)"/g)) add(decodeEntities(m[1]), file);
  }
  return found;
}

/** Every single-quoted string literal in the code: a message given to t() from a table is one of them. */
export function literalsInCode() {
  const all = new Set();
  for (const file of sourceFiles(SRC)) {
    if (file.includes(`${path.sep}locales${path.sep}`)) continue;
    for (const literal of literalsIn(fs.readFileSync(file, 'utf8'))) all.add(literal);
  }
  return all;
}

/**
 * The English catalog the code calls for: every message found in it, and every message a
 * translation has that is still a string in the code (given to t() from a table not yet marked
 * msg()), each its own English text, sorted.
 */
export function englishCatalog(translations = ['id']) {
  const messages = new Set(messagesInCode().keys());
  const literals = literalsInCode();
  for (const lang of translations) {
    for (const key of Object.keys(readCatalog(lang))) if (literals.has(key)) messages.add(key);
  }
  return Object.fromEntries([...messages].filter((m) => m.trim()).sort().map((m) => [m, m]));
}

if (process.argv[1] && path.resolve(process.argv[1]) === path.resolve(new URL(import.meta.url).pathname)) {
  const catalog = englishCatalog(['id', 'ja']);
  fs.writeFileSync(catalogPath('en'), `${JSON.stringify(catalog, null, 2)}\n`);
  console.log(`src/locales/en.json: ${Object.keys(catalog).length} messages`);
}
