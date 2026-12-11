// The interface's language, by the family's rules (docs/i18n-family.md), shared with Plumb, Unsaid
// and Unsent: the page's address (?lang=, else its language folder: /intact/ja/, see
// pageLanguages.js), else the language chosen in any of the four apps (on the start page's Language
// menu here), else the browser's, else English. Only the interface is translated: a
// document's own text, styles and fields are never changed by it.
//
//   t('Page setup')                  -> "Pengaturan halaman" in Indonesian
//   t('Section {{n}}', { n: 2 })     -> "Section 2" (numbers formatted for the locale)
//
// Messages are in the i18next JSON v4 format (src/locales/<language>.json) that translation tools
// read and write, with {{name}} placeholders. Intact's key is the English text itself (natural
// keys, a flat file): a string not (yet) translated shows in English. src/locales/en.json, the
// source file translators start from, is generated from the code: `npm run i18n:extract`.
// A message given to t() from a table, not as a literal, is marked msg('…') where it is written,
// so the extraction finds it.
//
// In a template's {{ }}, write a placeholder's braces escaped, {{ t('Restore {\{name}\}', { name }) }}:
// Vue ends {{ }} at the first }} even inside a string, and '{\{name}\}' is '{{name}}' to JavaScript.
// (In a bound attribute, :title="t('Restore {{name}}', …)", and in scripts, write them as they are.)
//
// Plural forms are two messages chosen in code (n === 1 ? '1 page' : '{{n}} pages'): enough for
// English, Indonesian and Japanese (which have one form each); see docs/i18n-family.md.
//
// A language's strings are loaded when it is chosen (a file of the app's own, kept for offline use
// like the rest), so English costs nothing. "en-XA" is a pseudo-language for testing: each message
// accented, a third longer and in ⟦brackets⟧, so text that wasn't made translatable stands out.
import { ref, shallowRef, watch } from 'vue';
import {
  LANGUAGE_NAMES, PSEUDO, SOURCE, adoptLanguage, onLanguageChanged, resolveLanguage, saveLanguage, savedLanguage,
} from './familyLanguage.js';
import { formatNumber, setLocale } from './locale.js';
import { languageCopyPath, pageLanguage } from './pageLanguages.js';

export { PSEUDO, SOURCE };

const LOADERS = { id: () => import('./locales/id.json'), ja: () => import('./locales/ja.json') };

/** The languages Intact has, English first. */
export const LANGUAGES = [SOURCE, ...Object.keys(LOADERS)];

/** The languages offered in the Language menu: the pseudo-language too in development, or once chosen. */
export const languageChoices = () => (import.meta.env?.DEV || choice.value === PSEUDO ? [...LANGUAGES, PSEUDO] : LANGUAGES);

/** A language's name in that language, as the family's menus name it. */
export const languageName = (code) => LANGUAGE_NAMES[code] || code;

// Intact's own setting, from before the family shared one, becomes the family's choice once.
try { adoptLanguage(localStorage.getItem('intact.lang')); } catch { /* storage blocked */ }

/** The family's choice: a language, or '' for the browser's (reactive). */
export const choice = ref(savedLanguage() ?? '');

/**
 * The page's language folder ('ja' for /intact/ja/, '' for English), reactive. It comes after
 * ?lang= and before the family's choice (docs/i18n-family.md §2.1, §7.5).
 */
export const folder = ref(typeof location === 'undefined' ? '' : pageLanguage(location.pathname));

/** The interface's language now ('en', 'id', 'ja', or 'en-XA'), reactive. */
export const lang = ref(resolveLanguage(folder.value || choice.value, LANGUAGES));

/** The language the browser asks for, of those Intact has (for "Same as the browser"). */
export const browserLanguage = () => resolveLanguage('', LANGUAGES, { search: '' });

/** Chooses the interface's language for the family ('' for the browser's), remembered in this browser. */
export function setLanguage(code) {
  if (code && code !== PSEUDO && !LANGUAGES.includes(code)) return;
  saveLanguage(code);
  // The page moves to its copy in that language (§7.5): its folder, or the app's own for English and
  // the pseudo-language. Only the address changes, not the page, so an open document stays.
  const path = languageCopyPath(location.pathname, resolveLanguage(code, LANGUAGES, { search: '' }));
  if (path !== location.pathname) history.replaceState(history.state, '', path + location.search + location.hash);
  folder.value = pageLanguage(location.pathname);
  choice.value = code;
}

// A choice made in another tab, of any of the family's apps, applies here at once (unless the page's
// folder decides).
onLanguageChanged((code) => { choice.value = code; });
watch([choice, folder], ([code, page]) => { lang.value = resolveLanguage(page || code, LANGUAGES); });

const dictionaries = shallowRef({}); // language -> its strings, once loaded

const base = (tag) => tag.split('-')[0].toLowerCase();

// The page's language follows the interface's, for screen readers and the browser's own tools (the
// document's page says its own language: see EditorView); so do numbers and dates: the browser's
// own locale when it is the same language (British English keeps British dates), else the
// language's.
let loaded = Promise.resolve();
/** Resolves once the interface's language has loaded (or failed to: English it is). */
export const languageLoaded = () => loaded;

watch(lang, (code) => { loaded = load(code); }, { immediate: true });

async function load(code) {
  if (typeof document !== 'undefined') document.documentElement.lang = code;
  const runtime = new Intl.DateTimeFormat().resolvedOptions().locale;
  const formatLang = code === PSEUDO ? SOURCE : code;
  setLocale(base(runtime) === base(formatLang) ? runtime : formatLang);
  if (!LOADERS[code] || dictionaries.value[code]) return;
  try {
    const strings = (await LOADERS[code]()).default;
    dictionaries.value = { ...dictionaries.value, [code]: strings };
  } catch (e) {
    console.error(`Couldn't load the ${code} translation`, e); // English it is
  }
}

/** Marks `english` as a message, shown later with t(): for tables of messages. It returns it as it is. */
export const msg = (english) => english;

/** `english` in the interface's language, with {{name}} placeholders filled in from `vars`. */
export function t(english, vars) {
  const text = lang.value === PSEUDO ? pseudo(english) : (dictionaries.value[lang.value]?.[english] || english);
  return vars ? interpolate(text, vars) : text;
}

/**
 * ["a", "b", "c"] as "a, b and c" in the interface's language. English (and the pseudo-language)
 * keep Intact's wording, without a serial comma; a translation uses its own (Intl.ListFormat).
 */
export function formatList(items) {
  if (items.length < 2) return items.join('');
  if (dictionaries.value[lang.value]) return new Intl.ListFormat(lang.value, { type: 'conjunction' }).format(items);
  return t('{{list}} and {{last}}', { list: items.slice(0, -1).join(', '), last: items[items.length - 1] });
}

/** What separates the items of a list that has no "and": ", ", or "、" in Japanese. */
export const listSeparator = () => (lang.value === 'ja' ? '、' : ', ');

/** Text quoted in the interface's language: “text” in English, 「text」 in Japanese. */
export const quoted = (text) => t('“{{text}}”', { text });

/**
 * A count in a whole message: `one` for 1, `many` (with {{n}}) for any other number, as in
 * tn(pages, '1 page', '{{n}} pages'). Both are messages (`npm run i18n:extract` finds them).
 */
export const tn = (n, one, many, vars) => t(n === 1 ? one : many, { ...vars, n });

function interpolate(text, vars) {
  return text.replace(/\{\{\s*(\w+)\s*\}\}/g, (m, k) => {
    if (!(k in vars) || vars[k] == null) return m;
    return typeof vars[k] === 'number' ? formatNumber(vars[k]) : String(vars[k]);
  });
}

// Pseudo-translation: accented look-alikes, a third longer, in brackets, with {{placeholders}}
// and the markup a message may have (<strong>, <em>, <kbd>, <code>: see components/T.vue) left as
// they are.
const ACCENTED = Object.fromEntries(
  [...'abcdefghijklmnopqrstuvwxyzABCDEFGHIJKLMNOPQRSTUVWXYZ'].map((c, i) => [c, [...'àƀçđéƒĝĥíĵķĺɱñóþǫŕšţúṽŵẋýžÀƁÇĐÉƑĜĤÍĴĶĹḾÑÓÞǪŔŠŢÚṼŴẊÝŽ'][i]]),
);
export function pseudo(english) {
  const parts = english.split(/(\{\{[^}]*\}\}|<\/?(?:strong|em|kbd|code)>)/);
  const body = parts.map((p, i) => (i % 2 ? p : [...p].map((c) => ACCENTED[c] ?? c).join(''))).join('');
  const letters = english.replace(/\{\{[^}]*\}\}|<\/?(?:strong|em|kbd|code)>/g, '').length;
  return `⟦${body}${'·'.repeat(Math.ceil(letters / 3))}⟧`;
}
