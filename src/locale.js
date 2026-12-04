// The one locale Intact's interface formats numbers and dates in and sorts its lists by, following
// the interface's language (see i18n.js, and docs/i18n-family.md §3). Every Intl formatter the
// interface uses comes from here, so the locale is decided in one place.
//
// Not for a document's own content: its fields, dates and sorting follow the document's language
// (w:lang), not the interface's, so code formatting them passes the document's language itself.
import { ref } from 'vue';

const runtimeDefault = () => new Intl.DateTimeFormat().resolvedOptions().locale;

const current = ref(runtimeDefault());

/** The locale in use, e.g. "en-GB" (reactive). */
export const locale = () => current.value;

/** Uses `tag` (a BCP 47 language tag), or the browser's default when empty; returns the locale now in use. */
export function setLocale(tag) {
  try {
    current.value = tag ? Intl.getCanonicalLocales(tag)[0] : runtimeDefault();
  } catch {
    current.value = runtimeDefault();
  }
  return current.value;
}

// Building an Intl object is slow next to using one, so they're kept per locale and options.
const cache = new Map();
function cached(Ctor, options) {
  const key = `${Ctor.name}|${current.value}|${JSON.stringify(options)}`;
  let made = cache.get(key);
  if (!made) cache.set(key, (made = new Ctor(current.value, options)));
  return made;
}

/** 1234 -> "1,234" (in English), "1.234" (in Indonesian). */
export const formatNumber = (n, options = {}) => cached(Intl.NumberFormat, options).format(n);

/** A date (a Date or a time) with Intl.DateTimeFormat's options, e.g. { dateStyle: 'medium' }. */
export const formatDate = (date, options = {}) => cached(Intl.DateTimeFormat, options).format(date);

/** How long ago a time was: "now", "5 minutes ago", "yesterday". */
export function formatRelative(time, now = Date.now()) {
  const rtf = cached(Intl.RelativeTimeFormat, { numeric: 'auto' });
  const s = Math.round((time - now) / 1000);
  for (const [unit, n] of [['day', 86400], ['hour', 3600], ['minute', 60]]) {
    if (Math.abs(s) >= n) return rtf.format(Math.round(s / n), unit);
  }
  return rtf.format(0, 'second');
}

/** A language's name ("Indonesian") in the interface's language. */
export function languageDisplayName(tag) {
  try {
    return cached(Intl.DisplayNames, { type: 'language' }).of(tag) || tag;
  } catch {
    return tag;
  }
}

/** A collator for the interface's locale, e.g. collator({ numeric: true }). */
export const collator = (options = {}) => cached(Intl.Collator, options);
