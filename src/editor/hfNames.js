// The names of header and footer variants, as Word's tabs give them ("First page", "Section 2: even
// pages", see docx/annotations.js labelVariants) and of the header or footer itself ("First page
// header", see hostLabel in docx/DocxDocument.js), in the interface's language. The docx code
// keeps them in English; they are looked up here when they are shown.
import { msg, t } from '../i18n.js';

const VARIANTS = {
  'first page': msg('first page'), 'other pages': msg('other pages'), 'all pages': msg('all pages'),
  'odd pages': msg('odd pages'), 'even pages': msg('even pages'),
};
msg('First page'); msg('Other pages'); msg('All pages'); msg('Odd pages'); msg('Even pages');

const capital = (s) => (s ? s[0].toUpperCase() + s.slice(1) : s);
const sectioned = (n, name) => (n ? t('Section {{n}}: {{name}}', { n, name }) : capital(name));

/** A variant's tab label ("First page", "Section 2: first page"), translated. */
export function variantName(label) {
  const m = /^Section (\d+): (.*)$/.exec(label || '');
  if (m) return sectioned(m[1], VARIANTS[m[2]] ? t(VARIANTS[m[2]]) : m[2]);
  return label ? t(label) : label;
}

/** A header or footer's name ("Header", "First page header", "Section 2: even pages footer"), translated. */
export function hostName(where) {
  const m = /^(?:Section (\d+): )?(.*?)\s*\b(header|footer)$/i.exec(where || '');
  if (!m) return where;
  const footer = m[3].toLowerCase() === 'footer';
  const part = m[2].toLowerCase();
  if (!part || part === 'all pages') return sectioned(m[1], footer ? t('footer') : t('header'));
  const variant = VARIANTS[part] ? t(VARIANTS[part]) : part;
  return sectioned(m[1], footer ? t('{{variant}} footer', { variant }) : t('{{variant}} header', { variant }));
}
