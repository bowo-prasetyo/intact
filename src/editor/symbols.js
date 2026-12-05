// Insert Symbol, as Word's Ω Symbol: the characters people look for in letters, minutes, invoices and
// forms, by group, with their names to search by, and the ones used last (remembered in this
// browser, as Word's "recently used symbols"). Any character can also be inserted by its Unicode
// code (Word's "Character code", or Alt+X).

import { msg, t } from '../i18n.js';

const group = (label, list) => ({ label, symbols: list.map(([char, name]) => ({ char, name })) });

export const SYMBOL_GROUPS = [
  group(msg('Common'), [
    ['©', msg('Copyright')], ['®', msg('Registered')], ['™', msg('Trade mark')], ['°', msg('Degree')], ['±', msg('Plus-minus')],
    ['×', msg('Multiplication')], ['÷', msg('Division')], ['€', msg('Euro')], ['£', msg('Pound')], ['¥', msg('Yen')],
    ['§', msg('Section')], ['¶', msg('Pilcrow (paragraph)')], ['–', msg('En dash')], ['—', msg('Em dash')], ['…', msg('Ellipsis')],
    ['•', msg('Bullet')], ['✓', msg('Check mark')], ['✗', msg('Ballot X')], ['☐', msg('Ballot box')], ['☒', msg('Ballot box with X')],
    ['→', msg('Right arrow')], ['½', msg('One half')], ['¼', msg('One quarter')], ['¾', msg('Three quarters')],
  ]),
  group(msg('Punctuation'), [
    ['–', msg('En dash')], ['—', msg('Em dash')], ['‑', msg('Non-breaking hyphen')], ['…', msg('Ellipsis')], ['·', msg('Middle dot')],
    ['“', msg('Left double quotation mark')], ['”', msg('Right double quotation mark')], ['‘', msg('Left single quotation mark')], ['’', msg('Right single quotation mark (apostrophe)')],
    ['„', msg('Double low quotation mark')], ['«', msg('Left guillemet')], ['»', msg('Right guillemet')], ['‹', msg('Single left guillemet')], ['›', msg('Single right guillemet')],
    ['§', msg('Section')], ['¶', msg('Pilcrow (paragraph)')], ['†', msg('Dagger')], ['‡', msg('Double dagger')], ['※', msg('Reference mark')],
    ['¡', msg('Inverted exclamation mark')], ['¿', msg('Inverted question mark')], ['′', msg('Prime (feet, minutes)')], ['″', msg('Double prime (inches, seconds)')], ['№', msg('Numero sign')],
  ]),
  group(msg('Currency'), [
    ['€', msg('Euro')], ['£', msg('Pound')], ['¥', msg('Yen, yuan')], ['¢', msg('Cent')], ['$', msg('Dollar')],
    ['₹', msg('Indian rupee')], ['₩', msg('Won')], ['₽', msg('Rouble')], ['₺', msg('Turkish lira')], ['₫', msg('Dong')],
    ['₱', msg('Peso')], ['₦', msg('Naira')], ['฿', msg('Baht')], ['₪', msg('Shekel')], ['₴', msg('Hryvnia')],
    ['₿', msg('Bitcoin')], ['¤', msg('Currency sign')], ['₣', msg('Franc')], ['₲', msg('Guarani')], ['₸', msg('Tenge')],
  ]),
  group(msg('Arrows'), [
    ['→', msg('Right arrow')], ['←', msg('Left arrow')], ['↑', msg('Up arrow')], ['↓', msg('Down arrow')], ['↔', msg('Left right arrow')],
    ['↕', msg('Up down arrow')], ['⇒', msg('Rightwards double arrow')], ['⇐', msg('Leftwards double arrow')], ['⇔', msg('Left right double arrow')], ['↗', msg('North east arrow')],
    ['↘', msg('South east arrow')], ['↩', msg('Return arrow')], ['➔', msg('Heavy right arrow')], ['►', msg('Right pointer')], ['◄', msg('Left pointer')],
    ['▲', msg('Up triangle')], ['▼', msg('Down triangle')], ['▶', msg('Right triangle')], ['◀', msg('Left triangle')], ['⟶', msg('Long right arrow')],
  ]),
  group(msg('Maths'), [
    ['±', msg('Plus-minus')], ['×', msg('Multiplication')], ['÷', msg('Division')], ['−', msg('Minus')], ['≈', msg('Almost equal')],
    ['≠', msg('Not equal')], ['≤', msg('Less than or equal')], ['≥', msg('Greater than or equal')], ['∞', msg('Infinity')], ['√', msg('Square root')],
    ['∑', msg('Sum')], ['∏', msg('Product')], ['∫', msg('Integral')], ['∆', msg('Increment (delta)')], ['∂', msg('Partial differential')],
    ['‰', msg('Per mille')], ['°', msg('Degree')], ['µ', msg('Micro')], ['²', msg('Superscript two (squared)')], ['³', msg('Superscript three (cubed)')],
    ['¹', msg('Superscript one')], ['½', msg('One half')], ['⅓', msg('One third')], ['¼', msg('One quarter')], ['¾', msg('Three quarters')],
    ['∈', msg('Element of')], ['∩', msg('Intersection')], ['∪', msg('Union')], ['∴', msg('Therefore')], ['∠', msg('Angle')],
  ]),
  group(msg('Ticks and bullets'), [
    ['✓', msg('Check mark')], ['✔', msg('Heavy check mark')], ['✗', msg('Ballot X')], ['✘', msg('Heavy ballot X')], ['☐', msg('Ballot box')],
    ['☑', msg('Ballot box with check')], ['☒', msg('Ballot box with X')], ['•', msg('Bullet')], ['◦', msg('White bullet')], ['▪', msg('Small black square')],
    ['▫', msg('Small white square')], ['■', msg('Black square')], ['□', msg('White square')], ['●', msg('Black circle')], ['○', msg('White circle')],
    ['◆', msg('Black diamond')], ['◇', msg('White diamond')], ['★', msg('Black star')], ['☆', msg('White star')], ['❖', msg('Diamond minus white X')],
    ['☎', msg('Telephone')], ['✉', msg('Envelope')], ['✎', msg('Pencil')], ['⚠', msg('Warning')], ['☺', msg('Smiling face')],
  ]),
  group(msg('Letters'), [
    ['À', msg('A grave')], ['Á', msg('A acute')], ['Â', msg('A circumflex')], ['Ä', msg('A diaeresis')], ['Å', msg('A ring')],
    ['Æ', msg('AE')], ['Ç', msg('C cedilla')], ['É', msg('E acute')], ['È', msg('E grave')], ['Ë', msg('E diaeresis')],
    ['Ñ', msg('N tilde')], ['Ö', msg('O diaeresis')], ['Ø', msg('O stroke')], ['Ü', msg('U diaeresis')], ['ß', msg('Sharp s')],
    ['à', msg('a grave')], ['á', msg('a acute')], ['â', msg('a circumflex')], ['ä', msg('a diaeresis')], ['å', msg('a ring')],
    ['æ', msg('ae')], ['ç', msg('c cedilla')], ['é', msg('e acute')], ['è', msg('e grave')], ['ê', msg('e circumflex')],
    ['ë', msg('e diaeresis')], ['í', msg('i acute')], ['ï', msg('i diaeresis')], ['ñ', msg('n tilde')], ['ó', msg('o acute')],
    ['ö', msg('o diaeresis')], ['ø', msg('o stroke')], ['œ', msg('oe')], ['ú', msg('u acute')], ['ü', msg('u diaeresis')],
  ]),
  group(msg('Greek'), [
    ['α', msg('Alpha')], ['β', msg('Beta')], ['γ', msg('Gamma')], ['δ', msg('Delta')], ['ε', msg('Epsilon')],
    ['θ', msg('Theta')], ['λ', msg('Lambda')], ['μ', msg('Mu')], ['π', msg('Pi')], ['ρ', msg('Rho')],
    ['σ', msg('Sigma')], ['τ', msg('Tau')], ['φ', msg('Phi')], ['χ', msg('Chi')], ['ψ', msg('Psi')],
    ['ω', msg('Omega')], ['Γ', msg('Capital gamma')], ['Δ', msg('Capital delta')], ['Σ', msg('Capital sigma')], ['Ω', msg('Capital omega (ohm)')],
  ]),
  group(msg('Spaces'), [
    [' ', msg('Non-breaking space')], [' ', msg('Thin space')], [' ', msg('Narrow non-breaking space')], [' ', msg('En space')], [' ', msg('Em space')],
    ['­', msg('Optional hyphen')], ['​', msg('Zero-width space (optional break)')],
  ]),
];

/** Every symbol once, with the names it is known by, for searching. */
const ALL = (() => {
  const by = new Map();
  for (const g of SYMBOL_GROUPS) for (const s of g.symbols) if (!by.has(s.char)) by.set(s.char, s);
  return [...by.values()];
})();

/** U+00A9 for "©": a character's code, as Word's Symbol dialog shows it. */
export const codeOf = (char) => `U+${char.codePointAt(0).toString(16).toUpperCase().padStart(4, '0')}`;

/** A symbol's name for a character (from the list, else its code). */
export const nameOf = (char) => {
  const name = ALL.find((s) => s.char === char)?.name;
  return name ? t(name) : codeOf(char);
};

/** Symbols whose name, in English or the interface's language (or code, or the character itself), matches `query`. */
export function searchSymbols(query) {
  const q = query.trim().toLowerCase();
  if (!q) return [];
  const code = /^(?:u\+)?([0-9a-f]{2,6})$/i.exec(q);
  return ALL.filter((s) => s.char === query.trim() || s.name.toLowerCase().includes(q) || t(s.name).toLowerCase().includes(q) || (code && codeOf(s.char).slice(2) === code[1].toUpperCase().padStart(4, '0')));
}

/**
 * The character a Unicode code stands for, as typed in Word's "Character code" box ("00A9", "U+20AC",
 * "2713"), or null. Control characters and unassigned surrogates aren't characters to insert.
 */
export function charFromCode(text) {
  const m = /^\s*(?:u\+|0x)?([0-9a-f]{1,6})\s*$/i.exec(text || '');
  if (!m) return null;
  const cp = parseInt(m[1], 16);
  if (cp < 0x20 || (cp >= 0x7f && cp < 0xa0) || (cp >= 0xd800 && cp <= 0xdfff) || cp > 0x10ffff) return null;
  return String.fromCodePoint(cp);
}

// The symbols used last, remembered in this browser (as Word remembers its recently used symbols).
const RECENT_KEY = 'intact.recentSymbols';
const RECENT_MAX = 20;

export function recentSymbols() {
  try {
    const list = JSON.parse(localStorage.getItem(RECENT_KEY) || '[]');
    return Array.isArray(list) ? list.filter((c) => typeof c === 'string' && c.length && c.length <= 2).slice(0, RECENT_MAX) : [];
  } catch {
    return [];
  }
}

export function rememberSymbol(char) {
  const list = [char, ...recentSymbols().filter((c) => c !== char)].slice(0, RECENT_MAX);
  try { localStorage.setItem(RECENT_KEY, JSON.stringify(list)); } catch { /* this session only */ }
  return list;
}
