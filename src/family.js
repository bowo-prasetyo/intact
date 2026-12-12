// Intact's family: Plumb, its sibling, the editor for text files; Unsent, for files (PDFs, images,
// archives, data files); and Unsaid, for what you type. All four are free, run on the device and live on one origin, https://bowo-prasetyo.github.io,
// so a file can go from one to another over a BroadcastChannel without being uploaded or stored:
//  1. the sending app keeps the file in memory and opens the receiving app in a new tab, with a
//     one-time token in its address (`#receive=<token>`; Intact's own: `#/?receive=<token>`);
//  2. the new tab asks for that token on the receiving app's channel, `<app>-tabs`;
//  3. the sender answers with the file and forgets it, or after a minute if nobody asks.
// This is the protocol Intact's tabs already use between themselves (tabs.js), which is how Intact
// receives a .docx from Unsent unchanged. This file is the sending side, for "Open it in Unsent".
// Unsent and Unsaid keep the same protocol in src/family/handoff.ts: change all three together.

// Handoffs work only on this origin (a BroadcastChannel is per origin); a copy hosted elsewhere
// offers none. Builds for the tests set VITE_FAMILY_ORIGIN to their local server.
export const FAMILY_ORIGIN = import.meta.env.VITE_FAMILY_ORIGIN || 'https://bowo-prasetyo.github.io';

// Instruments, the page that lists all of Bowo Prasetyo's apps, this family and the others. The About
// page links to it below the family. Always the real address, wherever Intact is hosted; plain, with
// no tracking or query parameters. It has a copy in Indonesian and in Japanese, in a folder of its
// own: the link opens the one in the interface's language, and the English page for any other.
export const INSTRUMENTS_URL = 'https://bowo-prasetyo.github.io/projects/';
const INSTRUMENTS_FOLDER = { id: 'id/', ja: 'ja/' };

/** Instruments' page in a language ('en', 'id', 'ja', 'en-XA'): its own copy, else the English one. */
export const instrumentsUrl = (lang) => INSTRUMENTS_URL + (Object.hasOwn(INSTRUMENTS_FOLDER, lang) ? INSTRUMENTS_FOLDER[lang] : '');

const APPS = {
  unsent: { path: '/unsent/', receive: (t) => `#receive=${t}` },
  unsaid: { path: '/unsaid/', receive: (t) => `#receive=${t}` },
  plumb: { path: '/plumb/', receive: (t) => `#/?receive=${t}` },
};

/** A page of a family app, by its path under the app ('' for its home). */
export const familyUrl = (app, page = '') => `${FAMILY_ORIGIN}${APPS[app].path}${page}`;

/** Whether files can be handed to the other apps from here: on the family's origin, with BroadcastChannel. */
export function canHandOff() {
  return typeof BroadcastChannel !== 'undefined' && location.origin === FAMILY_ORIGIN;
}

/** Files Unsent works on, by name: what "Open it in Unsent" is offered for. */
export const UNSENT_FILE = /\.(pdf|png|jpe?g|webp|gif|bmp|heic|heif|avif|zip|xlsx|xlsm|csv|tsv|json|xml|ya?ml)$/i;

/** Text files Plumb, the family's text editor, opens: what "Open it in Plumb" is offered for. */
export const PLUMB_FILE = /\.(txt|md|markdown|text|log|rtf|html?|tex|rst|org|adoc)$/i;

const HANDOFF_WAIT = 60_000;
const pending = new Map();
const channels = new Map();

function answerOn(app) {
  if (channels.has(app)) return;
  const ch = new BroadcastChannel(`${app}-tabs`);
  ch.onmessage = ({ data }) => {
    const file = typeof data?.want === 'string' && pending.get(data.want);
    if (!file) return;
    pending.delete(data.want);
    // The name goes with it: a File reaches some receivers as a plain Blob, without one.
    ch.postMessage({ token: data.want, file, name: file.name });
  };
  channels.set(app, ch);
}

const newToken = () => globalThis.crypto?.randomUUID?.() || `${Date.now()}-${Math.random().toString(36).slice(2)}`;

/**
 * Opens `page` of `app` in a new tab and hands it `file`; call it from a click. Returns 'opened',
 * 'blocked' (the browser didn't open the tab) or 'unsupported' (not on the family's origin).
 */
export function handOff(app, file, page = '') {
  if (!canHandOff()) return 'unsupported';
  answerOn(app);
  const token = newToken();
  pending.set(token, file);
  setTimeout(() => pending.delete(token), HANDOFF_WAIT);
  const tab = window.open(familyUrl(app, page) + APPS[app].receive(token), '_blank');
  if (!tab) {
    pending.delete(token);
    return 'blocked';
  }
  try { tab.opener = null; } catch { /* the tab is of the same family: nothing is lost */ }
  return 'opened';
}
