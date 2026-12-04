// Word's keyboard shortcuts, for what Intact can do. Cmd works for Ctrl on a Mac. Keys are matched
// by their position where the layout matters (digits, Space), so other keyboard layouts work too.

import { msg } from '../i18n.js';

/** The command a key press asks for, or null. See SHORTCUTS for the list. */
export function shortcutFor(e) {
  if (!(e.ctrlKey || e.metaKey) || e.isComposing) return null;
  const key = e.key.toLowerCase();
  const space = e.code === 'Space' || key === ' ';
  const altGr = e.getModifierState?.('AltGraph');
  // Ctrl+= subscript, Ctrl+Shift+= (Ctrl++) superscript; Ctrl+Shift+8 (Ctrl+*, Cmd+8) formatting marks.
  if (!e.altKey && e.code === 'Equal') return e.shiftKey ? 'superscript' : 'subscript';
  if (!e.altKey && e.code === 'Digit8') return 'formattingMarks';
  // Ctrl+1, Ctrl+2, Ctrl+5: single, double and 1.5 line spacing; Ctrl+0: space before on or off.
  if (!e.altKey && !e.shiftKey) {
    const spacing = { Digit1: 'lineSingle', Digit2: 'lineDouble', Digit5: 'lineOneHalf', Digit0: 'spaceBefore' }[e.code];
    if (spacing) return spacing;
    // Ctrl+] and Ctrl+[: the font 1 pt bigger or smaller.
    if (e.code === 'BracketRight') return 'growFontPoint';
    if (e.code === 'BracketLeft') return 'shrinkFontPoint';
  }
  // Ctrl+Shift+> and Ctrl+Shift+<: Word's Grow Font and Shrink Font (the keys of > and <).
  if (e.shiftKey && !e.altKey) {
    if (e.code === 'Period') return 'growFont';
    if (e.code === 'Comma') return 'shrinkFont';
  }
  if (e.altKey && !e.shiftKey && !altGr && e.code === 'KeyH') return 'highlight';
  // Ctrl+Alt+Space: Read Aloud, as Word's.
  if (e.altKey && !e.shiftKey && !altGr && space) return 'readAloud';
  if (e.altKey && !e.shiftKey && !altGr && e.code === 'KeyM') return 'comment';
  if (e.altKey && !e.shiftKey && !altGr && e.code === 'KeyF') return 'footnote';
  if (e.altKey && !e.shiftKey && !altGr && e.code === 'KeyD') return 'endnote';
  if (!e.shiftKey && !e.altKey) {
    // Bold, italic and underline too: not every browser does them in editable text by itself.
    return {
      b: 'bold', i: 'italic', u: 'underline', e: 'center', l: 'left', r: 'right', j: 'justify', m: 'indent', enter: 'pageBreak', k: 'link',
    }[key] || (space ? 'clearFormatting' : null);
  }
  if (e.shiftKey && !e.altKey) {
    // Ctrl+Shift+C and Ctrl+Shift+V: copy formatting and paint it on, as Word's Format Painter.
    if (e.code === 'KeyC') return 'copyFormat';
    if (e.code === 'KeyV') return 'pasteFormat';
    // Ctrl+Shift+H: hidden text, as Word's (an answer key's answers).
    if (e.code === 'KeyH') return 'hidden';
    return { n: 'normal', l: 'bullets', m: 'outdent' }[key] || (space ? 'nonBreakingSpace' : null);
  }
  // Ctrl+Alt+digit; not AltGr (Ctrl+Alt on some layouts), which types characters.
  if (e.altKey && !e.shiftKey && /^Digit[123]$/.test(e.code) && !e.getModifierState?.('AltGraph')) return `heading${e.code.slice(-1)}`;
  return null;
}

/** The shortcuts, as shown on the About page. */
export const SHORTCUTS = [
  ['Ctrl+B, Ctrl+I, Ctrl+U', msg('Bold, italic, underline')],
  ['Ctrl+Space', msg('Clear character formatting (bold, italic, font, size, colour…); highlight stays')],
  ['Ctrl+Shift+=, Ctrl+=', msg('Superscript, subscript')],
  ['Ctrl+Shift+>, Ctrl+Shift+<', msg('Grow or shrink the font (Word\'s steps: 10, 11, 12, 14…)')],
  ['Ctrl+], Ctrl+[', msg('Font 1 pt bigger or smaller')],
  ['Ctrl+Alt+H', msg('Highlight (in the last colour chosen)')],
  ['Ctrl+Shift+H', msg('Hidden text, such as a test’s answers: shown here, printed only when asked')],
  ['Shift+F3', msg('Change case: UPPERCASE, lowercase, Capitalize Each Word in turn')],
  ['Shift+F7', msg('Thesaurus: other words for the word at the caret')],
  ['Ctrl+Shift+C, Ctrl+Shift+V', msg('Copy formatting, and paint it on the selected text (Format Painter)')],
  ['Ctrl+Shift+8', msg('Show or hide formatting marks (¶)')],
  ['Ctrl+Alt+M', msg('New comment')],
  ['Ctrl+Alt+Space', msg('Read aloud from the caret (or the selected text), with a voice on this device; again to stop')],
  ['Ctrl+K', msg('Insert a link, or change the one at the caret')],
  [msg('Tab in the last cell of a table'), msg('New row')],
  [msg('Tab, Shift+Tab in a form protected for filling in'), msg('Next or previous field')],
  [msg('Space or Alt+↓ on a check box or list'), msg('Tick it, or open the list')],
  ['Ctrl+L, Ctrl+E, Ctrl+R, Ctrl+J', msg('Align left, centre, right, justify')],
  ['Ctrl+Shift+N', msg('Normal style')],
  ['Ctrl+Alt+1, 2, 3', msg('Heading 1, 2, 3')],
  ['Ctrl+Shift+L', msg('Bulleted list')],
  [msg('1. or * then a space, at the start of a paragraph'), msg('Numbered or bulleted list (Ctrl+Z types it as it is)')],
  ['Tab, Shift+Tab', msg('List level down or up')],
  ['Ctrl+M, Ctrl+Shift+M', msg('Indent or outdent (in a list: list level down or up)')],
  ['Ctrl+1, Ctrl+5, Ctrl+2', msg('Single, 1.5 and double line spacing (where the browser leaves these keys to the page)')],
  ['Ctrl+0', msg('Space before the paragraph on or off')],
  ['Ctrl+Enter', msg('Page break')],
  ['Ctrl+Alt+F, Ctrl+Alt+D', msg('Insert a footnote, an endnote')],
  ['F9', msg('Update fields: the table of contents, the index, cross-references, caption and note numbers, document properties')],
  ['Alt+Shift+X', msg('Mark an index entry (the selected text, for the index)')],
  ['Shift+Enter', msg('Line break')],
  ['Ctrl+Shift+Space', msg('Non-breaking space')],
  ['Ctrl+Shift+E', msg('Track Changes on or off')],
  ['Ctrl+F, Ctrl+H', msg('Find, replace')],
  ['Ctrl+Z, Ctrl+Y', msg('Undo, redo')],
  [msg('Ctrl+mouse wheel (or pinch) on the page'), msg('Zoom in or out (the buttons at the right of the status bar too)')],
  ['Ctrl+S', msg('Review changes and download')],
  ['Ctrl+O', msg('Open another document, in a new tab (this one stays open)')],
  ['Ctrl+P', msg('Print, or save as PDF (the header, footer and page numbers on every page)')],
  [msg('Alt+F10, then Esc'), msg('Go to the toolbar (arrow keys move along it), and back to the text')],
  ['Ctrl+/', msg('Help: these shortcuts, and checks before you send the file')],
];
