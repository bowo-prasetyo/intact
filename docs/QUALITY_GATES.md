# P0 quality gates: document integrity, accessibility and performance

This document describes what CI can prove and what still requires human or external-application testing.
A passing browser suite is not a claim of full Microsoft Word compatibility or assistive-technology certification.

## Document integrity

- `tests/roundtrip.spec.js` checks semantic preservation, untouched parts, edits and second-save stability.
- `tests/fixtures.spec.js` exercises anonymized files authored by Word, LibreOffice, Pandoc and python-docx.
- `tests/ooxml-integrity.spec.js` independently parses every saved XML/relationship part in the browser, checks content-type declarations, relationship targets and IDs, the WordprocessingML root/body and section properties.
- `tests/damaged-files.spec.js` verifies refusal of incomplete, corrupt and malformed packages without partially opening them.
- Repeated edit/save tests guard against cumulative serialization drift.

For external interoperability, use the generated PR artifacts or download the fixture output and open it in Microsoft Word (Windows/Mac), LibreOffice Writer and, where available, Word for the web. Save a copy in each application, reopen it in Intact, then compare visible content, tables, headers/footers, notes, tracked changes, fields, images and package relationships. Record application name/version and attach anonymized fixtures. Google Docs and Word for the web remain explicit fixture gaps until representative, anonymized samples are added (SmartArt now has one, `word-smartart.docx`).

## Accessibility: automated and manual

The automated axe checks cover WCAG 2.1 A/AA interface rules. Keyboard workflow tests cover editing, undo/redo, toolbar entry and heading navigation. They do not emulate a screen reader.

Run this manual matrix against a production build. Record browser, OS, assistive technology version, outcome and any reproduction steps:

| Platform | Assistive technology | Required workflow |
|---|---|---|
| Windows + Chrome | NVDA (current stable) | Open document, announce toolbar and ribbon, move by headings, edit text, use undo/redo, open navigation pane, save and confirm status announcement |
| Windows + Firefox | NVDA (current stable) | Repeat heading navigation, dialog focus/escape, status and save announcements |
| Windows + Edge | Narrator | Open/edit/save; verify landmark, button names, focus order and save feedback |
| macOS + Safari | VoiceOver | Navigate toolbar, document and headings; edit; use dialogs; save |
| iOS + Safari | VoiceOver | Open a document, navigate controls and content, edit if supported by the OS keyboard/input method, save |
| Android + Chrome | TalkBack | Open a document, navigate controls and content, edit and save |

For keyboard-only runs, unplug/avoid the pointer: use Tab/Shift+Tab, arrow keys, Enter/Space, Escape, document shortcuts, Alt+F10 to enter the toolbar, and heading-navigation controls. Verify visible focus, no keyboard traps, logical order, focus restoration after dialogs, and announced save/error state.

Do not mark screen-reader testing complete based on axe or Playwright. Attach dated manual results before claiming assistive-technology certification.

## Performance, memory and mobile

- `tests/performance-gates.spec.js` enforces broad 45-second open/save ceilings for a 400-paragraph document and repeated editing lifecycle checks.
- Chromium's CDP heap test collects garbage between document lifecycles and caps retained JS heap growth at 48 MiB. This is a regression signal, not a measurement of total device memory.
- `tests/mobile-compat.spec.js` runs on a 390×844 mobile viewport with touch input. It is a mobile browser smoke test, not a substitute for physical iOS/Android devices.
- CI's shared runners are not representative of low-memory phones. Before tightening budgets, collect repeated baselines on a low-memory Android device and a supported iPhone, including load, edit, save, scroll responsiveness, process reload and memory pressure behavior.

## Cross-application acceptance record

For every external application round-trip, retain:
1. Application and exact version/build.
2. Operating system and locale.
3. Source fixture checksum and saved output checksum.
4. Screenshots or a concise list of visible differences.
5. Whether content, formatting, section breaks, references, comments, revisions and embedded objects survived.
6. Any warning or repair prompt shown by the application.

Never use documents containing real personal or confidential data as public regression fixtures.
