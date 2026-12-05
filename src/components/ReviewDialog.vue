<template>
  <div class="review-backdrop" @mousedown.self="$emit('close')">
    <section ref="dialog" class="review" role="dialog" aria-modal="true" aria-labelledby="review-title" @keydown.esc.stop="$emit('close')">
      <header>
        <h2 id="review-title">{{ t('Review your changes') }}</h2>
        <p class="summary">{{ summary }}</p>
        <p class="overview" :class="{ warn: toCheck }">{{ overview }}</p>
      </header>

      <div class="body">
      <!-- What needs a look stays open: warnings, and notes with a choice to make. The rest folds
           into sections with a count, opened when there is something to check in them. -->
      <div v-if="notes.length" class="notes">
        <ul v-if="attention.length" class="note-list">
          <li v-for="(n, i) in attention" :key="i" :class="n.kind">
            {{ n.text }}
            <label v-if="n.properties" class="update-fields">
              <input type="checkbox" :checked="review.properties.on" @change="$emit('update-properties', $event.target.checked)" />
              {{ t('Record this edit in the document’s properties') }}
            </label>
            <label v-if="n.fields" class="update-fields">
              <input type="checkbox" :checked="updateOnOpen" @change="setUpdateOnOpen($event.target.checked)" />
              {{ t('Ask Word to update them when the file is opened') }}
            </label>
          </li>
        </ul>
        <details v-if="details.length" class="section">
          <summary><span class="section-title">{{ t('More about this download') }}</span> <span class="count">{{ details.length }}</span></summary>
          <ul class="note-list">
            <li v-for="(n, i) in details" :key="i" :class="n.kind">{{ n.text }}</li>
          </ul>
        </details>
      </div>

      <section v-if="review.inspection" class="release" aria-labelledby="release-title">
        <details ref="releaseEl" class="section" :open="releaseOpen">
          <summary><h3 id="release-title" class="section-title">{{ t('Before you release') }}</h3> <span class="count" :class="{ warn: releaseWarnings }">{{ releaseCount }}</span></summary>
          <p v-if="!release.length" class="clean">{{ t('Nothing hidden: no comments, tracked changes, hidden text, redactions or personal information.') }}</p>
          <ul v-else>
            <li v-for="item in release" :key="item.id" :class="item.kind">
              <span>{{ item.text }}</span>
              <button v-if="item.action" type="button" :disabled="!review.inspection.canChange" @click="$emit('release', item.action)">{{ item.button }}</button>
              <label v-if="item.personal" class="personal">
                <input type="checkbox" :checked="review.inspection.removePersonal" :disabled="!review.inspection.canChange" @change="$emit('personal', $event.target.checked)" />
                {{ t('Remove it from the downloaded file: names on comments and tracked changes become “Author”, and the author, last saved by, company and manager go, as with Word’s Document Inspector') }}
              </label>
              <label v-if="item.personal && (review.inspection.personalDefaultOffered || review.inspection.personalDefault)" class="personal">
                <input type="checkbox" :checked="review.inspection.personalDefault" @change="$emit('personal-default', $event.target.checked)" />
                {{ t('Do this for every file I change that has no comments or tracked changes (remembered in this browser)') }}
              </label>
            </li>
          </ul>
          <p v-if="!review.inspection.canChange && release.some((i) => i.action || i.personal)" class="locked">{{ t('The document is restricted: choose Edit anyway to remove these here.') }}</p>
        </details>
      </section>

      <section v-if="review.accessibility" class="release accessibility" aria-labelledby="a11y-title">
        <details ref="a11yEl" class="section" :open="a11yOpen">
          <summary><h3 id="a11y-title" class="section-title">{{ t('Accessibility') }}</h3> <span class="count" :class="{ warn: a11yProblems }">{{ a11yCount }}</span></summary>
          <p v-if="!review.accessibility.length" class="clean">{{ t('No accessibility issues found: pictures have alt text, tables have header rows, headings are in order.') }}</p>
          <ul v-else>
            <li v-for="a in review.accessibility" :key="a.id" :class="a.severity === 'tip' ? 'info' : 'warn'">
              <span><strong>{{ t('{\{severity}\}: {\{title}\}.', { severity: t(SEVERITY[a.severity]), title: a.title }) }}</strong> {{ a.text }}</span>
              <button v-if="a.count" type="button" @click="$emit('show-issue', a.id)">{{ a.count > 1 ? t('Show ({\{count}\})', { count: a.count }) : t('Show') }}</button>
              <form v-if="a.form" class="title-form" @submit.prevent="title.trim() && $emit('title', title)">
                <input v-model="title" type="text" :aria-label="t('Document title')" :placeholder="t('Title')" :disabled="!canChangeTitle" />
                <button type="submit" :disabled="!title.trim() || !canChangeTitle">{{ t('Add title') }}</button>
              </form>
            </li>
          </ul>
        </details>
      </section>

      <!-- Only for a CV (or when Help asks for the check): an essay or a letter has no use for it. -->
      <section v-if="review.screening && (review.screening.cv || focus === 'screening')" class="release screening" aria-labelledby="ats-title">
        <details ref="atsEl" class="section" :open="atsOpen">
          <summary><h3 id="ats-title" class="section-title">{{ t('CV screening software') }}</h3> <span class="count" :class="{ warn: atsProblems }">{{ atsCount }}</span></summary>
          <p class="intro">{{ t('Many employers put applications through software that reads a CV’s text before anyone does. It reads plain paragraphs well and can miss or mix up the rest.') }}</p>
          <p v-if="!review.screening.issues.length" class="clean">{{ t('Nothing found that such software is known to miss: contact details are in the text, and there are no text boxes, columns or pictures to lose.') }}</p>
          <ul v-else>
            <li v-for="a in review.screening.issues" :key="a.id" :class="a.severity === 'tip' ? 'info' : 'warn'">
              <span><strong>{{ t('{\{severity}\}: {\{title}\}.', { severity: t(SEVERITY[a.severity]), title: a.title }) }}</strong> {{ a.text }}</span>
              <button v-if="a.count" type="button" @click="$emit('show-issue', a.id)">{{ a.count > 1 ? t('Show ({\{count}\})', { count: a.count }) : t('Show') }}</button>
            </li>
          </ul>
        </details>
      </section>

      <details v-if="shown.length" class="section changes-section" :open="review.paragraphs.length <= OPEN_CHANGES">
        <summary><span class="section-title">{{ t('Changed paragraphs') }}</span> <span class="count">{{ review.paragraphs.length }}</span></summary>
        <ol class="changes">
          <li v-for="(c, i) in shown" :key="i" class="change" :class="c.kind">
            <div class="where">
              <span>{{ whereText(c) }}</span>
              <span class="kind">{{ t(KIND[c.kind]) }}</span>
              <span v-if="c.tracked" class="tag">{{ t('Tracked') }}</span>
              <span v-else-if="c.resolved" class="tag resolved">{{ t('Change accepted or rejected') }}</span>
            </div>
            <p class="words">
              <template v-for="(w, k) in excerpt(c.words)" :key="k"><del v-if="w.type === 'del'">{{ w.text }}</del><ins v-else-if="w.type === 'ins'">{{ w.text }}</ins><span v-else-if="w.type === 'gap'" class="gap">…</span><span v-else>{{ w.text }}</span></template>
              <span v-if="isEmpty(c.words)" class="empty">{{ t('(empty paragraph)') }}</span>
            </p>
            <ul v-if="c.formatting" class="formatting">
              <li v-for="f in c.formatting" :key="f">{{ formattingText(f) }}</li>
            </ul>
          </li>
        </ol>
        <p v-if="review.paragraphs.length > shown.length" class="more">{{ t('…and {\{n}\} more', { n: review.paragraphs.length - shown.length }) }}</p>
      </details>
      </div>

      <footer>
        <!-- A new version's name, for a changed document saved as a new file (see versionName.js). -->
        <div v-if="versioning?.offered" class="version-name" role="group" :aria-label="t('File name')">
          <p class="version-file"><T k="Downloads as {{name}}"><template #name><strong class="version-name-value">{{ versioning.name }}</strong></template></T></p>
          <label><input type="checkbox" :checked="versioning.on" @change="$emit('versioning', { on: $event.target.checked })" /> {{ t('Name it as a new version (v2, v3…), so earlier copies keep their names') }}</label>
          <label v-if="versioning.on && versioning.initials"><input type="checkbox" :checked="versioning.initialsOn" @change="$emit('versioning', { initials: $event.target.checked })" /> {{ t('With my initials ({\{initials}\})', { initials: versioning.initials }) }}</label>
        </div>
        <label class="skip"><input type="checkbox" :checked="skip" @change="$emit('skip', $event.target.checked)" /> {{ t('Download without this review next time') }}</label>
        <div class="buttons">
          <button type="button" @click="$emit('close')">{{ t('Keep editing') }}</button>
          <button ref="downloadButton" type="button" class="primary" @click="$emit('download')">{{ ({ share: t('Share…'), save: t('Save'), saveAs: t('Save as…') })[action] || t('Download') }}</button>
        </div>
      </footer>
    </section>
  </div>
</template>

<script setup>
// "Review my changes": shown before Download (or from the toolbar), so what will go back to the
// recipient is clear: every paragraph that changed, with its words, and anything else that changes.
import { formatList, listSeparator, msg, quoted, t, tn } from '../i18n.js';
import T from './T.vue';
import { hostName } from '../editor/hfNames.js';
import { computed, nextTick, onMounted, ref } from 'vue';
import { PERSONAL } from '../docx/properties.js';

const props = defineProps({
  // From DocxDocument.review(): { paragraphs, commentsRemoved, insertions, deletions, tracking, trackingSwitched, stylesAdded, listsAdded },
  // with signature ({ count, removed }), protection ({ mode, password }) and overridden from the editor.
  review: { type: Object, required: true },
  author: { type: String, default: '' },
  skip: { type: Boolean, default: false },
  // Opened to look at one part ('release', 'accessibility' or 'screening', from Help): that part opens, in view.
  focus: { type: String, default: '' },
  // What its main button does: 'download', 'share' (Download's menu: Share…), 'save' (into the file opened) or 'saveAs'.
  action: { type: String, default: 'download' },
  // The download's name, and whether it is a new version's: { offered, on, name, initials, initialsOn }.
  versioning: { type: Object, default: null },
});
const emit = defineEmits(['close', 'download', 'skip', 'update-fields', 'release', 'personal', 'personal-default', 'show-issue', 'title', 'update-properties', 'versioning']);

const SEVERITY = { error: msg('Error'), warning: msg('Warning'), tip: msg('Tip') };
const title = ref('');
const canChangeTitle = computed(() => props.review.inspection?.canChange !== false);

// Word's "update fields on open" (w:updateFields), set from the fields note.
const updateOnOpen = ref(!!props.review.fields?.updateOnOpen);
function setUpdateOnOpen(on) {
  updateOnOpen.value = on;
  emit('update-fields', on);
}

const KIND = { changed: msg('Changed'), added: msg('Added'), removed: msg('Removed') };
const LIMIT = 100;
const CONTEXT = 8; // words of unchanged text kept around a change

const dialog = ref(null);
const downloadButton = ref(null);
const releaseEl = ref(null);
const a11yEl = ref(null);
const atsEl = ref(null);
onMounted(async () => {
  const part = { release: releaseEl.value, accessibility: a11yEl.value, screening: atsEl.value }[props.focus];
  if (!part) {
    downloadButton.value?.focus();
    return;
  }
  part.open = true;
  await nextTick();
  part.scrollIntoView({ block: 'start' });
  part.querySelector('summary')?.focus();
});

const shown = computed(() => props.review.paragraphs.slice(0, LIMIT));

const list = (names) => formatList(names.map((n) => quoted(n)));
const quoteValue = (v) => quoted(v.length > 60 ? `${v.slice(0, 60)}…` : v);
const sentence = (parts) => t('{{list}}.', { list: parts.join(listSeparator()) });

const overview = computed(() => (toCheck.value
  ? tn(toCheck.value, '1 thing to check below.', '{{n}} things to check below.')
  : t('Nothing to check: ready to download.')));

/** Where a changed paragraph is: its number, in a footnote or an endnote, in a table. */
function whereText(c) {
  const note = /^(Footnote|Endnote) (\S+)$/.exec(c.where || '');
  const vars = { number: c.number, n: note?.[2] };
  if (note) {
    return t(note[1] === 'Footnote'
      ? (c.inTable ? 'Footnote {{n}}, paragraph {{number}} (in a table)' : 'Footnote {{n}}, paragraph {{number}}')
      : (c.inTable ? 'Endnote {{n}}, paragraph {{number}} (in a table)' : 'Endnote {{n}}, paragraph {{number}}'), vars);
  }
  if (c.where) {
    const where = hostName(c.where);
    return c.inTable ? t('{{where}}, paragraph {{number}} (in a table)', { ...vars, where }) : t('{{where}}, paragraph {{number}}', { ...vars, where });
  }
  return t(c.inTable ? 'Paragraph {{number}} (in a table)' : 'Paragraph {{number}}', vars);
}

// What changed in a paragraph whose text didn't (see formattingChanges in docx/review.js).
msg('Tracked change accepted or rejected'); msg('Picture added'); msg('Picture removed');
msg('Layout of a picture changed (size, wrapping, position or alt text)'); msg('Comment added'); msg('Comment removed');
msg('Paragraph break deleted: it joins the next paragraph when accepted'); msg('Paragraph break inserted');
msg('List or list level changed'); msg('Text formatting changed (such as bold, italic, superscript or highlight)');
const ALIGN = { justified: msg('justified'), centred: msg('centred'), right: msg('right'), left: msg('left') };
function formattingText(f) {
  const style = /^Style: (.*) → (.*)$/.exec(f);
  if (style) return t('Style: {{from}} → {{to}}', { from: style[1], to: style[2] });
  const align = /^Alignment: (\w+) → (\w+)$/.exec(f);
  if (align) return t('Alignment: {{from}} → {{to}}', { from: t(ALIGN[align[1]] || align[1]), to: t(ALIGN[align[2]] || align[2]) });
  return t(f);
}

const summary = computed(() => {
  const counts = { changed: 0, added: 0, removed: 0 };
  for (const p of props.review.paragraphs) counts[p.kind]++;
  const parts = [];
  if (counts.changed) parts.push(tn(counts.changed, '1 paragraph changed', '{{n}} paragraphs changed'));
  if (counts.added) parts.push(t('{{n}} added', { n: counts.added }));
  if (counts.removed) parts.push(t('{{n}} removed', { n: counts.removed }));
  const r = props.review;
  const l = r.layout;
  const layoutChanged = l && Object.keys(l.before).some((k) => l.before[k] !== l.after[k]);
  if (!parts.length) return layoutChanged || r.trackingSwitched || (r.password && !r.password.kept) || r.commentsRemoved.length || r.commentsAdded?.length || r.commentsEdited?.length || r.commentsResolved?.length || r.commentsReopened?.length
    ? t('The text is unchanged.')
    : r.restored ? t('No changes since the restored copy.') : t('No changes: the file is the same as the one you opened.');
  return sentence(parts);
});

// The kinds of field Word works out (from fieldReview in docx/fields.js): as the document has them, and as its own.
const FIELDS_HAS = { 'a table of contents': msg('a table of contents'), 'tables of contents': msg('tables of contents'), 'cross-references': msg('cross-references'), 'figure and table numbers': msg('figure and table numbers') };
const FIELDS_OWN = { 'a table of contents': msg('table of contents'), 'tables of contents': msg('tables of contents'), 'cross-references': msg('cross-references'), 'figure and table numbers': msg('figure and table numbers') };
// Property labels (docx/properties.js), shown with t().
msg('Author'); msg('Last saved by'); msg('Title'); msg('Subject'); msg('Keywords'); msg('Comments'); msg('Category'); msg('Status');
msg('Company'); msg('Manager'); msg('Template'); msg('Hyperlink base');
const PROTECTION = { readOnly: msg('no changes (read only)'), comments: msg('comments only'), forms: msg('filling in forms only'), trackedChanges: msg('tracked changes only') };

const notes = computed(() => {
  const r = props.review;
  const out = [];
  if (r.restored) out.push({ kind: 'info', text: t('Restored from the copy kept on this device: the changes made before it was kept are in the document, but only those made since are listed here.') });
  if (r.label) out.push({ kind: 'info', text: t('Sensitivity label {{label}} stays on the file, unchanged.', { label: quoted(r.label.name || t('set in Office')) }) });
  else if (r.marking?.value) out.push({ kind: 'info', text: t('Classification {{label}} stays on the file, unchanged.', { label: quoted(r.marking.value) }) });
  // Restrictions and signatures first: they say what the recipient gets back.
  const sig = r.signature;
  if (sig?.removed) {
    out.push({ kind: 'warn', text: tn(sig.count,
      'The digital signature is removed from the downloaded file: it would no longer match the changed document, and Word removes it too when a signed document is edited. If the document must be signed, ask for it to be signed again.',
      'The {{n}} digital signatures are removed from the downloaded file: they would no longer match the changed document, and Word removes them too when a signed document is edited. If the document must be signed, ask for it to be signed again.') });
  } else if (sig) {
    out.push({ kind: 'good', text: tn(sig.count,
      'Nothing has changed, so the file downloads exactly as it was opened and its digital signature stays valid.',
      'Nothing has changed, so the file downloads exactly as it was opened and its digital signatures stay valid.') });
  }
  // Encryption with a password (Word's Encrypt with Password): what the downloaded file asks for.
  const pw = r.password;
  if (pw?.removed) out.push({ kind: 'warn', text: t('The password is removed: the downloaded file opens without one, for anyone who has it.') });
  else if (pw?.added) out.push({ kind: 'info', text: t('The downloaded file is encrypted with the password you set: it opens, in Word or here, only with it.') });
  else if (pw?.changed) out.push({ kind: 'info', text: t('The downloaded file is encrypted with the new password you set: the old one no longer opens it.') });
  else if (pw?.kept) out.push({ kind: 'good', text: t('The downloaded file stays encrypted with its password, as Word saves it.') });
  const p = r.protection;
  if (p) {
    const label = t(PROTECTION[p.mode]);
    out.push(r.overridden
      ? { kind: 'warn', text: p.password
        ? t('Restrict Editing in Word allows {{label}}, and you chose to edit anyway. The restriction stays in the downloaded file, with its password, so Word still applies it.', { label })
        : t('Restrict Editing in Word allows {{label}}, and you chose to edit anyway. The restriction stays in the downloaded file, so Word still applies it.', { label }) }
      : { kind: 'info', text: t('Restrict Editing ({{label}}) stays in the downloaded file, so Word still applies it.', { label }) });
  }
  // Saving records the edit in the properties, as Word does (unless switched off).
  const pr = r.properties;
  if (pr?.available && pr.changed) {
    const by = pr.by ? t('last saved by {{name}}', { name: pr.by })
      : t('last saved by kept as {{name}} (give your name with a comment or Track changes to record it)', { name: quoted(pr.lastBy || t('nobody')) });
    const what = [t('modified now'), r.inspection?.removePersonal ? null : by, pr.revision && t('revision {{revision}}', { revision: pr.revision })].filter(Boolean).join(listSeparator());
    out.push({ kind: 'info', properties: true, text: pr.on ? t('The document’s properties record this edit: {{what}}.', { what }) : t('The document’s properties stay as they were: they don’t record this edit.') });
  }
  // Fields Word works out (tables of contents, cross-references, caption numbers) show what they
  // showed when the file was last saved in Word: after editing the text they may be out of date.
  const f = r.fields;
  const l = r.layout;
  const edited = r.paragraphs.length > 0 || (l && Object.keys(l.before).some((k) => l.before[k] !== l.after[k]));
  if (f?.updatable.length && edited) {
    const what = formatList(f.updatable.map((k) => t(FIELDS_HAS[k] || k)));
    if (f.updatedHere) {
      const own = formatList(f.updatable.map((k) => t(FIELDS_OWN[k] || k)));
      const several = f.updatable.length > 1 || /s$/.test(f.updatable[0]);
      const asks = f.alreadyUpdating || f.updateOnOpen;
      out.push({ kind: 'info', fields: !f.alreadyUpdating, text: t(several
        ? (asks ? 'This document’s {{what}} were updated here (Update fields, F9). Page numbers are Word’s: the file asks Word to update them when it is opened.'
          : 'This document’s {{what}} were updated here (Update fields, F9). Page numbers are Word’s: tick below so Word updates them when the file is opened.')
        : (asks ? 'This document’s {{what}} was updated here (Update fields, F9). Page numbers are Word’s: the file asks Word to update them when it is opened.'
          : 'This document’s {{what}} was updated here (Update fields, F9). Page numbers are Word’s: tick below so Word updates them when the file is opened.'), { what: own }) });
    } else {
      out.push(f.alreadyUpdating
        ? { kind: 'info', text: t('This document has {{what}}. The file asks Word to update them when it is opened.', { what }) }
        : { kind: 'warn', fields: true, text: t('This document has {{what}}: they may be out of date after your changes. Update them here with Update fields (F9) on the toolbar; page numbers in a table of contents are Word’s, so also tick below, or in Word select all (Ctrl+A) and press F9 before you send the file.', { what }) });
    }
  }
  if (f?.citationsChanged) {
    out.push({ kind: 'warn', text: t('Citations were added or removed, but the bibliography doesn’t change until it is refreshed in Word, with your reference manager (Zotero, EndNote, Mendeley) or References › Update Citations and Bibliography.') });
  }
  if (r.insertions || r.deletions || r.rowsTracked || r.cellsTracked || r.formatChanges) {
    const what = formatList([
      r.insertions && tn(r.insertions, '1 insertion', '{{n}} insertions'),
      r.deletions && tn(r.deletions, '1 deletion', '{{n}} deletions'),
      r.formatChanges && tn(r.formatChanges, '1 formatting change', '{{n}} formatting changes'),
      r.rowsTracked && tn(r.rowsTracked, '1 table row', '{{n}} table rows'),
      r.cellsTracked && tn(r.cellsTracked, '1 table cell', '{{n}} table cells'),
    ].filter(Boolean));
    out.push({ kind: 'good', text: t('Recorded as tracked changes ({{what}}), so the recipient can accept or reject them in Word.', { what }) });
  }
  if (r.resolved?.accepted || r.resolved?.rejected) {
    const { accepted, rejected } = r.resolved;
    let text;
    if (accepted && rejected) {
      text = t('You accepted {{accepted}} and rejected {{rejected}}. As in Word, accepting and rejecting aren’t themselves tracked.', {
        accepted: tn(accepted, '1 tracked change', '{{n}} tracked changes'),
        rejected: tn(rejected, '1 change', '{{n}} changes'),
      });
    } else if (accepted) {
      text = tn(accepted, 'You accepted 1 tracked change. As in Word, accepting and rejecting aren’t themselves tracked.', 'You accepted {{n}} tracked changes. As in Word, accepting and rejecting aren’t themselves tracked.');
    } else {
      text = tn(rejected, 'You rejected 1 tracked change. As in Word, accepting and rejecting aren’t themselves tracked.', 'You rejected {{n}} tracked changes. As in Word, accepting and rejecting aren’t themselves tracked.');
    }
    out.push({ kind: 'info', text });
  }
  // A document started here (blank, or new from a template) has no recipient's version to mark changes against.
  if (!r.startedHere && r.paragraphs.some((p) => !p.tracked && !p.resolved && (!p.formatting || /^Picture/.test(p.formatting[0])))) {
    out.push({ kind: 'warn', text: t('Some text changes aren’t tracked: the recipient won’t see them marked. Undo them and turn on Track changes to mark them.') });
  }
  if (r.paragraphs.some((p) => p.formatting && !p.tracked && !/^(Paragraph break|Comment|Tracked change|Picture)/.test(p.formatting[0]))) {
    out.push({ kind: 'info', text: t('Formatting changed while Track changes was off is applied directly, not tracked.') });
  }
  out.push(...layoutNotes(r.layout));
  if (r.trackingSwitched) {
    out.push({ kind: 'info', text: r.tracking ? t('Track Changes will be on when the file is opened in Word.') : t('Track Changes will be off when the file is opened in Word.') });
  }
  const quote = (text) => quoted(text.length > 80 ? `${text.slice(0, 80)}…` : text);
  for (const c of r.commentsAdded || []) {
    out.push({ kind: 'good', text: !c.parentId ? t('Comment added by {{author}}: {{text}}', { author: c.author, text: quote(c.text) })
      : c.parentAuthor ? t('Reply by {{author}} to {{to}}: {{text}}', { author: c.author, to: c.parentAuthor, text: quote(c.text) })
        : t('Reply by {{author}} to a comment: {{text}}', { author: c.author, text: quote(c.text) }) });
  }
  for (const c of r.commentsEdited || []) out.push({ kind: 'info', text: t('Comment by {{author}} edited.', { author: c.author }) });
  for (const c of r.commentsResolved || []) out.push({ kind: 'info', text: t('Comment by {{author}} resolved.', { author: c.author }) });
  for (const c of r.commentsReopened || []) out.push({ kind: 'info', text: t('Comment by {{author}} reopened.', { author: c.author }) });
  for (const c of r.commentsRemoved) {
    out.push({ kind: 'info', text: t('Comment by {{author}} removed, with the text it was attached to.', { author: c.author }) });
  }
  if (r.stylesAdded) out.push({ kind: 'info', text: t('Styles you used are added to the file’s style list.') });
  if (r.listsAdded) out.push({ kind: 'info', text: t('Bulleted or numbered lists you started are added to the file’s list definitions.') });
  return out;
});

// Notes that need a look (a warning, or a choice to make) are shown; the others are folded away.
const attention = computed(() => notes.value.filter((n) => n.kind === 'warn' || n.properties || n.fields));
const details = computed(() => notes.value.filter((n) => !attention.value.includes(n)));
const OPEN_CHANGES = 5; // more changed paragraphs than this are folded away, behind their count

const releaseWarnings = computed(() => release.value.filter((i) => i.kind === 'warn').length);
// Open where something needs a look, or where a choice was made for you (personal information).
const releaseOpen = computed(() => releaseWarnings.value > 0 || props.focus === 'release' || !!props.review.inspection?.removePersonalAuto);
const releaseCount = computed(() => (releaseWarnings.value ? t('{{n}} to check', { n: releaseWarnings.value })
  : release.value.length ? tn(release.value.length, '1 note', '{{n}} notes') : t('Nothing hidden')));

const a11yProblems = computed(() => (props.review.accessibility || []).filter((a) => a.severity !== 'tip').length);
const a11yOpen = computed(() => a11yProblems.value > 0 || props.focus === 'accessibility');
const a11yCount = computed(() => {
  const all = props.review.accessibility || [];
  if (!all.length) return t('No issues');
  const tips = all.length - a11yProblems.value;
  return [a11yProblems.value && tn(a11yProblems.value, '1 issue', '{{n}} issues'), tips && tn(tips, '1 tip', '{{n}} tips')].filter(Boolean).join(listSeparator());
});

// Screening software: open, and counted among the things to check, for a document that reads as a
// CV; for any other it is there, closed, should it be one.
const atsProblems = computed(() => (props.review.screening?.issues || []).filter((a) => a.severity !== 'tip').length);
const atsOpen = computed(() => (props.review.screening?.cv && props.review.screening.issues.length > 0) || props.focus === 'screening');
const atsCount = computed(() => {
  const all = props.review.screening?.issues || [];
  if (!all.length) return props.review.screening?.cv ? t('none found') : '';
  const tips = all.length - atsProblems.value;
  return [atsProblems.value && t('{{n}} to check', { n: atsProblems.value }), tips && tn(tips, '1 tip', '{{n}} tips')].filter(Boolean).join(listSeparator());
});

/** What needs a look before downloading: warnings, release items, accessibility issues, and a CV's screening issues. */
const toCheck = computed(() => notes.value.filter((n) => n.kind === 'warn').length + releaseWarnings.value + a11yProblems.value + (props.review.screening?.cv ? atsProblems.value : 0));

/**
 * "Before you release": what the file carries that a reader of the page may not see, as Word's
 * Document Inspector finds it, with a way to remove what can be removed here.
 */
const release = computed(() => {
  const i = props.review.inspection;
  if (!i) return [];
  const out = [];
  if (i.comments.count) {
    const n = i.comments.count;
    out.push({ id: 'comments', kind: 'warn', action: 'comments', button: t('Remove all comments'), text: i.comments.authors.length
      ? tn(n, '1 comment by {{names}}. Comments go with the file: anyone who opens it can read them.', '{{n}} comments by {{names}}. Comments go with the file: anyone who opens it can read them.', { names: list(i.comments.authors) })
      : tn(n, '1 comment. Comments go with the file: anyone who opens it can read them.', '{{n}} comments. Comments go with the file: anyone who opens it can read them.') });
  }
  if (i.revisions) {
    const n = i.revisions;
    out.push({ id: 'changes', kind: 'warn', action: 'changes', button: t('Accept all changes'), text: i.revisionAuthors.length
      ? tn(n, '1 tracked change by {{names}}. Until it is accepted or rejected, the file keeps the earlier wording, deleted text included, and anyone can see it in Word.', '{{n}} tracked changes by {{names}}. Until they are accepted or rejected, the file keeps the earlier wording, deleted text included, and anyone can see it in Word.', { names: list(i.revisionAuthors) })
      : tn(n, '1 tracked change. Until it is accepted or rejected, the file keeps the earlier wording, deleted text included, and anyone can see it in Word.', '{{n}} tracked changes. Until they are accepted or rejected, the file keeps the earlier wording, deleted text included, and anyone can see it in Word.') });
  }
  if (i.hidden.count) {
    const stuck = i.hidden.count - i.hidden.removable;
    const sample = quoteValue(i.hidden.sample);
    const parts = [tn(i.hidden.count,
      'Hidden text: 1 passage, such as {{sample}} – Word doesn’t show or print it, but anyone can show it again.',
      'Hidden text: {{n}} passages, such as {{sample}} – Word doesn’t show or print it, but anyone can show it again.', { sample })];
    if (stuck === i.hidden.count) parts.push(tn(stuck, 'It is in content Intact can’t change: remove it in Word.', 'They are in content Intact can’t change: remove them in Word.'));
    else if (stuck) parts.push(tn(stuck, '1 passage is in content Intact can’t change: remove it in Word.', '{{n}} passages are in content Intact can’t change: remove them in Word.'));
    out.push({ id: 'hidden', kind: 'warn', action: i.hidden.removable ? 'hidden' : null, button: t('Remove hidden text'), text: parts.join(' ') });
  }
  // Redaction: what is blacked out, and where what was redacted this session still is.
  const red = i.redacted || { passages: 0, leftovers: [] };
  if (red.passages) {
    out.push({ id: 'redacted', kind: 'info', text: tn(red.passages,
      '1 redacted passage (█). Redacting here isn’t tracked, so the text under it isn’t in the file.',
      '{{n}} redacted passages (█). Redacting here isn’t tracked, so the text under them isn’t in the file.') });
  }
  if (red.leftovers.length) {
    const lines = red.leftovers.map((l) => {
      const places = formatList([
        l.redactable && tn(l.redactable, 'once in the text', '{{n}} times in the text'),
        l.tracked && tn(l.tracked, 'once in tracked changes (accept or reject them, then redact)', '{{n}} times in tracked changes (accept or reject them, then redact)'),
        l.locked && tn(l.locked, 'once in content Intact can’t change (remove it in Word)', '{{n}} times in content Intact can’t change (remove it in Word)'),
        l.comments && tn(l.comments, 'in 1 comment (edit or delete it)', 'in {{n}} comments (edit or delete them)'),
        l.properties && t('in the document properties (change them in Word: File › Info)'),
      ].filter(Boolean));
      return t('{{text}} {{places}}', { text: quoteValue(l.text), places });
    });
    const redactable = red.leftovers.some((l) => l.redactable);
    out.push({
      id: 'redacted-left', kind: 'warn', action: redactable ? 'redact' : null, button: t('Redact them all'),
      text: t('What you redacted is still in the file: {{places}}.', { places: lines.join(t('; ')) }),
    });
  }
  const p = i.properties || { core: [], app: [], custom: [] };
  const props_ = [...p.core, ...p.app];
  const personal = props_.filter((x) => PERSONAL.has(x.label));
  const names = [...new Set([...i.comments.authors, ...i.revisionAuthors])].filter((n) => n !== 'Author');
  const property = (x) => t('{{label}} {{value}}', { label: t(x.label), value: quoteValue(x.value) });
  if (i.removePersonal) {
    // Chosen by the default you set: say what goes, and that it can be kept in this file.
    out.push({ id: 'personal', kind: 'good', personal: true, text: !i.removePersonalAuto
      ? t('Personal information is removed from the downloaded file.')
      : personal.length
        ? t('Personal information is removed from the downloaded file ({{what}}), as you chose for files you change that have no comments or tracked changes. Untick to keep it in this one.', { what: personal.map(property).join(listSeparator()) })
        : t('Personal information is removed from the downloaded file, as you chose for files you change that have no comments or tracked changes. Untick to keep it in this one.') });
  } else if (personal.length || names.length) {
    const parts = [personal.length && personal.map(property).join(listSeparator()), names.length && t('names on comments and tracked changes ({{names}})', { names: list(names) })].filter(Boolean);
    // Someone else's name, where yours is known: a file made from someone else's carries theirs.
    const others = i.you ? personal.filter((x) => x.value.trim().toLowerCase() !== i.you.trim().toLowerCase()) : [];
    let text = t('Personal information: {{what}}.', { what: parts.join(t('; ')) });
    if (others.length === personal.length && others.length) text += ` ${t('That isn’t you ({{you}}): a file made from someone else’s often carries their name.', { you: i.you })}`;
    else if (others.length) text += ` ${t('{{labels}} isn’t you ({{you}}): a file made from someone else’s often carries their name.', { labels: formatList(others.map((x) => t(x.label))), you: i.you })}`;
    out.push({ id: 'personal', kind: 'warn', personal: true, text });
  }
  const other = props_.filter((x) => !PERSONAL.has(x.label));
  const custom = p.custom.filter((x) => !/^MSIP_Label_/.test(x.name) && x.value);
  if (other.length || custom.length) {
    const parts = [other.map(property).join(listSeparator()), custom.length && t('custom: {{properties}}', { properties: custom.map((x) => t('{{label}} {{value}}', { label: x.name, value: quoteValue(x.value) })).join(listSeparator()) })].filter(Boolean);
    out.push({ id: 'properties', kind: 'info', text: t('Document properties: {{what}}. They go with the file: change them in Word (File › Info) if they shouldn’t.', { what: parts.join(t('; ')) }) });
  }
  if (i.customXml) out.push({ id: 'customXml', kind: 'info', text: tn(i.customXml,
    '1 custom XML data part, such as document-library properties or data linked to fields. Kept as it is: check it with Word’s Document Inspector if it may hold information you don’t want to release.',
    '{{n}} custom XML data parts, such as document-library properties or data linked to fields. Kept as it is: check them with Word’s Document Inspector if they may hold information you don’t want to release.') });
  if (i.embedded) out.push({ id: 'embedded', kind: 'info', text: tn(i.embedded,
    '1 embedded file (such as a spreadsheet behind a chart): it can hold more than the page shows. Check it in Word.',
    '{{n}} embedded files (such as a spreadsheet behind a chart): they can hold more than the page shows. Check them in Word.') });
  if (i.macros) out.push({ id: 'macros', kind: 'warn', text: t('The file contains macros (Visual Basic code). Kept as they are; check them in Word before you release it.') });
  return out;
});

// Tables, rows, columns and pictures added or removed, one message each.
const LAYOUT = {
  tables: ['1 table added', '{{n}} tables added', '1 table removed', '{{n}} tables removed'],
  rows: ['1 table row added', '{{n}} table rows added', '1 table row removed', '{{n}} table rows removed'],
  columns: ['1 table column added', '{{n}} table columns added', '1 table column removed', '{{n}} table columns removed'],
  pictures: ['1 picture added', '{{n}} pictures added', '1 picture removed', '{{n}} pictures removed'],
};
msg('1 table added'); msg('{{n}} tables added'); msg('1 table removed'); msg('{{n}} tables removed');
msg('1 table row added'); msg('{{n}} table rows added'); msg('1 table row removed'); msg('{{n}} table rows removed');
msg('1 table column added'); msg('{{n}} table columns added'); msg('1 table column removed'); msg('{{n}} table columns removed');
msg('1 picture added'); msg('{{n}} pictures added'); msg('1 picture removed'); msg('{{n}} pictures removed');

/** Tables, rows, columns and pictures added or removed (in all, as counted before and after). */
function layoutNotes(layout) {
  if (!layout) return [];
  const { before, after } = layout;
  const parts = [];
  const change = (key) => {
    const d = after[key] - before[key];
    const [addOne, addMany, removeOne, removeMany] = LAYOUT[key];
    if (d > 0) parts.push(tn(d, addOne, addMany));
    if (d < 0) parts.push(tn(-d, removeOne, removeMany));
  };
  change('tables');
  // Rows and columns of tables added or removed whole aren't counted again.
  if (!(after.tables - before.tables)) {
    change('rows');
    change('columns');
  }
  change('pictures');
  return parts.length ? [{ kind: 'info', text: sentence(parts) }] : [];
}

const isEmpty = (words) => !words.some((w) => w.text.trim());

/** The words of a change, with long unchanged stretches shortened to a few words around it. */
function excerpt(words) {
  if (words.length === 1) return words;
  return words.flatMap((w, i) => {
    if (w.type !== 'same') return [w];
    const tokens = w.text.match(/\s+|[^\s]+/g) || [];
    const keep = CONTEXT * 2; // words and spaces
    if (tokens.length <= keep * 2) return [w];
    const first = i === 0;
    const last = i === words.length - 1;
    if (first) return [{ type: 'gap' }, { type: 'same', text: tokens.slice(-keep).join('') }];
    if (last) return [{ type: 'same', text: tokens.slice(0, keep).join('') }, { type: 'gap' }];
    return [{ type: 'same', text: tokens.slice(0, keep).join('') }, { type: 'gap' }, { type: 'same', text: tokens.slice(-keep).join('') }];
  });
}
</script>

<style scoped>
.review-backdrop {
  position: fixed; inset: 0; z-index: 20; display: flex; align-items: center; justify-content: center;
  padding: 16px; background: rgb(0 0 0 / 35%);
}
.review {
  width: min(720px, 100%); max-height: min(86vh, 900px); display: flex; flex-direction: column;
  background: var(--surface); color: var(--text); border-radius: 8px; box-shadow: 0 12px 40px rgb(0 0 0 / 30%);
}
header { padding: 18px 20px 6px; }
/* Everything between the title and the buttons scrolls, so Download stays in view. */
.body { flex: 1; min-height: 0; overflow: auto; padding-bottom: 12px; }
h2 { margin: 0; font-size: 18px; }
.summary { margin: 6px 0 0; color: var(--muted); }
.overview { margin: 4px 0 0; font-size: 13px; font-weight: 600; color: #1e6b34; }
.overview.warn { color: #8a5300; }
@media (prefers-color-scheme: dark) { .overview { color: #8fd19e; } .overview.warn { color: #ffcf80; } }
.notes { margin: 8px 20px 0; display: flex; flex-direction: column; gap: 6px; font-size: 13px; }
.note-list { margin: 0; padding: 0; list-style: none; display: flex; flex-direction: column; gap: 6px; }
.notes details .note-list { margin-top: 6px; }
.notes li { padding: 6px 10px; border-radius: 4px; background: var(--hover); }
.notes .good { border-left: 3px solid #2e7d32; }
.notes .warn { border-left: 3px solid #c77700; }
.notes .info { border-left: 3px solid var(--border); }
.release { margin: 14px 20px 0; font-size: 13px; }
/* Folded sections: a summary line with the section's name and a count; opened where there is
   something to check. */
.section > summary {
  display: flex; align-items: center; gap: 8px; padding: 4px 0; cursor: pointer; list-style: none;
  font-size: 13px; border-radius: 4px;
}
.section > summary::-webkit-details-marker { display: none; }
.section > summary::before { content: '▸'; color: var(--muted); font-size: 11px; transition: transform .15s; }
.section[open] > summary::before { transform: rotate(90deg); }
.section > summary:focus-visible { outline: 2px solid var(--accent); outline-offset: 2px; }
.section-title { margin: 0; font-size: 13px; font-weight: 600; text-transform: uppercase; letter-spacing: .04em; color: var(--muted); }
.count { padding: 0 7px; border-radius: 9px; background: var(--hover); color: var(--muted); font-size: 12px; }
.count.warn { background: #fdf0d9; color: #7a4a00; }
.section[open] > summary { margin-bottom: 6px; }
.changes-section { margin: 14px 20px 0; }
.release ul { margin: 0; padding: 0; list-style: none; display: flex; flex-direction: column; gap: 6px; }
.release li { padding: 6px 10px; border-radius: 4px; background: var(--hover); display: flex; flex-wrap: wrap; align-items: center; gap: 6px 12px; }
.release li > span { flex: 1 1 280px; }
.release .title-form { flex: 1 1 100%; display: flex; gap: 6px; }
.release .title-form input { flex: 1; min-width: 0; border: 1px solid var(--border); border-radius: 4px; padding: 3px 8px; font: inherit; background: var(--surface); color: inherit; }
.release .good { border-left: 3px solid #2e7d32; }
.release .warn { border-left: 3px solid #c77700; }
.release .info { border-left: 3px solid var(--border); }
.release button { border: 1px solid var(--border); border-radius: 4px; background: var(--surface); color: inherit; font: inherit; padding: 3px 10px; cursor: pointer; }
.release button:hover:not(:disabled) { background: var(--hover); }
.release button:disabled, .release input:disabled + * { opacity: .5; cursor: default; }
.release .personal { flex: 1 1 100%; display: flex; gap: 6px; align-items: flex-start; color: var(--muted); }
.release .clean, .release .locked, .release .intro { margin: 0; color: var(--muted); }
.release .intro { margin-bottom: 6px; }
.update-fields { display: flex; gap: 6px; align-items: center; margin-top: 6px; font-weight: 600; }
.changes { margin: 0; padding: 0; list-style: none; }
.change { padding: 10px 0; border-top: 1px solid var(--border); }
.where { display: flex; flex-wrap: wrap; gap: 8px; align-items: center; font-size: 12px; color: var(--muted); }
.kind { font-weight: 600; }
.tag { padding: 0 6px; border-radius: 8px; background: #efe6fb; color: #6f2dbd; }
.tag.resolved { background: #e6f2ea; color: #1e6b34; }
.words { margin: 4px 0 0; white-space: pre-wrap; overflow-wrap: anywhere; line-height: 1.5; }
del { color: #b3261e; background: rgb(179 38 30 / 8%); }
ins { color: #1e6b34; background: rgb(30 107 52 / 10%); text-decoration: underline; }
.gap, .empty { color: var(--muted); }
.formatting { margin: 4px 0 0; padding-left: 18px; font-size: 13px; color: var(--muted); }
.more { margin: 8px 0 0; color: var(--muted); font-size: 13px; }
footer {
  display: flex; flex-wrap: wrap; gap: 12px; align-items: center; justify-content: space-between;
  padding: 14px 20px; border-top: 1px solid var(--border); margin-top: 12px;
}
.skip { font-size: 13px; color: var(--muted); display: flex; gap: 6px; align-items: center; }
/* The download's name, across the footer above its choices. */
.version-name { flex: 1 0 100%; display: flex; flex-direction: column; gap: 4px; font-size: 13px; }
.version-name p { margin: 0; overflow-wrap: anywhere; }
.version-name label { display: flex; gap: 6px; align-items: flex-start; color: var(--muted); }
.buttons { display: flex; gap: 8px; margin-left: auto; }
.buttons button { padding: 7px 14px; border-radius: 4px; border: 1px solid var(--border); background: var(--surface); color: inherit; font: inherit; cursor: pointer; }
.buttons .primary { background: var(--brand); border-color: var(--brand); color: #fff; font-weight: 600; }
@media (prefers-color-scheme: dark) {
  .tag { background: #3a2a52; color: #d1b3ff; }
  del { color: #ff8a80; }
  ins { color: #8fd19e; }
  .count.warn { background: #4a3812; color: #ffd28a; }
}
</style>
