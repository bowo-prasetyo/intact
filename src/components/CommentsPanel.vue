<template>
  <aside class="comments" :aria-label="t('Comments')">
    <header>
      <h2>{{ t('Comments') }} <span class="count">{{ threads.length }}</span></h2>
      <button type="button" class="close" :title="t('Hide comments')" :aria-label="t('Hide comments')" @click="$emit('close')">✕</button>
    </header>
    <p class="note">{{ t('Add, reply to, edit, resolve and delete comments here.') }}</p>
    <form v-if="composing" class="composer" :aria-label="t('New comment')" @submit.prevent="post" @keydown.esc.stop="$emit('cancel')" @keydown="savedByKey">
      <!-- No browser autocomplete: its list of earlier entries would cover the buttons below. -->
      <label v-if="askName" class="field">{{ t('Your name') }}
        <input ref="nameInput" v-model="nameDraft" type="text" maxlength="100" autocomplete="off" />
      </label>
      <label class="field">{{ t('New comment') }}
        <textarea ref="textInput" v-model="text" rows="3" @keydown.enter.ctrl.prevent="post" @keydown.enter.meta.prevent="post" />
      </label>
      <CommentBank ref="bank" :current="text" @use="useSaved" />
      <p v-if="error" class="error" role="alert">{{ error }}</p>
      <div class="actions">
        <button type="button" @click="$emit('cancel')">{{ t('Cancel') }}</button>
        <button type="submit" class="primary" :title="t('Comment (Ctrl+Enter)')">{{ t('Comment') }}</button>
      </div>
    </form>
    <ol>
      <li v-for="th in threads" :key="th.id">
        <article
          class="thread"
          :class="{ active: th.id === active, done: th.done }"
          tabindex="0"
          :aria-current="th.id === active"
          @click="$emit('select', th.id)"
          @keydown.enter.prevent="$emit('select', th.id)"
        >
          <div v-for="c in [th, ...th.replies]" :key="c.id" class="comment" :class="{ reply: c !== th }">
            <div class="meta">
              <span class="avatar" aria-hidden="true">{{ initials(c) }}</span>
              <span class="author">{{ c.author }}</span>
              <time v-if="c.date" :datetime="c.date">{{ commentDate(c.date) }}</time>
            </div>
            <form v-if="editing?.id === c.id" class="inline" :aria-label="t('Edit comment')" @submit.prevent="saveEdit" @click.stop @keydown.stop @keydown.esc="editing = null">
              <textarea ref="editInput" v-model="editing.text" rows="3" :aria-label="t('Comment text')" @keydown.enter.ctrl.prevent="saveEdit" @keydown.enter.meta.prevent="saveEdit" />
              <div class="actions">
                <button type="button" @click="editing = null">{{ t('Cancel') }}</button>
                <button type="submit" class="primary">{{ t('Save') }}</button>
              </div>
            </form>
            <template v-else>
              <p v-for="(text, i) in c.paragraphs" :key="i" class="text">{{ text }}</p>
              <p v-if="!c.paragraphs.length" class="text empty">{{ t('(no text)') }}</p>
              <div v-if="th.anchored && !readOnly" class="comment-actions" @click.stop>
                <button type="button" class="link" :title="t('Edit this comment by {{author}}', { author: c.author })" @click="startEdit(c)">{{ t('Edit') }}</button>
                <button v-if="c !== th" type="button" class="link" :title="t('Delete this reply (Undo brings it back)')" @click="$emit('delete', c.id)">{{ t('Delete') }}</button>
              </div>
            </template>
          </div>
          <form v-if="replying?.id === th.id" class="inline" :aria-label="t('Reply')" @submit.prevent="saveReply" @click.stop @keydown.stop @keydown.esc="replying = null">
            <label v-if="askName" class="field">{{ t('Your name') }}
              <input ref="replyName" v-model="replying.name" type="text" maxlength="100" autocomplete="off" />
            </label>
            <textarea ref="replyInput" v-model="replying.text" rows="2" :aria-label="t('Reply text')" @keydown.enter.ctrl.prevent="saveReply" @keydown.enter.meta.prevent="saveReply" />
            <p v-if="replying.error" class="error" role="alert">{{ replying.error }}</p>
            <div class="actions">
              <button type="button" @click="replying = null">{{ t('Cancel') }}</button>
              <button type="submit" class="primary">{{ t('Reply') }}</button>
            </div>
          </form>
          <div class="tags">
            <span v-if="th.n" class="tag">{{ th.n }}</span>
            <span v-else class="tag muted">{{ th.place || t('Not anchored in the text') }}</span>
            <span v-if="th.done" class="tag resolved">{{ t('Resolved') }}</span>
            <span v-if="th.isNew" class="tag new">{{ t('New') }}</span>
          </div>
          <div v-if="th.anchored && !readOnly" class="thread-actions" @click.stop>
            <button type="button" @click="startReply(th)">{{ t('Reply') }}</button>
            <button type="button" @click="$emit('resolve', { id: th.id, done: !th.done })">{{ th.done ? t('Reopen') : t('Resolve') }}</button>
            <button type="button" :title="t('Delete this comment and its replies (Undo brings them back)')" @click="$emit('delete', th.id)">{{ t('Delete') }}</button>
          </div>
          <p v-else class="hint">{{ t('Not in the document’s text: reply to, edit or resolve it in Word.') }}</p>
        </article>
      </li>
    </ol>
  </aside>
</template>

<script setup>
import { t } from '../i18n.js';
import { nextTick, ref, watch } from 'vue';
import { formatDate } from '../locale.js';
import CommentBank from './CommentBank.vue';

const props = defineProps({
  threads: { type: Array, required: true }, // [{ id, n, author, date, paragraphs, done, isNew, replies: [...] }]
  active: { type: String, default: null },
  composing: { type: Boolean, default: false }, // show the box for a new comment
  askName: { type: Boolean, default: false }, // the author's name isn't known yet
  readOnly: { type: Boolean, default: false }, // comments can't be changed (the document is restricted)
});
const emit = defineEmits(['select', 'close', 'post', 'cancel', 'delete', 'reply', 'edit', 'resolve']);

const text = ref('');
const nameDraft = ref('');
const error = ref('');
const textInput = ref(null);
const nameInput = ref(null);

watch(() => props.composing, async (on) => {
  if (!on) return;
  text.value = '';
  error.value = '';
  await nextTick();
  (props.askName ? nameInput.value : textInput.value)?.focus();
}, { immediate: true });

// The comment bank: a saved comment put in at the caret, with a space before it after other text.
const bank = ref(null);
function useSaved(saved) {
  const el = textInput.value;
  const v = text.value;
  const from = el && document.activeElement === el ? el.selectionStart : v.length;
  const to = el && document.activeElement === el ? el.selectionEnd : v.length;
  const before = v.slice(0, from);
  const gap = before && !/\s$/.test(before) ? ' ' : '';
  text.value = `${before}${gap}${saved}${v.slice(to)}`;
  error.value = '';
  nextTick(() => {
    el?.focus();
    const at = before.length + gap.length + saved.length;
    el?.setSelectionRange(at, at);
  });
}
/** Alt+1 to Alt+9 in the new-comment box: that saved comment put in. */
function savedByKey(e) {
  if (!e.altKey || e.ctrlKey || e.metaKey || e.shiftKey) return;
  const n = /^Digit([1-9])$/.exec(e.code)?.[1];
  if (n && bank.value?.useNumber(Number(n))) e.preventDefault();
}

// Editing a comment, or replying to a thread: one at a time.
const editing = ref(null); // { id, text }
const replying = ref(null); // { id, text, name, error }
const editInput = ref(null);
const replyInput = ref(null);
const replyName = ref(null);
const first = (r) => (Array.isArray(r.value) ? r.value[0] : r.value);

async function startEdit(c) {
  replying.value = null;
  editing.value = { id: c.id, text: c.paragraphs.join('\n') };
  await nextTick();
  first(editInput)?.focus();
}

function saveEdit() {
  const { id, text } = editing.value;
  editing.value = null;
  emit('edit', { id, text: text.trim() });
}

async function startReply(t) {
  editing.value = null;
  replying.value = { id: t.id, text: '', name: '', error: '' };
  await nextTick();
  (props.askName ? first(replyName) : first(replyInput))?.focus();
}

function saveReply() {
  const r = replying.value;
  if (props.askName && !r.name.trim()) {
    r.error = t('Your name goes on the reply');
    return;
  }
  if (!r.text.trim()) {
    r.error = t('Write the reply first');
    return;
  }
  replying.value = null;
  emit('reply', { id: r.id, text: r.text.trim(), name: r.name.trim() });
}

function post() {
  if (props.askName && !nameDraft.value.trim()) {
    error.value = t('Your name goes on the comment');
    nameInput.value?.focus();
    return;
  }
  if (!text.value.trim()) {
    error.value = t('Write the comment first');
    textInput.value?.focus();
    return;
  }
  emit('post', { text: text.value.trim(), name: nameDraft.value.trim() });
}

function initials(c) {
  if (c.initials) return c.initials.slice(0, 3);
  return c.author.split(/\s+/).filter(Boolean).map((w) => w[0]).join('').slice(0, 2).toUpperCase() || '?';
}

// In the interface's locale (see locale.js).
function commentDate(iso) {
  const d = new Date(iso);
  return Number.isNaN(d.getTime()) ? '' : formatDate(d, { day: 'numeric', month: 'short', year: 'numeric' });
}
</script>

<style scoped>
.comments {
  width: 300px; flex: none; overflow: auto; background: var(--surface); border-left: 1px solid var(--border);
  display: flex; flex-direction: column; font-size: 13px;
}
header { display: flex; align-items: center; justify-content: space-between; padding: 10px 12px 0; }
h2 { font-size: 14px; margin: 0; }
.count { color: var(--muted); font-weight: normal; margin-left: 4px; }
.close { border: 0; background: transparent; color: inherit; cursor: pointer; font-size: 14px; padding: 4px 6px; border-radius: 4px; }
.close:hover { background: var(--hover); }
.note { margin: 4px 12px 8px; color: var(--muted); font-size: 12px; }
ol { list-style: none; margin: 0; padding: 0 8px 12px; display: flex; flex-direction: column; gap: 8px; }
.thread {
  border: 1px solid var(--border); border-radius: 8px; padding: 8px 10px; cursor: pointer;
  background: var(--surface); outline: none;
}
.thread:hover { border-color: #c9a29a; }
.thread:focus-visible, .thread.active { border-color: #d0705c; box-shadow: 0 0 0 2px #f3c3b8; }
.thread.done { opacity: .75; }
.comment + .comment { margin-top: 8px; padding-top: 8px; border-top: 1px dashed var(--border); }
.reply { margin-left: 14px; }
.meta { display: flex; align-items: center; gap: 6px; }
.avatar {
  width: 22px; height: 22px; border-radius: 50%; display: inline-flex; align-items: center; justify-content: center;
  background: #d0705c; color: #fff; font-size: 10px; font-weight: 600; flex: none;
}
.author { font-weight: 600; overflow: hidden; text-overflow: ellipsis; white-space: nowrap; }
time { color: var(--muted); margin-left: auto; white-space: nowrap; }
.text { margin: 4px 0 0; white-space: pre-wrap; overflow-wrap: anywhere; }
.text.empty { color: var(--muted); font-style: italic; }
.tags { display: flex; gap: 6px; margin-top: 6px; }
.tag { font-size: 11px; padding: 1px 6px; border-radius: 9px; background: #f9ddd6; color: #7a2e1f; }
.tag.muted { background: var(--hover); color: var(--muted); }
.tag.resolved { background: #dcefe0; color: #1e6b34; }
.tag.new { background: var(--active); color: var(--accent); }
.comment-actions { display: flex; gap: 8px; margin-top: 2px; }
.link { border: 0; background: transparent; color: var(--muted); font: inherit; font-size: 12px; cursor: pointer; padding: 0; text-decoration: underline dotted; }
.link:hover { color: inherit; }
.thread-actions { display: flex; gap: 6px; margin-top: 8px; }
.thread-actions button { border: 1px solid var(--border); border-radius: 4px; background: var(--surface); color: inherit; font: inherit; font-size: 12px; padding: 2px 8px; cursor: pointer; }
.thread-actions button:hover { background: var(--hover); }
.inline { display: flex; flex-direction: column; gap: 6px; margin-top: 6px; }
.inline textarea { font: inherit; font-size: 13px; color: var(--text); background: var(--surface); border: 1px solid var(--border); border-radius: 4px; padding: 5px 6px; resize: vertical; }
.hint { margin: 6px 0 0; color: var(--muted); font-size: 12px; }
.composer { margin: 0 8px 8px; padding: 8px 10px; border: 1px solid #d0705c; border-radius: 8px; display: flex; flex-direction: column; gap: 6px; }
.field { display: flex; flex-direction: column; gap: 3px; font-size: 12px; color: var(--muted); }
.field input, .field textarea { font: inherit; font-size: 13px; color: var(--text); background: var(--surface); border: 1px solid var(--border); border-radius: 4px; padding: 5px 6px; resize: vertical; }
.error { margin: 0; color: var(--danger); font-size: 12px; }
.actions { display: flex; justify-content: flex-end; gap: 6px; }
.actions button { border: 1px solid var(--border); border-radius: 4px; padding: 4px 10px; background: var(--surface); color: inherit; font: inherit; cursor: pointer; }
.actions .primary { background: #d0705c; border-color: #d0705c; color: #fff; }

@media (max-width: 860px) {
  .comments {
    position: fixed; left: 0; right: 0; bottom: 0; width: auto; max-height: 45vh; z-index: 5;
    border-left: 0; border-top: 1px solid var(--border); box-shadow: 0 -4px 16px rgb(0 0 0 / 12%);
  }
}
</style>
