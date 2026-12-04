<template>
  <ModalDialog :title="t('Mark index entry')" @close="$emit('close')" @submit="mark(false)">
    <label>{{ t('Main entry') }}
      <input ref="mainEl" v-model="main" :aria-label="t('Main entry')" autocomplete="off" @input="error = ''" />
    </label>
    <label>{{ t('Subentry') }}
      <input v-model="sub" :aria-label="t('Subentry')" autocomplete="off" :placeholder="t('Optional: listed under the main entry')" />
    </label>
    <p v-if="error" class="error" role="alert">{{ error }}</p>
    <p v-else class="hint">{{ t('An index entry (Word’s XE field) after the selection: it shows nothing in the text. Insert › Index lists the entries with their pages; Update (F9) brings it up to date.') }}{{ count ? ' ' + t(count === 1 ? 'The document has 1 entry marked.' : 'The document has {\{n}\} entries marked.', { n: count }) : '' }}</p>
    <template #actions>
      <button type="button" :disabled="!text" :title="text ? t('Mark “{{text}}” in each paragraph it is in', { text }) : t('Select the text to mark everywhere first')" @click="mark(true)">{{ t('Mark all') }}</button>
      <button type="submit" class="confirm">{{ t('Mark') }}</button>
    </template>
  </ModalDialog>
</template>

<script setup>
// Word's Mark Index Entry (References › Mark Entry, Alt+Shift+X): an entry, and a subentry under it,
// for the index, marked after the selection, or (Mark all) after the selected text in each
// paragraph it is in.
import { t } from '../i18n.js';
import { ref, onMounted } from 'vue';
import ModalDialog from './ModalDialog.vue';

// text: the selected text (one line), or ''; count: the entries marked already.
const props = defineProps({ text: { type: String, default: '' }, count: { type: Number, default: 0 } });
const emit = defineEmits(['close', 'mark']);
const main = ref(props.text);
const sub = ref('');
const error = ref('');
const mainEl = ref(null);

function mark(all) {
  if (!main.value.trim()) return void (error.value = t('Type the entry, as the index is to list it'));
  if (/[:"]/.test(main.value + sub.value)) return void (error.value = t('An entry can’t have a colon or quotation marks: Word reads a colon as the start of a subentry'));
  emit('mark', { main: main.value.trim(), sub: sub.value.trim(), all });
}
onMounted(() => {
  mainEl.value?.focus();
  mainEl.value?.select();
});
</script>
