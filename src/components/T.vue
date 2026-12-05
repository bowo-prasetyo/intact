<script>
// A message with a little markup, rendered as elements, never as HTML (docs/i18n-family.md §4):
//
//   <T k="Choose <strong>Save as PDF</strong> as the printer, then save." />
//   <T k="Or {{link}} for every shortcut."><template #link><a href="#">see Help</a></template></T>
//
// The message is the whole sentence, so a translator can put its words, its markup and its
// placeholders in their own order. <strong>, <em>, <kbd> and <code> only, never nested. A
// placeholder is filled from `vars` (numbers formatted for the locale), else from the slot of its
// name, for a link or a button inside the sentence. `npm run i18n:extract` finds k="…" as it finds t('…').
import { h } from 'vue';
import { t } from '../i18n.js';
import { formatNumber } from '../locale.js';

const TAGS = /<(strong|em|kbd|code)>(.*?)<\/\1>/gs;
const PLACEHOLDER = /\{\{\s*(\w+)\s*\}\}/;

export default {
  name: 'T',
  props: {
    k: { type: String, required: true },
    vars: { type: Object, default: () => ({}) },
  },
  setup(props, { slots }) {
    const fill = (text) => text.split(new RegExp(PLACEHOLDER.source, 'g')).map((part, i) => {
      if (i % 2 === 0) return part;
      const v = props.vars[part];
      if (v != null) return typeof v === 'number' ? formatNumber(v) : String(v);
      return slots[part] ? slots[part]() : `{{${part}}}`;
    }).flat();
    return () => {
      const raw = t(props.k);
      const out = [];
      let at = 0;
      for (const m of raw.matchAll(TAGS)) {
        if (m.index > at) out.push(...fill(raw.slice(at, m.index)));
        out.push(h(m[1], fill(m[2])));
        at = m.index + m[0].length;
      }
      if (at < raw.length) out.push(...fill(raw.slice(at)));
      return out;
    };
  },
};
</script>
