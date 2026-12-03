import { Marked, type MarkedOptions, type TokenizerExtension } from 'marked';

const CJK_OR_FULLWIDTH_PATTERN = /[\u3000-\u303F\u4E00-\u9FFF\uFF00-\uFFEF]/;
const EDGE_PUNCT_PATTERN = /^[\p{P}\p{S}]|[\p{P}\p{S}]$/u;

function findClosingDoubleAsterisk(src: string): number {
  let i = 2;
  while (i < src.length) {
    const ch = src[i];
    if (ch === '\n' || ch === '\r') return -1;
    if (ch === '\\') {
      i += 2;
      continue;
    }
    if (ch === '`') {
      let ticks = 0;
      while (i + ticks < src.length && src[i + ticks] === '`') ticks++;
      let search = i + ticks;
      let closed = false;
      while (search < src.length) {
        if (src[search] === '\n' || src[search] === '\r') break;
        if (src[search] === '`') {
          let endTicks = 0;
          while (search + endTicks < src.length && src[search + endTicks] === '`') endTicks++;
          if (endTicks === ticks) {
            i = search + endTicks;
            closed = true;
            break;
          }
          search += endTicks;
          continue;
        }
        search++;
      }
      if (closed) continue;
      i += ticks;
      continue;
    }
    if (ch === '*' && src[i + 1] === '*') {
      if (src[i + 2] === '*') return -1;
      return i;
    }
    i++;
  }
  return -1;
}

const cjkStrongExtension: TokenizerExtension = {
  name: 'strong',
  level: 'inline',
  start(src: string) {
    const idx = src.indexOf('**');
    return idx >= 0 ? idx : undefined;
  },
  tokenizer(src: string) {
    if (!src.startsWith('**') || src.startsWith('***')) return undefined;
    const closeIdx = findClosingDoubleAsterisk(src);
    if (closeIdx <= 2) return undefined;
    const inner = src.slice(2, closeIdx);
    if (!inner || /^\s|\s$/.test(inner)) return undefined;
    if (!(CJK_OR_FULLWIDTH_PATTERN.test(inner) || CJK_OR_FULLWIDTH_PATTERN.test(src[closeIdx + 2] ?? '')) || !EDGE_PUNCT_PATTERN.test(inner)) {
      return undefined;
    }
    const raw = src.slice(0, closeIdx + 2);
    return {
      type: 'strong',
      raw,
      text: inner,
      tokens: this.lexer.inlineTokens(inner),
    };
  },
};

/** Create an isolated Marked instance supporting CJK-punctuation-flanked `**bold**` without mutating global `marked`. */
export function createCjkMarked(options?: MarkedOptions): Marked {
  const instance = new Marked();
  if (options) instance.setOptions(options);
  instance.use({ extensions: [cjkStrongExtension] });
  return instance;
}
