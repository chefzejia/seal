import { xmlAttributes, xmlElements } from './xml.js';
import { visibleRunProperties } from './visible-surgery.js';
import { sealCopyRanges, sealRanges } from './seal-ranges.js';

function hasDirectYellowHighlight(rPrXml: string): boolean {
  if (!rPrXml || !rPrXml.includes('w:highlight')) return false;
  const elements = xmlElements(rPrXml);
  const root = elements.findIndex(el => el.name === 'w:rPr' && el.parent === null);
  if (root < 0) return false;
  return elements.some(
    el =>
      el.parent === root &&
      el.name === 'w:highlight' &&
      xmlAttributes(rPrXml, el).get('w:val') === 'yellow',
  );
}

export function auditSealPending(
  documentXml: string,
  names: readonly string[],
  mediaIds: ReadonlySet<string> = new Set(),
): Array<{ id: string; reason: string }> {
  let ranges: ReturnType<typeof sealRanges>;
  try {
    ranges = sealRanges(documentXml);
    sealCopyRanges(documentXml);
  }
  catch { return names.map(id => ({ id, reason: 'Seal 书签无效、缺失或交叉' })); }
  if (names.length === 0) return [];
  const rangeByName = new Map(ranges.map(item => [item.name, item]));
  let visibleProperties: string[] | undefined;
  const yellowCache = new Map<string, boolean>();
  const isYellow = (rPrXml: string): boolean => {
    let cached = yellowCache.get(rPrXml);
    if (cached === undefined) {
      cached = hasDirectYellowHighlight(rPrXml);
      yellowCache.set(rPrXml, cached);
    }
    return cached;
  };
  const issues: Array<{ id: string; reason: string }> = [];
  for (const id of names) {
    const range = rangeByName.get(id);
    if (!range) {
      issues.push({ id, reason: '待定范围缺失' });
      continue;
    }
    if (mediaIds.has(id) && !/<w:(?:drawing|pict|object)\b/.test(documentXml.slice(range.startXml, range.endXml))) {
      issues.push({ id, reason: '待定图片范围缺少图片对象' });
      continue;
    }
    if (range.text.trim().length === 0) {
      continue;
    }
    visibleProperties ??= visibleRunProperties(documentXml);
    for (let index = 0; index < range.text.length; index++) {
      const property = range.start + index < range.end ? visibleProperties[range.start + index] ?? '' : '';
      if (!/\s/u.test(range.text[index]) && !isYellow(property)) {
        issues.push({ id, reason: '待定范围内文字缺少黄色高亮' });
        break;
      }
    }
  }
  return issues;
}
