import { bodyViewNodes, isEmptyViewCell, viewBlankHints, type BodyViewNode } from './document-view.js';
import {
  childElementIndex,
  parseWordStyleIndex,
  resolveStyleChain,
  styleChain,
  styleResolvedHeadingLevel,
  wordStyles,
  type WordStyle,
  type WordStyles,
} from './styles.js';
import { paragraphText } from './visible-text.js';
import { parseDocumentBody, xmlAttributes, xmlElements } from './xml.js';

export interface OutlineSection { title: string; level: number; from: string; to: string; paragraphs: number; tables: number; hints: number; }
export { xmlAttributes } from './xml.js';
export { wordStyles, styleChain, type WordStyle, type WordStyles } from './styles.js';

export function headingStyles(stylesXml: string): Map<number, string> {
  const styles = wordStyles(stylesXml), byLevel = new Map<number, string>();
  for (const style of styles.styles.values()) {
    if (style.type !== 'paragraph') continue;
    const level = styleResolvedHeadingLevel(styleChain(styles, style.id, 'paragraph'));
    if (level && !byLevel.has(level)) byLevel.set(level, style.id);
  }
  return byLevel;
}

/** Return only template heading styles safe to reuse on generated headings (rejects underlined, centered H3+, or sub-10.5pt H1..H4 styles). */
export function usableHeadingStyles(stylesXml: string): Map<number, string> {
  const byLevel = new Map<number, string>();
  if (!stylesXml) return byLevel;
  const styleIndex = parseWordStyleIndex(stylesXml);
  const { elements, children } = styleIndex;
  const child = (parent: number, name: string) =>
    childElementIndex(elements, children, parent, name);
  const isFlagOn = (val: string | undefined) => val === undefined || !/^(?:0|false|off)$/i.test(val);

  for (const style of styleIndex.styles.values()) {
    if (style.type !== 'paragraph') continue;
    const chain = resolveStyleChain(styleIndex, style.id, 'paragraph', { onCycle: 'throw' });
    const level = styleResolvedHeadingLevel(chain);
    if (!level || byLevel.has(level)) continue;
    let jc: string | undefined;
    let underline = false;
    let strike = false;
    let dstrike = false;
    let vanish = false;
    let fontSizeHalfPt: number | undefined;
    const applyLayer = (pPr: number, rPr: number) => {
      const jcEl = child(pPr, 'w:jc');
      if (jcEl >= 0) jc = xmlAttributes(stylesXml, elements[jcEl]).get('w:val')?.toLowerCase();
      const uEl = child(rPr, 'w:u');
      if (uEl >= 0) {
        const val = xmlAttributes(stylesXml, elements[uEl]).get('w:val')?.toLowerCase();
        underline = val === undefined ? true : !['none', '0', 'false', 'off'].includes(val);
      }
      const strikeEl = child(rPr, 'w:strike');
      if (strikeEl >= 0) strike = isFlagOn(xmlAttributes(stylesXml, elements[strikeEl]).get('w:val'));
      const dstrikeEl = child(rPr, 'w:dstrike');
      if (dstrikeEl >= 0) dstrike = isFlagOn(xmlAttributes(stylesXml, elements[dstrikeEl]).get('w:val'));
      const vanishEl = child(rPr, 'w:vanish');
      if (vanishEl >= 0) vanish = isFlagOn(xmlAttributes(stylesXml, elements[vanishEl]).get('w:val'));
      const szEl = child(rPr, 'w:sz');
      const szCsEl = szEl >= 0 ? szEl : child(rPr, 'w:szCs');
      if (szCsEl >= 0) {
        const val = xmlAttributes(stylesXml, elements[szCsEl]).get('w:val');
        if (val && /^\d+$/.test(val)) fontSizeHalfPt = Number(val);
      }
    };
    applyLayer(styleIndex.defaultPPrIndex, styleIndex.defaultRPrIndex);
    for (const item of chain) {
      applyLayer(item.pPrIndex, item.rPrIndex);
    }
    if (underline || strike || dstrike || vanish) continue;
    if (level >= 3 && (jc === 'center' || jc === 'right')) continue;
    if (level <= 4 && fontSizeHalfPt !== undefined && fontSizeHalfPt < 21) continue;
    byLevel.set(level, style.id);
  }
  return byLevel;
}

export function outline(documentXml: string, stylesXml = ''): OutlineSection[] {
  const styles = wordStyles(stylesXml), nodes = bodyViewNodes(documentXml);
  const blocks = parseDocumentBody(documentXml).blocks.filter(block => block.kind === 'paragraph' || block.kind === 'table');
  const headings = blocks.flatMap((block, index) => {
    if (block.kind !== 'paragraph') return [];
    const elements = xmlElements(block.xml), p = elements.findIndex(element => element.name === 'w:p');
    const property = elements.findIndex(element => element.parent === p && element.name === 'w:pPr');
    const explicit = elements.find(element => element.parent === property && element.name === 'w:outlineLvl');
    const style = elements.find(element => element.parent === property && element.name === 'w:pStyle');
    const explicitLevel = explicit ? xmlAttributes(block.xml, explicit).get('w:val') : undefined;
    const styleId = style ? xmlAttributes(block.xml, style).get('w:val') : styles.defaultParagraph;
    let level: number;
    if (explicit) level = explicitLevel !== undefined && /^[0-8]$/.test(explicitLevel) ? Number(explicitLevel) + 1 : 0;
    else {
      level = styleResolvedHeadingLevel(styleChain(styles, styleId, 'paragraph'), styles.defaultOutline);
      if (!level && !styles.styles.has(styleId ?? '')) {
        const heading = /^(?:heading|标题)\s*([1-9])$/i.exec(styleId ?? '');
        if (heading) level = Number(heading[1]);
      }
    }
    return level ? [{ index, level, title: paragraphText(block.xml) }] : [];
  });
  const address = (index: number) => `${blocks[index].kind === 'paragraph' ? 'p' : 't'}:${blocks[index].index}`;
  const count = (selected: readonly BodyViewNode[]): { paragraphs: number; tables: number; hints: number } => {
    const counts = { paragraphs: 0, tables: 0, hints: 0 };
    for (const node of selected) {
      if (node.kind === 'paragraph') { counts.paragraphs++; counts.hints += viewBlankHints(node.address, paragraphText(node.xml), node.xml).length; }
      if (node.kind === 'table') counts.tables++;
      if (isEmptyViewCell(node)) counts.hints++;
      if (!node.continuation) {
        const child = count(node.children);
        counts.paragraphs += child.paragraphs; counts.tables += child.tables; counts.hints += child.hints;
      }
    }
    return counts;
  };
  const ends = headings.map(() => blocks.length - 1), open: number[] = [];
  for (const [index, heading] of headings.entries()) {
    while (open.length && headings[open[open.length - 1]].level >= heading.level) ends[open.pop()!] = heading.index - 1;
    open.push(index);
  }
  return headings.map((heading, index) => {
    const end = ends[index];
    return { title: heading.title, level: heading.level, from: address(heading.index), to: address(end), ...count(nodes.slice(heading.index, end + 1)) };
  });
}
