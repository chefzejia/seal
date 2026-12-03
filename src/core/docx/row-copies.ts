import { resolveAddress } from './addresses.js';
import { styleChain, wordStyles, xmlAttributes } from './outline.js';
import { editableText, replaceVisibleRange } from './visible-surgery.js';
import { assertXmlCharacters, escapeXml, extractFirstParagraphPr, extractFirstRunPr, injectHighlightYellow, parseRowCells, parseTableRows, setRunHighlight, xmlElements } from './xml.js';

/** Reuse an ordinary first paragraph; object-bearing paragraphs keep their own line. */
export function fillEmptyCellParagraph(xml: string, run: string): string {
  const elements = xmlElements(xml), root = elements.findIndex(element => element.name === 'w:tc');
  const first = elements.find(element => element.name === 'w:p' && element.parent === root);
  if (first) {
    const paragraph = xml.slice(first.start, first.end);
    const object = /<w:(?:drawing|pict|object|fldChar|fldSimple|sym|footnoteReference|endnoteReference)\b/.test(paragraph);
    if (object) return xml.slice(0, first.end) + `<w:p>${extractFirstParagraphPr(paragraph)}${run}</w:p>` + xml.slice(first.end);
    const filled = first.openEnd === first.end ? paragraph.replace(/\/>$/, `>${run}</w:p>`) : paragraph.slice(0, first.closeStart - first.start) + run + paragraph.slice(first.closeStart - first.start);
    return xml.slice(0, first.start) + filled + xml.slice(first.end);
  }
  const paragraph = `<w:p>${run}</w:p>`;
  if (/<\/w:tc>$/.test(xml)) return xml.replace(/<\/w:tc>$/, `${paragraph}</w:tc>`);
  if (/^<w:tc\b[^>]*\/>$/.test(xml)) return xml.replace(/\/>$/, `>${paragraph}</w:tc>`);
  throw new Error('无法写入单元格，请选择正文中的普通单元格');
}

export interface RowIdentities {
  drawing: number; anchor: number; usedDrawings: Set<number>; usedAnchors: Set<number>;
  names?: Set<string>; markers?: Set<number>;
  bookmarkNameMap?: Map<string, string>;
  copyReference?: (kind: 'comment' | 'footnote' | 'endnote', id: string, identities: RowIdentities) => string;
}

/** Reserve identities before copying a body row or a related story record. */
export function reserveCopiedIdentities(sourceXml: string, identities: RowIdentities): void {
  identities.names ??= new Set(); identities.markers ??= new Set();
  for (const match of sourceXml.matchAll(/\b(?:id|w:name|ObjectID|o:spid)\s*=\s*["']([^"']+)["']/g)) identities.names.add(match[1]);
  for (const match of sourceXml.matchAll(/\bw:id\s*=\s*["'](\d+)["']|<w:id\b[^>]*\bw:val\s*=\s*["'](\d+)["']/g)) identities.markers.add(Number(match[1] ?? match[2]));
  for (const match of sourceXml.matchAll(/<(?:wp:docPr|\w+:cNvPr)\b[^>]*\bid\s*=\s*["'](\d+)["']/g)) identities.usedDrawings.add(Number(match[1]));
  for (const match of sourceXml.matchAll(/\b(?:wp14:(?:anchorId|editId)|w14:(?:paraId|textId))\s*=\s*["']([0-9a-fA-F]{8})["']/g)) identities.usedAnchors.add(Number.parseInt(match[1], 16));
}

/** Keep local cross-references together while assigning fresh copy identities. */
export function remapCopiedIdentities(copy: string, identities: RowIdentities): string {
  const allocate = (kind: 'drawing' | 'anchor', used: Set<number>): number => {
    let value = identities[kind] % 0x100000000;
    while (used.has(value)) value = (value + 1) % 0x100000000;
    used.add(value);
    identities[kind] = value + 1;
    return value;
  };
  const freshName = (old: string): string => {
    let index = 1, name: string;
    do { name = `${old.slice(0, 24)}_Seal_${index++}`; } while (identities.names!.has(name));
    identities.names!.add(name); return name;
  };
  const markerIds = new Map<string, string>(), names = new Map<string, string>(), objects = new Map<string, string>();
  copy = copy.replace(/<w:(?:bookmark|commentRange|perm|moveFromRange|moveToRange|customXmlInsRange|customXmlDelRange|customXmlMoveFromRange|customXmlMoveToRange)(?:Start|End)\b[^>]*>|<w:(?:comment|footnote|endnote)Reference\b[^>]*>/g, tag => {
    const element = /^<([^\s/>]+)/.exec(tag)![1], kind = /comment/.test(element) ? 'comment' : /footnote/.test(element) ? 'footnote' : /endnote/.test(element) ? 'endnote' : element.replace(/(?:Start|End)$/, '');
    return tag.replace(/\bw:id\s*=\s*(["'])([^"']+)\1/, (_attribute, _quote: string, old: string) => {
      const key = `${kind}:${old}`;
      if (!markerIds.has(key)) {
        if (['comment', 'footnote', 'endnote'].includes(kind)) {
          if (!identities.copyReference) throw new Error('复制批注或脚注需要完整文档部件，请使用 editTextDocument');
          markerIds.set(key, identities.copyReference(kind as 'comment' | 'footnote' | 'endnote', old, identities));
        } else {
          let next = Math.max(0, ...identities.markers!) + 1;
          while (identities.markers!.has(next)) next++;
          identities.markers!.add(next); markerIds.set(key, String(next));
        }
      }
      return `w:id="${markerIds.get(key)}"`;
    }).replace(/\bw:name\s*=\s*(["'])([^"']+)\1/, (_attribute, _quote: string, old: string) => { const name = freshName(old); names.set(old, name); identities.bookmarkNameMap?.set(old, name); return `w:name="${name}"`; });
  });
  copy = copy.replace(/<v:(?:shape|shapetype)\b[^>]*>/g, tag => tag.replace(/\b(id|o:spid)\s*=\s*(["'])([^"']+)\2/g, (_attribute, key: string, _quote: string, old: string) => { const name = objects.get(old) ?? freshName(old); objects.set(old, name); return `${key}="${name}"`; }));
  copy = copy.replace(/\b(w:anchor|ShapeID|type)\s*=\s*(["'])([^"']+)\2/g, (attribute, key: string, _quote: string, old: string) => {
    const name = key === 'w:anchor' ? names.get(old) : objects.get(old.replace(/^#/, ''));
    return name ? `${key}="${old.startsWith('#') ? '#' : ''}${name}"` : attribute;
  });
  copy = copy.replace(/\bObjectID\s*=\s*(["'])([^"']+)\1/g, (_attribute, _quote: string, old: string) => `ObjectID="${freshName(old)}"`);
  copy = copy.replace(/<wp:docPr\b[^>]*>/g, tag => tag.replace(/\bid\s*=\s*(["'])\d+\1/, `id="${allocate('drawing', identities.usedDrawings)}"`));
  copy = copy.replace(/<\w+:cNvPr\b[^>]*>/g, tag => tag.replace(/\bid\s*=\s*(["'])\d+\1/, `id="${allocate('drawing', identities.usedDrawings)}"`));
  copy = copy.replace(/\b(?:wp14:(?:anchorId|editId)|w14:(?:paraId|textId))\s*=\s*(["'])[0-9a-fA-F]{8}\1/g, attribute => `${attribute.slice(0, attribute.indexOf('='))}="${allocate('anchor', identities.usedAnchors).toString(16).padStart(8, '0').toUpperCase()}"`);
  copy = copy.replace(/<w:id\b[^>]*>/g, tag => tag.replace(/\bw:val\s*=\s*(["'])(\d+)\1/, () => {
    const next = Math.max(0, ...identities.markers!) + 1;
    identities.markers!.add(next); return `w:val="${next}"`;
  }));
  return copy;
}

function hasRowTblHeader(rowXml: string): boolean {
  const elements = xmlElements(rowXml);
  const tr = elements.findIndex(el => el.name === 'w:tr' && el.parent === null);
  if (tr < 0) return false;
  const trPr = elements.findIndex(el => el.parent === tr && el.name === 'w:trPr');
  return trPr >= 0 && elements.some(el => el.parent === trPr && el.name === 'w:tblHeader');
}

function rowGridSpanSignature(cells: ReadonlyArray<{ xml: string }>): string {
  return cells
    .map(cell => {
      const m = /<w:gridSpan\b[^>]*\bw:val\s*=\s*["'](\d+)["']/.exec(cell.xml);
      return m ? m[1] : '1';
    })
    .join(',');
}

function isBoldTagOn(xml: string, start: number, openEnd: number): boolean {
  const val = /\bw:val\s*=\s*["']([^"']+)["']/.exec(xml.slice(start, openEnd))?.[1];
  return val === undefined || !/^(?:0|false|off)$/i.test(val);
}

function resolveStyleChainBold(stylesXml: string, styleId: string | undefined, type: 'paragraph' | 'character' | 'table'): boolean | undefined {
  if (!stylesXml || !styleId) return undefined;
  const parsed = wordStyles(stylesXml);
  let chain: ReturnType<typeof styleChain>;
  try {
    chain = styleChain(parsed, styleId, type);
  } catch {
    return undefined;
  }
  if (chain.length === 0) return undefined;
  const elements = xmlElements(stylesXml);
  const root = elements.findIndex(el => el.name === 'w:styles');
  const styleNodeById = new Map<string, number>();
  for (let i = 0; i < elements.length; i++) {
    const el = elements[i];
    if (el.parent === root && el.name === 'w:style') {
      const attrs = xmlAttributes(stylesXml, el);
      if ((attrs.get('w:type') ?? 'paragraph') === type) {
        const id = attrs.get('w:styleId');
        if (id) styleNodeById.set(id, i);
      }
    }
  }
  let bold: boolean | undefined;
  const defaults = elements.findIndex(el => el.parent === root && el.name === 'w:docDefaults');
  const defaultRPr = defaults >= 0 ? elements.findIndex(el => el.parent === elements.findIndex(d => d.parent === defaults && d.name === 'w:rPrDefault') && el.name === 'w:rPr') : -1;
  const inspectRPr = (rPrIdx: number) => {
    if (rPrIdx < 0) return;
    for (let i = 0; i < elements.length; i++) {
      const child = elements[i];
      if (child.parent === rPrIdx && (child.name === 'w:b' || child.name === 'w:bCs')) {
        bold = isBoldTagOn(stylesXml, child.start, child.openEnd);
      }
    }
  };
  inspectRPr(defaultRPr);
  for (const item of chain) {
    const nodeIdx = styleNodeById.get(item.id) ?? -1;
    if (nodeIdx < 0) continue;
    const rPrIdx = elements.findIndex(el => el.parent === nodeIdx && el.name === 'w:rPr');
    inspectRPr(rPrIdx);
  }
  return bold;
}

function injectNonBoldIntoRPr(rPrXml: string): string {
  const elements = xmlElements(rPrXml);
  const root = elements.findIndex(el => el.name === 'w:rPr' && el.parent === null);
  if (root < 0) return `<w:rPr><w:b w:val="0"/><w:bCs w:val="0"/></w:rPr>`;
  const rootEl = elements[root];
  if (rootEl.openEnd === rootEl.end) {
    return `${rPrXml.slice(0, rootEl.end - 2)}><w:b w:val="0"/><w:bCs w:val="0"/></w:rPr>`;
  }
  const innerElements = elements.filter(el => el.parent === root && el.name !== 'w:b' && el.name !== 'w:bCs');
  const firstAfterStyle = innerElements.find(el => el.name !== 'w:rStyle' && el.name !== 'w:rFonts');
  const kept = innerElements.map(el => ({
    el,
    xml: rPrXml.slice(el.start, el.end),
  }));
  const before = kept.filter(k => !firstAfterStyle || k.el.start < firstAfterStyle.start).map(k => k.xml).join('');
  const after = kept.filter(k => firstAfterStyle && k.el.start >= firstAfterStyle.start).map(k => k.xml).join('');
  return `<w:rPr>${before}<w:b w:val="0"/><w:bCs w:val="0"/>${after}</w:rPr>`;
}

function neutralizeParagraphInheritedBold(paragraphXml: string, stylesXml: string, tableBold: boolean): string {
  const elements = xmlElements(paragraphXml);
  const p = elements.findIndex(el => el.name === 'w:p' && el.parent === null);
  if (p < 0) return paragraphXml;
  const pPrIdx = elements.findIndex(el => el.parent === p && el.name === 'w:pPr');
  const pStyleIdx = pPrIdx >= 0 ? elements.findIndex(el => el.parent === pPrIdx && el.name === 'w:pStyle') : -1;
  const pStyleId = pStyleIdx >= 0 ? xmlAttributes(paragraphXml, elements[pStyleIdx]).get('w:val') : undefined;
  const pStyleBold = resolveStyleChainBold(stylesXml, pStyleId, 'paragraph') ?? (!stylesXml && !!pStyleId ? true : undefined);
  const effectiveParaBold = pStyleBold ?? tableBold;

  const edits: Array<{ start: number; end: number; xml: string }> = [];
  if (effectiveParaBold) {
    const pPrRPrIdx = pPrIdx >= 0 ? elements.findIndex(el => el.parent === pPrIdx && el.name === 'w:rPr') : -1;
    if (pPrRPrIdx >= 0) {
      const el = elements[pPrRPrIdx];
      edits.push({ start: el.start, end: el.end, xml: injectNonBoldIntoRPr(paragraphXml.slice(el.start, el.end)) });
    } else if (pPrIdx >= 0) {
      const pPrEl = elements[pPrIdx];
      if (pPrEl.openEnd === pPrEl.end) {
        edits.push({ start: pPrEl.start, end: pPrEl.end, xml: `${paragraphXml.slice(pPrEl.start, pPrEl.end - 2)}><w:rPr><w:b w:val="0"/><w:bCs w:val="0"/></w:rPr></w:pPr>` });
      } else {
        const anchorChild = elements.find(el => el.parent === pPrIdx && (el.name === 'w:sectPr' || el.name === 'w:pPrChange'));
        const pos = anchorChild ? anchorChild.start : pPrEl.closeStart;
        edits.push({ start: pos, end: pos, xml: '<w:rPr><w:b w:val="0"/><w:bCs w:val="0"/></w:rPr>' });
      }
    } else {
      const pEl = elements[p];
      if (pEl.openEnd !== pEl.end) {
        edits.push({ start: pEl.openEnd, end: pEl.openEnd, xml: '<w:pPr><w:rPr><w:b w:val="0"/><w:bCs w:val="0"/></w:rPr></w:pPr>' });
      }
    }
  }

  for (let i = 0; i < elements.length; i++) {
    const el = elements[i];
    if (el.name !== 'w:r') continue;
    const rPrIdx = elements.findIndex(child => child.parent === i && child.name === 'w:rPr');
    const rStyleIdx = rPrIdx >= 0 ? elements.findIndex(child => child.parent === rPrIdx && child.name === 'w:rStyle') : -1;
    const rStyleId = rStyleIdx >= 0 ? xmlAttributes(paragraphXml, elements[rStyleIdx]).get('w:val') : undefined;
    const rStyleBold = resolveStyleChainBold(stylesXml, rStyleId, 'character') ?? (!stylesXml && !!rStyleId ? true : undefined);
    const effectiveRunBold = rStyleBold ?? effectiveParaBold;
    if (!effectiveRunBold) continue;
    if (rPrIdx >= 0) {
      const rPrEl = elements[rPrIdx];
      edits.push({ start: rPrEl.start, end: rPrEl.end, xml: injectNonBoldIntoRPr(paragraphXml.slice(rPrEl.start, rPrEl.end)) });
    } else if (el.openEnd !== el.end) {
      edits.push({ start: el.openEnd, end: el.openEnd, xml: '<w:rPr><w:b w:val="0"/><w:bCs w:val="0"/></w:rPr>' });
    }
  }

  if (edits.length === 0) return paragraphXml;
  edits.sort((a, b) => b.start - a.start);
  return edits.reduce((acc, item) => acc.slice(0, item.start) + item.xml + acc.slice(item.end), paragraphXml);
}

function stripHeaderFormattingFromRow(rowXml: string, stylesXml = '', tableStyleId?: string): string {
  const elements = xmlElements(rowXml);
  const tr = elements.findIndex(el => el.name === 'w:tr' && el.parent === null);
  if (tr < 0) return rowXml;
  const removals: Array<{ start: number; end: number }> = [];

  const removeIfAllChildrenRemoved = (parentIdx: number, removedChildren: ReadonlySet<number>) => {
    const parent = elements[parentIdx];
    const direct = elements
      .map((el, idx) => ({ el, idx }))
      .filter(item => item.el.parent === parentIdx);
    if (direct.length > 0 && direct.every(item => removedChildren.has(item.idx))) {
      removals.push({ start: parent.start, end: parent.end });
      return true;
    }
    return false;
  };

  const trPr = elements.findIndex(el => el.parent === tr && el.name === 'w:trPr');
  if (trPr >= 0) {
    const headerFlags = elements
      .map((el, idx) => ({ el, idx }))
      .filter(item => item.el.parent === trPr && (item.el.name === 'w:tblHeader' || item.el.name === 'w:cnfStyle'));
    const removedSet = new Set(headerFlags.map(item => item.idx));
    if (headerFlags.length && !removeIfAllChildrenRemoved(trPr, removedSet)) {
      for (const item of headerFlags) removals.push({ start: item.el.start, end: item.el.end });
    }
  }

  for (let i = 0; i < elements.length; i++) {
    const el = elements[i];
    if (el.parent === tr && el.name === 'w:tc') {
      const tcPrIdx = elements.findIndex(child => child.parent === i && child.name === 'w:tcPr');
      if (tcPrIdx >= 0) {
        const strippedTcProps = elements
          .map((child, idx) => ({ child, idx }))
          .filter(item => item.child.parent === tcPrIdx && (item.child.name === 'w:shd' || item.child.name === 'w:cnfStyle'));
        const removedSet = new Set(strippedTcProps.map(item => item.idx));
        if (strippedTcProps.length && !removeIfAllChildrenRemoved(tcPrIdx, removedSet)) {
          for (const item of strippedTcProps) removals.push({ start: item.child.start, end: item.child.end });
        }
      }
    } else if (el.name === 'w:pPr') {
      const cnfNodes = elements
        .map((child, idx) => ({ child, idx }))
        .filter(item => item.child.parent === i && item.child.name === 'w:cnfStyle');
      const removedSet = new Set(cnfNodes.map(item => item.idx));
      if (cnfNodes.length && !removeIfAllChildrenRemoved(i, removedSet)) {
        for (const item of cnfNodes) removals.push({ start: item.child.start, end: item.child.end });
      }
    } else if (el.name === 'w:rPr' && (el.parent === null || elements[el.parent].name !== 'w:rPrChange')) {
      const bolds = elements
        .map((child, idx) => ({ child, idx }))
        .filter(item => item.child.parent === i && (item.child.name === 'w:b' || item.child.name === 'w:bCs') && isBoldTagOn(rowXml, item.child.start, item.child.openEnd));
      const removedSet = new Set(bolds.map(item => item.idx));
      if (bolds.length && !removeIfAllChildrenRemoved(i, removedSet)) {
        for (const item of bolds) removals.push({ start: item.child.start, end: item.child.end });
      }
    }
  }

  let stripped = rowXml;
  if (removals.length > 0) {
    removals.sort((a, b) => b.start - a.start);
    const collapsed: Array<{ start: number; end: number }> = [];
    for (const r of removals) {
      const prev = collapsed.at(-1);
      if (prev && r.end > prev.start) continue;
      collapsed.push(r);
    }
    stripped = collapsed.reduce((acc, r) => acc.slice(0, r.start) + acc.slice(r.end), rowXml);
  }

  const tableBold = resolveStyleChainBold(stylesXml, tableStyleId, 'table') ?? false;
  const postEls = xmlElements(stripped);
  const paraReplacements: Array<{ start: number; end: number; xml: string }> = [];
  for (const el of postEls) {
    if (el.name !== 'w:p' || el.parent === null || postEls[el.parent].name !== 'w:tc') continue;
    const updatedPara = neutralizeParagraphInheritedBold(stripped.slice(el.start, el.end), stylesXml, tableBold);
    if (updatedPara !== stripped.slice(el.start, el.end)) {
      paraReplacements.push({ start: el.start, end: el.end, xml: updatedPara });
    }
  }
  if (paraReplacements.length === 0) return stripped;
  paraReplacements.sort((a, b) => b.start - a.start);
  return paraReplacements.reduce((acc, item) => acc.slice(0, item.start) + item.xml + acc.slice(item.end), stripped);
}

function validateRowPairs(rowXml: string): void {
  const paired = /^(w:(?:bookmark|commentRange|perm|moveFromRange|moveToRange|customXmlInsRange|customXmlDelRange|customXmlMoveFromRange|customXmlMoveToRange))(Start|End)$/;
  const pairs = new Map<string, string[]>();
  for (const element of xmlElements(rowXml)) {
    const match = paired.exec(element.name), id = /\bw:id\s*=\s*["']([^"']+)["']/.exec(rowXml.slice(element.start, element.openEnd))?.[1];
    if (!match || id === undefined) continue;
    const key = `${match[1]}:${id}`, sides = pairs.get(key) ?? [];
    sides.push(match[2]); pairs.set(key, sides);
  }
  if ([...pairs.values()].some(sides => sides.length !== 2 || !sides.includes('Start') || !sides.includes('End'))) throw new Error('模板行含有跨行或损坏的成对标记，请选择包含完整标记范围的行');
}

/** Produce row copies while preserving table, row, cell and paragraph formatting. */
export function buildRowCopies(
  documentXml: string,
  address: string,
  values: readonly (readonly string[])[],
  yellow: boolean,
  identities: RowIdentities,
  cellHighlights?: ReadonlyArray<string | null | undefined>,
  mode: 'after' | 'replace' = 'after',
  stylesXml = '',
): string {
  const row = resolveAddress(documentXml, address);
  if (row.kind !== 'row') throw new Error('插入行需要表格行地址');
  if (!values.length || values.length > 1000) throw new Error('插入行数必须为 1 至 1000');
  validateRowPairs(row.xml);
  reserveCopiedIdentities(documentXml, identities);
  const originalCells = parseRowCells(row.xml);

  let templateRowXml = row.xml;
  if (mode === 'after' && hasRowTblHeader(row.xml)) {
    const tableAddress = address.replace(/\/r:\d+$/, '');
    const originalSpans = rowGridSpanSignature(originalCells);
    let borrowedBodyRow: string | undefined;
    let tableStyleId: string | undefined;
    try {
      const tableXml = resolveAddress(documentXml, tableAddress).xml;
      const tblEls = xmlElements(tableXml);
      const tblRoot = tblEls.findIndex(el => el.parent === null && el.name === 'w:tbl');
      const tblPr = tblRoot >= 0 ? tblEls.findIndex(el => el.parent === tblRoot && el.name === 'w:tblPr') : -1;
      const tblStyleEl = tblPr >= 0 ? tblEls.find(el => el.parent === tblPr && el.name === 'w:tblStyle') : undefined;
      tableStyleId = tblStyleEl ? xmlAttributes(tableXml, tblStyleEl).get('w:val') : undefined;
      const siblingRows = parseTableRows(tableXml);
      for (const candidate of siblingRows) {
        if (hasRowTblHeader(candidate.xml)) continue;
        if (candidate.cells.length !== originalCells.length) continue;
        if (rowGridSpanSignature(candidate.cells) !== originalSpans) continue;
        if (candidate.cells.some(c => /<w:(?:vMerge|drawing|pict|object|fldChar|fldSimple|commentRangeStart|commentRangeEnd|footnoteReference|endnoteReference)\b/.test(c.xml))) continue;
        try {
          validateRowPairs(candidate.xml);
        } catch {
          continue;
        }
        borrowedBodyRow = candidate.xml;
        break;
      }
    } catch {
      borrowedBodyRow = undefined;
    }
    templateRowXml = borrowedBodyRow ?? stripHeaderFormattingFromRow(row.xml, stylesXml, tableStyleId);
  }

  const cells = parseRowCells(templateRowXml);
  const output: string[] = [];
  for (const input of values) {
    if (!Array.isArray(input) || input.length !== cells.length || input.some(value => typeof value !== 'string')) throw new Error('每行数据必须与模板单元格数量一致');
    const replacements = cells.map((cell, index) => {
      const value: string = input[index];
      assertXmlCharacters(value);
      const overrideHighlight = cellHighlights?.[index];
      const text = editableText(cell.xml);
      let xml: string;
      if (text) {
        const highlightMode = yellow && !!value ? true : overrideHighlight !== undefined ? overrideHighlight : false;
        xml = replaceVisibleRange(cell.xml, 0, text.length, value, highlightMode);
      } else {
        let properties = extractFirstRunPr(cell.xml);
        if (yellow && value) properties = injectHighlightYellow(properties);
        else if (overrideHighlight !== undefined) properties = setRunHighlight(properties, overrideHighlight);
        const content = value.split(/\r?\n/).map((line, position) => `${position ? '<w:br/>' : ''}<w:t xml:space="preserve">${escapeXml(line)}</w:t>`).join('');
        xml = fillEmptyCellParagraph(cell.xml, `<w:r>${properties}${content}</w:r>`);
      }
      return { start: cell.startOffset, end: cell.endOffset, xml };
    }).sort((a, b) => b.start - a.start);
    let copy = replacements.reduce((result, item) => result.slice(0, item.start) + item.xml + result.slice(item.end), templateRowXml);
    const copiedElements = xmlElements(copy), sealIds = new Set(copiedElements.flatMap(element => {
      if (element.name !== 'w:bookmarkStart') return [];
      const open = copy.slice(element.start, element.openEnd), name = /\bw:name\s*=\s*["']([^"']+)["']/.exec(open)?.[1];
      const id = /\bw:id\s*=\s*["']([^"']+)["']/.exec(open)?.[1];
      return name?.startsWith('_Seal_') && id ? [id] : [];
    }));
    for (const marker of copiedElements.filter(element => {
      if (element.name !== 'w:bookmarkStart' && element.name !== 'w:bookmarkEnd') return false;
      const id = /\bw:id\s*=\s*["']([^"']+)["']/.exec(copy.slice(element.start, element.openEnd))?.[1];
      return id !== undefined && sealIds.has(id);
    }).reverse()) copy = copy.slice(0, marker.start) + copy.slice(marker.end);
    copy = remapCopiedIdentities(copy, identities);
    output.push(copy);
  }
  return output.join('');
}
