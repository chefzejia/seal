import { isCellEdgeBlock, resolveAddress, type AddressedElement, type AddressKind } from './addresses.js';
import { editableText, firstVisibleRunProperties, replaceVisibleRange, visibleOffsetBefore, visibleTextPositions, wrapVisibleRange, type VisibleTextToken } from './visible-surgery.js';
import { buildRowCopies, fillEmptyCellParagraph, reserveCopiedIdentities, type RowIdentities } from './row-copies.js';
import { isEmptyViewCell, viewBlankHints } from './document-view.js';
import { markdownBlocks } from './markdown.js';
import { xmlAttributes } from './outline.js';
import { assertXmlCharacters, elementChildren, escapeXml, extractFirstParagraphPr, extractFirstRunPr, injectHighlightYellow, injectPageBreakBefore, isMergedContinuation, parseDocumentBody, parseRowCells, parseTableRows, sanitizeInsertedBodyParagraphPr, setRunHighlight, xmlElements, type TopLevelBlock } from './xml.js';
import { rangeRelation, sealCopyRanges, sealRanges, type SealRange } from './seal-ranges.js';
import { captionedCellImage, imageParagraph, terminateCellBlocks, type ImageAlignment } from './image-insert.js';
import { layoutBox } from './layout.js';
import { applyInsertToc, findAdjacentTocField, validateInsertTocEdit, type InsertTocEdit, type TocHeading, type TocMaxLevel } from './toc.js';

export interface TextLocator { at: string; find?: string; blank?: number; }
export interface TextTarget { find: string; start: number; end: number; }

export function resolveCheckTarget(documentXml: string, at: string, option: string): TextTarget {
  if (!option) throw new Error('复选项名称不能为空');
  const text = editableText(resolveAddress(documentXml, at).xml), positions: number[] = [];
  for (let index = text.indexOf(option); index >= 0; index = text.indexOf(option, index + 1)) {
    let symbol = index - 1;
    while (symbol >= 0 && /\s/.test(text[symbol])) symbol--;
    if (symbol >= 0 && '□☐☑■√'.includes(text[symbol])) positions.push(symbol);
  }
  if (positions.length !== 1) throw new Error(`复选项不存在或不唯一：${option}`);
  const start = positions[0];
  return { find: text[start], start, end: start + 1 };
}

export function cellStyleSource(documentXml: string, at: string): string | undefined {
  const rowAddress = at.replace(/\/c:\d+$/, ''), row = resolveAddress(documentXml, rowAddress);
  const cells = parseRowCells(row.xml), cellIndex = Number(/\/c:(\d+)$/.exec(at)?.[1]);
  const sourceInRow = cells.map((cell, index) => ({ cell, index }))
    .filter(candidate => candidate.index !== cellIndex && editableText(candidate.cell.xml).length > 0)
    .sort((a, b) => Math.abs(a.index - cellIndex) - Math.abs(b.index - cellIndex))[0];
  if (sourceInRow) return `${rowAddress}/c:${sourceInRow.index}`;
  const tableAddress = rowAddress.replace(/\/r:\d+$/, ''), rowIndex = Number(/\/r:(\d+)$/.exec(rowAddress)?.[1]);
  const sourceInColumn = parseTableRows(resolveAddress(documentXml, tableAddress).xml)
    .map(candidate => ({ row: candidate.rowIndex, cell: candidate.cells[cellIndex] }))
    .filter(candidate => candidate.row !== rowIndex && candidate.cell && editableText(candidate.cell.xml))
    .sort((a, b) => Math.abs(a.row - rowIndex) - Math.abs(b.row - rowIndex))[0];
  return sourceInColumn ? `${tableAddress}/r:${sourceInColumn.row}/c:${cellIndex}` : undefined;
}

/** Resolve against the same current hint numbering as the public view. Offsets refer to editable source text. */
export function resolveTextTarget(documentXml: string, locator: TextLocator): TextTarget {
  const element = resolveAddress(documentXml, locator.at);
  if (!['paragraph', 'cell'].includes(element.kind)) throw new Error('文字定位需要段落或单元格地址；建议读取 blocks 并使用可编辑地址');
  const text = editableText(element.xml);
  const emptyCell = isEmptyViewCell({ ...element, kind: element.kind, address: locator.at, continuation: isMergedContinuation(element.xml), children: [] });
  const hints = element.kind === 'paragraph' ? viewBlankHints(locator.at, text, element.xml) : emptyCell ? viewBlankHints(locator.at, '', '', true) : [];
  const suggestion = `建议重新读取 ${locator.at}，选择唯一 find 或提示 blank；当前候选：${hints.slice(0, 8).map((hint, index) => `${index}:${JSON.stringify(hint.text.slice(0, 40))}`).join('、') || '无提示，可指定唯一原文'}`;
  if ((locator.find !== undefined) === (locator.blank !== undefined)) throw new Error(`find 与 blank 必须二择一；${suggestion}`);
  if (locator.blank !== undefined) {
    if (!Number.isSafeInteger(locator.blank) || locator.blank < 0 || !hints[locator.blank]) throw new Error(`提示序号无效；${suggestion}`);
    const hint = hints[locator.blank];
    return { find: text.slice(hint.start, hint.end), start: hint.start, end: hint.end };
  }
  if (typeof locator.find !== 'string' || !locator.find) throw new Error(`原文片段不能为空；${suggestion}`);
  assertXmlCharacters(locator.find);
  const start = text.indexOf(locator.find);
  if (start < 0 || text.indexOf(locator.find, start + 1) >= 0) throw new Error(`原文片段${start < 0 ? '不存在' : '不唯一'}；${suggestion}`);
  return { find: locator.find, start, end: start + locator.find.length };
}

function operationError(index: number, error: unknown): Error {
  return new Error(`操作 ${index + 1}：${error instanceof Error ? error.message : String(error)}；建议核对该操作的地址、原文或 blank 序号后重新提交整批`);
}

function paragraphHasSectionBreak(paragraphXml: string): boolean {
  const elements = xmlElements(paragraphXml);
  const root = elements.findIndex(el => el.name === 'w:p' && el.parent === null);
  if (root < 0) return false;
  const pPr = elements.findIndex(el => el.parent === root && el.name === 'w:pPr');
  return pPr >= 0 && elements.some(el => el.parent === pPr && el.name === 'w:sectPr');
}

function highlightRange(xml: string, start: number, end: number): string {
  const elements = xmlElements(xml), childrenByParent = elementChildren(elements);
  const runIndexByStart = new Map<number, number>();
  for (let index = 0; index < elements.length; index++) {
    if (elements[index].name === 'w:r') runIndexByStart.set(elements[index].start, index);
  }
  const affected = visibleTextPositions(xml).filter(token => token.start < end && token.end > start);
  const runGroups = new Map<number, VisibleTextToken[]>();
  for (const token of affected) {
    const group = runGroups.get(token.run.start) ?? [];
    group.push(token);
    runGroups.set(token.run.start, group);
  }
  const replacements: Array<{ start: number; end: number; value: string }> = [];
  for (const [runStart, tokens] of runGroups) {
    const runIndex = runIndexByStart.get(runStart) ?? -1;
    if (runIndex < 0) continue;
    const run = elements[runIndex], runOpen = xml.slice(run.start, run.openEnd), properties = extractFirstRunPr(xml.slice(run.start, run.end));
    const highlightedProperties = injectHighlightYellow(properties);
    const tokenByStart = new Map(tokens.map(token => [token.element.start, token]));
    const outputRuns: string[] = [];
    let pendingNodes: string[] = [], pendingYellow = false;
    const flush = () => {
      if (pendingNodes.length > 0) {
        outputRuns.push(`${runOpen}${pendingYellow ? highlightedProperties : properties}${pendingNodes.join('')}</w:r>`);
        pendingNodes = [];
      }
    };
    const pushNode = (nodeXml: string, yellow: boolean) => {
      if (pendingNodes.length > 0 && pendingYellow !== yellow) flush();
      pendingYellow = yellow;
      pendingNodes.push(nodeXml);
    };
    for (const childIndex of childrenByParent[runIndex]) {
      const child = elements[childIndex];
      if (child.name === 'w:rPr') continue;
      const token = tokenByStart.get(child.start);
      if (!token) {
        if (child.name !== 'w:t' || child.openEnd !== child.closeStart) pushNode(xml.slice(child.start, child.end), false);
        continue;
      }
      if (child.name !== 'w:t') {
        pushNode(xml.slice(child.start, child.end), true);
        continue;
      }
      const left = Math.max(0, start - token.start), right = Math.min(token.text.length, end - token.start);
      const before = token.text.slice(0, left), selected = token.text.slice(left, right), after = token.text.slice(right);
      if (before) pushNode(`<w:t xml:space="preserve">${escapeXml(before)}</w:t>`, false);
      if (selected) pushNode(`<w:t xml:space="preserve">${escapeXml(selected)}</w:t>`, true);
      if (after) pushNode(`<w:t xml:space="preserve">${escapeXml(after)}</w:t>`, false);
    }
    flush();
    replacements.push({ start: run.start, end: run.end, value: outputRuns.join('') });
  }
  replacements.sort((a, b) => a.start - b.start);
  const parts: string[] = [];
  let cursor = 0;
  for (const item of replacements) {
    parts.push(xml.slice(cursor, item.start), item.value);
    cursor = item.end;
  }
  parts.push(xml.slice(cursor));
  return parts.join('');
}

export type TextBatchEdit = (
  | ({ op: 'replace'; value: string; yellow?: boolean; nativeHighlight?: string | null } & TextLocator)
  | { op: 'set_cell'; at: string; value: string; yellow?: boolean; nativeHighlight?: string | null }
  | { op: 'check'; at: string; option: string; checked: boolean; yellow?: boolean }
  | ({ op: 'mark_pending'; span?: { start: number; end: number } } & TextLocator)
  | { op: 'mark_pending_media'; at: string }
  | { op: 'mark_fact'; at: string; span: { start: number; end: number }; seal: { name: string; id: number } }
  | { op: 'insert_rows'; at: string; mode: 'after' | 'replace'; rows: string[][]; yellow?: boolean; cellHighlights?: ReadonlyArray<string | null | undefined> }
  | { op: 'insert'; at: string; position: 'before' | 'after'; markdown: string; pageBreakBefore?: boolean; yellow?: boolean; compiledXml?: string; imageSeals?: Array<{ name: string; id: number } | undefined> }
  | { op: 'insert_prepared_image'; at: string; drawing: string; imageLabel?: string; captioned?: boolean; pending?: boolean; widthTwips: number; alignment?: ImageAlignment; replaceText?: string; position?: 'before' | 'after'; pageBreakBefore?: boolean; seal?: { name: string; id: number } }
  | { op: 'delete'; at: string; allowDeleteSectionBreak?: boolean }
  | InsertTocEdit) & { seal?: { name: string; id: number } };

const PROTECTED_INTERLEAVE_ELEMENTS = new Set([
  'w:drawing',
  'w:pict',
  'w:object',
  'w:fldChar',
  'w:fldSimple',
  'w:instrText',
]);

interface ResolvedImageReplaceTarget {
  xml: string;
  localStart: number;
  localEnd: number;
  matchStart: number;
  matchEnd: number;
  isLastCellBlock: boolean;
  nextSiblingIsTable: boolean;
}

function cellBlockNeighbors(
  cellXml: string,
  targetBlockStartRel: number,
): { isLastCellBlock: boolean; nextSiblingIsTable: boolean } {
  const cellEls = xmlElements(cellXml);
  const cellRoot = cellEls.findIndex(el => el.parent === null && el.name === 'w:tc');
  const directBlocks = cellEls.filter(
    el => el.parent === cellRoot && ['w:p', 'w:tbl', 'w:sdt', 'w:customXml'].includes(el.name),
  );
  const idx = directBlocks.findIndex(el => el.start === targetBlockStartRel);
  if (idx < 0) return { isLastCellBlock: false, nextSiblingIsTable: false };
  return {
    isLastCellBlock: idx === directBlocks.length - 1,
    nextSiblingIsTable: directBlocks[idx + 1]?.name === 'w:tbl',
  };
}

function resolveImageReplaceTarget(
  documentXml: string,
  element: AddressedElement,
  at: string,
  replaceText: string,
  ranges: readonly SealRange[],
): ResolvedImageReplaceTarget {
  if (typeof replaceText !== 'string' || !replaceText) {
    throw new Error('replaceText 不能为空字符串');
  }
  assertXmlCharacters(replaceText);
  if (element.kind !== 'paragraph' && element.kind !== 'cell') {
    throw new Error('replaceText 仅支持段落或单元格地址');
  }

  let matched: (ResolvedImageReplaceTarget & { absStart: number }) | undefined;
  if (element.kind === 'paragraph') {
    const pText = editableText(element.xml);
    const matchStart = pText.indexOf(replaceText);
    if (matchStart < 0 || pText.indexOf(replaceText, matchStart + 1) >= 0) {
      throw new Error(`replaceText 在目标段落中${matchStart < 0 ? '不存在' : '不唯一'}：${at}`);
    }
    const cellPrefix = /^(.*\/c:\d+)\/p:\d+$/.exec(at)?.[1];
    const neighbors = cellPrefix
      ? (() => {
          const parentCell = resolveAddress(documentXml, cellPrefix);
          return cellBlockNeighbors(parentCell.xml, element.start - parentCell.start);
        })()
      : { isLastCellBlock: false, nextSiblingIsTable: false };
    matched = {
      xml: element.xml,
      localStart: 0,
      localEnd: element.xml.length,
      absStart: element.start,
      matchStart,
      matchEnd: matchStart + replaceText.length,
      ...neighbors,
    };
  } else {
    const cellEls = xmlElements(element.xml);
    const cellRoot = cellEls.findIndex(el => el.parent === null && el.name === 'w:tc');
    const directBlocks = cellEls.filter(
      el => el.parent === cellRoot && ['w:p', 'w:tbl', 'w:sdt', 'w:customXml'].includes(el.name),
    );
    const hits: Array<ResolvedImageReplaceTarget & { absStart: number }> = [];
    for (let idx = 0; idx < directBlocks.length; idx++) {
      const block = directBlocks[idx];
      if (block.name !== 'w:p') continue;
      const pXml = element.xml.slice(block.start, block.end);
      const pText = editableText(pXml);
      const matchStart = pText.indexOf(replaceText);
      if (matchStart < 0) continue;
      if (pText.indexOf(replaceText, matchStart + 1) >= 0) {
        throw new Error(`replaceText 在目标单元格中不唯一，请改传具体段落地址或更完整的替换片段：${at}`);
      }
      hits.push({
        xml: pXml,
        localStart: block.start,
        localEnd: block.end,
        absStart: element.start + block.start,
        matchStart,
        matchEnd: matchStart + replaceText.length,
        isLastCellBlock: idx === directBlocks.length - 1,
        nextSiblingIsTable: directBlocks[idx + 1]?.name === 'w:tbl',
      });
    }
    if (hits.length === 0) {
      throw new Error(`replaceText 在目标单元格的单个段落中不存在；不支持跨段落或嵌套表替换，请定位到具体段落或单元格：${at}`);
    }
    if (hits.length > 1) {
      throw new Error(`replaceText 在目标单元格中不唯一，请改传具体段落地址或更完整的替换片段：${at}`);
    }
    matched = hits[0];
  }

  const tokens = visibleTextPositions(matched.xml);
  const affected = tokens.filter(token => token.start < matched.matchEnd && token.end > matched.matchStart);
  if (!affected.length) throw new Error('replaceText 未命中有效可见文字范围');
  const spanStart = affected[0].element.start;
  const spanEnd = affected[affected.length - 1].element.end;
  const affectedTokenStarts = new Set(affected.map(token => token.element.start));
  const pEls = xmlElements(matched.xml);
  let fldDepth = 0;
  for (const el of pEls) {
    if (el.name === 'w:fldChar') {
      const fldType = xmlAttributes(matched.xml, el).get('w:fldCharType');
      if (fldType === 'begin') fldDepth++;
      else if (fldType === 'end') fldDepth = Math.max(0, fldDepth - 1);
    }
    if (el.start >= spanStart && el.start < spanEnd && PROTECTED_INTERLEAVE_ELEMENTS.has(el.name)) {
      throw new Error('replaceText 范围与段落内已有图片、对象或域交错，不能直接替换');
    }
    if (affectedTokenStarts.has(el.start)) {
      if (fldDepth > 0) {
        throw new Error('replaceText 命中了 Word 域内部文字，不能直接替换');
      }
      let parent = el.parent;
      while (parent !== null) {
        if (pEls[parent].name === 'w:fldSimple') {
          throw new Error('replaceText 命中了 Word 域内部文字，不能直接替换');
        }
        parent = pEls[parent].parent;
      }
    }
  }

  const absOffset = visibleOffsetBefore(documentXml, matched.absStart);
  const visStart = absOffset + matched.matchStart;
  const visEnd = absOffset + matched.matchEnd;
  for (const range of ranges) {
    if (rangeRelation(range, visStart, visEnd) !== 'disjoint') {
      throw new Error('replaceText 命中了已有 Seal 范围，不能直接替换为图片；请先清空或调整该范围后再插图');
    }
  }

  return {
    xml: matched.xml,
    localStart: matched.localStart,
    localEnd: matched.localEnd,
    matchStart: matched.matchStart,
    matchEnd: matched.matchEnd,
    isLastCellBlock: matched.isLastCellBlock,
    nextSiblingIsTable: matched.nextSiblingIsTable,
  };
}

export interface AppliedTocEffect {
  originalAt: string;
  mappedAnchorBeforeToc: string;
  position: 'before' | 'after';
  insertAtParagraphIndex: number;
  paragraphsBeforeReplaceRange: number;
  oldRangeParagraphCount: number;
  newRangeParagraphCount: number;
  removedParagraphs: number;
  insertedParagraphs: number;
  insertedAddresses: string[];
  entries: TocHeading[];
  anchorTitle?: string;
}

export interface TextBatchResult {
  xml: string;
  tocEffects: AppliedTocEffect[];
  nonTocInsertedAddresses: Map<number, string[]>;
}

interface Planned {
  kind: AddressKind;
  start: number;
  end: number;
  xml: string;
  edit: Exclude<TextBatchEdit, { op: 'check' | 'insert_toc' }>;
  index: number;
  textStart: number;
  textEnd: number;
}

/** A low-level XML operation; callers must validate the resulting complete package before saving. */
export function applyTextBatch(
  documentXml: string,
  edits: readonly TextBatchEdit[],
  options: { headingStyles?: ReadonlyMap<number, string>; copyReference?: RowIdentities['copyReference']; pendingFacts?: ReadonlySet<string>; stylesXml?: string; tocPlaceholderPage?: string } = {},
): string {
  return applyTextBatchWithMeta(documentXml, edits, options).xml;
}

/** Apply a batch and return both resulting XML and metadata for any insert_toc operations. */
export function applyTextBatchWithMeta(
  documentXml: string,
  edits: readonly TextBatchEdit[],
  options: { headingStyles?: ReadonlyMap<number, string>; copyReference?: RowIdentities['copyReference']; pendingFacts?: ReadonlySet<string>; stylesXml?: string; tocPlaceholderPage?: string } = {},
): TextBatchResult {
  const ranges = sealRanges(documentXml), removed = new Set<string>();
  const nonTocPlanned: Planned[] = [];
  const tocEdits: Array<{ index: number; edit: { op: 'insert_toc'; at: string; position: 'before' | 'after'; maxLevel?: TocMaxLevel } }> = [];
  const deletedAddresses = new Set<string>();
  const imageReplaceTargets = new Map<number, ResolvedImageReplaceTarget>();

  for (const [index, requested] of edits.entries()) {
    try {
      if (requested.op === 'insert_toc') {
        const validated = validateInsertTocEdit(documentXml, requested);
        tocEdits.push({ index, edit: { op: 'insert_toc', ...validated } });
        continue;
      }
      const element = resolveAddress(documentXml, requested.at);
      let edit: Exclude<TextBatchEdit, { op: 'check' | 'insert_toc' }>;
      if (requested.op === 'delete') {
        if (!['paragraph', 'table', 'row'].includes(element.kind)) throw new Error(`不能删除该位置：${requested.at}`);
        if (requested.allowDeleteSectionBreak !== undefined && typeof requested.allowDeleteSectionBreak !== 'boolean') {
          throw new Error('allowDeleteSectionBreak 必须为布尔值');
        }
        if (element.kind === 'paragraph' && paragraphHasSectionBreak(element.xml) && !requested.allowDeleteSectionBreak) {
          throw new Error(`段落 ${requested.at} 承载了分节符（w:sectPr），直接删除会破坏本节版式与页眉页脚；若仅需清空文字请改用 replace，若确认删除整节分节请显式指定 allowDeleteSectionBreak: true`);
        }
        deletedAddresses.add(requested.at);
        nonTocPlanned.push({ ...element, index, edit: requested, textStart: 0, textEnd: 0 });
        continue;
      }
      if (requested.op === 'insert_rows') {
        if (element.kind !== 'row' || !['after', 'replace'].includes(requested.mode)) throw new Error('插入行位置或模式无效');
        nonTocPlanned.push({ ...element, index, edit: requested, textStart: 0, textEnd: 0 });
        continue;
      }
      if (requested.op === 'insert') {
        if (!['paragraph', 'table'].includes(element.kind) || !['before', 'after'].includes(requested.position)) throw new Error('插入位置无效');
        if (requested.pageBreakBefore !== undefined && typeof requested.pageBreakBefore !== 'boolean') {
          throw new Error('pageBreakBefore 必须为布尔值');
        }
        assertXmlCharacters(requested.markdown);
        nonTocPlanned.push({ ...element, index, edit: requested, textStart: 0, textEnd: 0 });
        continue;
      }
      if (requested.op === 'insert_prepared_image') {
        if (!['paragraph', 'table', 'cell'].includes(element.kind)) throw new Error('图片位置无效');
        if (requested.alignment !== undefined && !['left', 'center', 'right'].includes(requested.alignment)) {
          throw new Error('图片对齐方式必须为 left、center 或 right');
        }
        if (requested.position !== undefined && !['before', 'after'].includes(requested.position)) {
          throw new Error('图片插入位置必须为 before 或 after');
        }
        if (requested.pageBreakBefore !== undefined && typeof requested.pageBreakBefore !== 'boolean') {
          throw new Error('pageBreakBefore 必须为布尔值');
        }
        if ((requested.position === 'before' || requested.pageBreakBefore) && (element.kind === 'cell' || requested.replaceText !== undefined)) {
          throw new Error('单元格内嵌图或使用 replaceText 时不支持 position: "before" 或 pageBreakBefore');
        }
        let replaceTarget: ResolvedImageReplaceTarget | undefined;
        if (requested.replaceText !== undefined) {
          replaceTarget = resolveImageReplaceTarget(documentXml, element, requested.at, requested.replaceText, ranges);
          imageReplaceTargets.set(index, replaceTarget);
        } else if (element.kind === 'cell' && editableText(element.xml)) {
          throw new Error('图片目标单元格已有文字；如需替换单元格中的占位提示文字，请传入精确的 replaceText 参数（或改传空单元格/具体段落地址）');
        }
        const insertBoundaryXml = replaceTarget
          ? element.start + replaceTarget.localEnd
          : element.kind === 'cell' && element.xml.endsWith('</w:tc>')
            ? element.end - '</w:tc>'.length
            : requested.position === 'before'
              ? element.start
              : element.end;
        if (ranges.some(range => range.startXml < insertBoundaryXml && insertBoundaryXml < range.endXml)) {
          throw new Error('图片不能插入已有 Seal 范围内部；请插到该范围的首段之前或末段之后');
        }
        nonTocPlanned.push({ ...element, index, edit: requested, textStart: 0, textEnd: 0 });
        continue;
      }
      if (requested.op === 'check') {
        const { start: position, find } = resolveCheckTarget(documentXml, requested.at, requested.option);
        const checkEdit = { op: 'replace' as const, at: requested.at, find, value: requested.checked ? '☑' : '□', yellow: requested.yellow, seal: requested.seal };
        nonTocPlanned.push({ ...element, index, edit: checkEdit, textStart: position, textEnd: position + 1 });
        continue;
      }
      if (requested.op === 'mark_pending_media') {
        if (element.kind !== 'paragraph') throw new Error(`待定图片位置必须是段落：${requested.at}`);
        if (!/<w:(?:drawing|pict|object)\b/.test(element.xml)) throw new Error(`段落内不包含可待定的图片对象：${requested.at}`);
        if (!requested.seal) throw new Error('待定图片范围缺少 Seal 书签');
        nonTocPlanned.push({ ...element, index, edit: requested, textStart: 0, textEnd: 0 });
        continue;
      }
      edit = requested;
      if (edit.op !== 'mark_pending' && edit.op !== 'mark_fact') assertXmlCharacters(edit.value);
      if (edit.op === 'set_cell') {
        if (element.kind !== 'cell') throw new Error(`set_cell 需要单元格地址：${edit.at}`);
        if (editableText(element.xml).length) throw new Error(`单元格已有文字，请改用 replace(at, find/blank, value)：${edit.at}`);
        nonTocPlanned.push({ ...element, index, edit, textStart: 0, textEnd: 0 });
        continue;
      }
      if (element.kind !== 'paragraph' && element.kind !== 'cell') throw new Error(`replace 需要段落或单元格地址：${edit.at}`);
      const target = (edit.op === 'mark_pending' && edit.span || edit.op === 'mark_fact') ? (() => {
        const text = editableText(element.xml), span = edit.op === 'mark_fact' ? edit.span : edit.span!;
        const { start, end } = span;
        if (!Number.isSafeInteger(start) || !Number.isSafeInteger(end) || start < 0 || end <= start || end > text.length) throw new Error('待定范围无效');
        return { start, end, find: text.slice(start, end) };
      })() : resolveTextTarget(documentXml, edit);
      if (target.start === target.end) {
        if (edit.op === 'mark_pending' || edit.op === 'mark_fact') throw new Error('空提示没有可标记文字，请改用 set_cell(at, value, pending) 或在 mark_pending 中传入非空 value');
        nonTocPlanned.push({ ...element, index, edit: { op: 'set_cell', at: edit.at, value: edit.value, yellow: edit.yellow, nativeHighlight: edit.nativeHighlight, seal: edit.seal }, textStart: 0, textEnd: 0 });
        continue;
      }
      nonTocPlanned.push({ ...element, index, edit, textStart: target.start, textEnd: target.end });
    } catch (error) { throw operationError(index, error); }
  }
  for (const toc of tocEdits) {
    if (deletedAddresses.has(toc.edit.at)) {
      throw operationError(toc.index, new Error(`不能在删除锚点 ${toc.edit.at} 的同一批次中执行 insert_toc`));
    }
    if (nonTocPlanned.length > 0) {
      const oldField = findAdjacentTocField(
        documentXml,
        options.stylesXml ?? '',
        toc.edit.at,
        toc.edit.position,
        toc.edit.maxLevel ?? 6,
      );
      if (oldField) {
        const bodyBlocks = parseDocumentBody(documentXml).blocks;
        const startP = bodyBlocks[oldField.startBlockIdx]?.index ?? -1;
        const endP = bodyBlocks[oldField.endBlockIdx]?.index ?? -1;
        if (startP >= 0 && endP >= startP) {
          for (const item of nonTocPlanned) {
            const pMatch = /^p:(\d+)$/.exec(item.edit.at);
            if (!pMatch) continue;
            const pNum = Number(pMatch[1]);
            const inside =
              item.edit.op === 'insert'
                ? (pNum > startP && pNum < endP) ||
                  (startP < endP && pNum === startP && item.edit.position === 'after') ||
                  (startP < endP && pNum === endP && item.edit.position === 'before')
                : item.edit.op === 'insert_prepared_image'
                  ? pNum >= startP && pNum < endP
                  : pNum >= startP && pNum <= endP;
            if (inside) {
              throw operationError(
                item.index,
                new Error('同一批次中的编辑落入待替换旧目录区间，请拆分批次后再刷新目录'),
              );
            }
          }
        }
      }
    }
  }
  for (const item of nonTocPlanned) {
    const structural = item.edit.op === 'delete' || item.edit.op === 'insert_rows' && item.edit.mode === 'replace';
    if (structural) {
      for (const range of ranges) {
        const starts = item.start <= range.startXml && range.startXml < item.end;
        const ends = item.start < range.endXml && range.endXml <= item.end;
        if (starts && ends) removed.add(range.bookmarkId);
        else if (starts !== ends) throw operationError(item.index, new Error('编辑与 Seal 范围部分交叉；请整体替换该范围或只改范围内部'));
      }
    } else if (item.edit.op === 'replace' || item.edit.op === 'mark_pending' || item.edit.op === 'mark_fact') {
      const offset = visibleOffsetBefore(documentXml, item.start), start = offset + item.textStart, end = offset + item.textEnd;
      for (const range of ranges) {
        const relation = rangeRelation(range, start, end);
        if (relation === 'partial') throw operationError(item.index, new Error('编辑与 Seal 范围部分交叉；请整体替换该范围或只改范围内部'));
        if (relation === 'cover') removed.add(range.bookmarkId);
      }
    }
  }
  const groups = new Map<string, Planned[]>();
  const identities: RowIdentities = {
    drawing: 1,
    anchor: 1,
    usedDrawings: new Set<number>(),
    usedAnchors: new Set<number>(),
    names: new Set<string>(),
    markers: new Set<number>(),
    copyReference: options.copyReference,
  };
  reserveCopiedIdentities(documentXml, identities);
  for (const edit of edits) {
    if (edit.op === 'insert_prepared_image') {
      reserveCopiedIdentities(edit.drawing, identities);
    } else if (edit.op === 'insert' && edit.compiledXml) {
      reserveCopiedIdentities(edit.compiledXml, identities);
    }
    if ('seal' in edit && edit.seal) {
      identities.markers!.add(edit.seal.id);
      identities.names!.add(edit.seal.name);
    }
  }
  identities.drawing = Math.max(0, ...identities.usedDrawings) + 1;
  identities.anchor = Math.max(0, ...identities.usedAnchors) + 1;
  for (const item of nonTocPlanned) {
    const key = `${item.start}:${item.end}`;
    const group = groups.get(key) ?? [];
    group.push(item);
    groups.set(key, group);
  }
  const insertedBlocksByIndex = new Map<number, TopLevelBlock[]>();
  const singleInPlaceOps = new Set(['set_cell', 'insert_rows', 'insert_prepared_image', 'mark_pending_media']);
  const buildPreparedImageParagraph = (
    item: Planned,
    allowTerminalCellBreak: boolean,
  ): string => {
    if (item.edit.op !== 'insert_prepared_image') throw new Error('内部图片插入操作无效');
    const atomic = !!item.edit.imageLabel || item.edit.captioned;
    const alignment = item.edit.alignment ?? 'left';
    const picture = imageParagraph(item.edit.drawing, item.edit.imageLabel, item.edit.pending, item.edit.seal, atomic, alignment);
    let paragraph = atomic && item.edit.at.includes('/c:') ? captionedCellImage(picture, item.edit.widthTwips) : picture;
    if (item.edit.pageBreakBefore) paragraph = injectPageBreakBefore(paragraph);
    if (allowTerminalCellBreak && atomic && (item.kind === 'cell' || isCellEdgeBlock(documentXml, item.edit.at, 'last'))) {
      paragraph = terminateCellBlocks(paragraph);
    }
    return paragraph;
  };
  const replacements = [...groups.values()].map(group => {
    const first = group[0];
    const beforeInserts: Planned[] = [];
    const afterInserts: Planned[] = [];
    const cellAppendImages: Planned[] = [];
    const inPlace: Planned[] = [];
    for (const item of group) {
      if (item.edit.op === 'insert') {
        if (item.edit.position === 'before') beforeInserts.push(item);
        else afterInserts.push(item);
      } else if (item.edit.op === 'insert_prepared_image' && !imageReplaceTargets.has(item.index)) {
        if (item.kind === 'cell') cellAppendImages.push(item);
        else if (item.edit.position === 'before') beforeInserts.push(item);
        else afterInserts.push(item);
      } else {
        inPlace.push(item);
      }
    }
    const hasDelete = inPlace.some(item => item.edit.op === 'delete');
    const hasInsertRows = inPlace.some(item => item.edit.op === 'insert_rows');
    if (
      (hasDelete && group.length > 1) ||
      (inPlace.length > 1 && inPlace.some(item => singleInPlaceOps.has(item.edit.op))) ||
      (cellAppendImages.length > 0 && inPlace.length > 0) ||
      (hasInsertRows && (beforeInserts.length > 0 || afterInserts.length > 0))
    ) {
      throw operationError(first.index, new Error('同一编辑区域不能重复设置、复制、插入或删除'));
    }
    const ordered = [...inPlace].sort((a, b) => b.textStart - a.textStart);
    for (let i = 1; i < ordered.length; i++) {
      if (ordered[i].textEnd > ordered[i - 1].textStart) throw operationError(ordered[i].index, new Error('同一批次中的文本范围重叠'));
    }
    let xml = first.xml;
    for (const item of ordered) {
      try {
        if (item.edit.op === 'delete') {
          xml = '';
        } else if (item.edit.op === 'insert_prepared_image') {
          const replaceTarget = imageReplaceTargets.get(item.index)!;
          const atomic = !!item.edit.imageLabel || item.edit.captioned;
          const alignment = item.edit.alignment ?? 'left';
          const picture = imageParagraph(item.edit.drawing, item.edit.imageLabel, item.edit.pending, item.edit.seal, atomic, alignment);
          let paragraph = atomic && item.edit.at.includes('/c:') ? captionedCellImage(picture, item.edit.widthTwips) : picture;
          const updatedPara = replaceVisibleRange(
            replaceTarget.xml,
            replaceTarget.matchStart,
            replaceTarget.matchEnd,
            '',
            false,
            '',
            new Set(ranges.map(range => range.bookmarkId)),
          );
          const needCellTerminator =
            item.kind === 'cell'
              ? replaceTarget.isLastCellBlock || replaceTarget.nextSiblingIsTable
              : isCellEdgeBlock(documentXml, item.edit.at, 'last') || replaceTarget.nextSiblingIsTable;
          if (atomic && needCellTerminator) paragraph = terminateCellBlocks(paragraph);
          if (item.kind === 'paragraph') {
            insertedBlocksByIndex.set(item.index, parseDocumentBody(`<w:document><w:body>${paragraph}</w:body></w:document>`).blocks);
            xml = updatedPara + paragraph;
          } else {
            xml = xml.slice(0, replaceTarget.localStart) + updatedPara + paragraph + xml.slice(replaceTarget.localEnd);
          }
        } else if (item.edit.op === 'insert_rows') {
          const copies = buildRowCopies(documentXml, item.edit.at, item.edit.rows, !!item.edit.yellow, identities, item.edit.cellHighlights, item.edit.mode, options.stylesXml);
          xml = item.edit.mode === 'after' ? xml + copies : copies;
        } else if (item.edit.op === 'replace') {
          xml = replaceVisibleRange(xml, item.textStart, item.textEnd, item.edit.value, item.edit.yellow, '', new Set(ranges.map(range => range.bookmarkId)));
          if (item.edit.seal && item.edit.value) xml = wrapVisibleRange(xml, item.textStart, item.textStart + item.edit.value.replace(/\r\n/g, '\n').length, item.edit.seal.name, item.edit.seal.id);
        } else if (item.edit.op === 'mark_pending') {
          xml = highlightRange(xml, item.textStart, item.textEnd);
          if (item.edit.seal) xml = wrapVisibleRange(xml, item.textStart, item.textEnd, item.edit.seal.name, item.edit.seal.id);
        } else if (item.edit.op === 'mark_pending_media') {
          const pElements = xmlElements(xml);
          const pIdx = pElements.findIndex(el => el.name === 'w:p' && el.parent === null);
          if (pIdx < 0) throw new Error('待定图片段落无效');
          const pEl = pElements[pIdx];
          const pPrEl = pElements.find(el => el.parent === pIdx && el.name === 'w:pPr');
          const contentStart = pPrEl ? pPrEl.end : pEl.openEnd;
          const seal = item.edit.seal!;
          xml = `${xml.slice(0, contentStart)}<w:bookmarkStart w:id="${seal.id}" w:name="${escapeXml(seal.name)}"/>${xml.slice(contentStart, pEl.closeStart)}<w:bookmarkEnd w:id="${seal.id}"/>${xml.slice(pEl.closeStart)}`;
        } else if (item.edit.op === 'mark_fact') {
          xml = wrapVisibleRange(xml, item.textStart, item.textEnd, item.edit.seal.name, item.edit.seal.id);
        } else if (item.edit.op === 'set_cell') {
          const source = cellStyleSource(documentXml, item.edit.at);
          let properties = source ? firstVisibleRunProperties(resolveAddress(documentXml, source).xml) : '';
          if (item.edit.yellow) properties = injectHighlightYellow(properties);
          else if (item.edit.nativeHighlight !== undefined) properties = setRunHighlight(properties, item.edit.nativeHighlight);
          const text = item.edit.value.split(/\r?\n/).map((line, index) => `${index ? '<w:br/>' : ''}<w:t xml:space="preserve">${escapeXml(line)}</w:t>`).join('');
          xml = fillEmptyCellParagraph(xml, `<w:r>${properties}${text}</w:r>`);
          if (item.edit.seal && item.edit.value) xml = wrapVisibleRange(xml, 0, item.edit.value.replace(/\r\n/g, '\n').length, item.edit.seal.name, item.edit.seal.id);
        }
      } catch (error) { throw operationError(item.index, error); }
    }
    if (cellAppendImages.length > 0) {
      let appended = '';
      for (const [k, item] of cellAppendImages.entries()) {
        try {
          appended += buildPreparedImageParagraph(item, k === cellAppendImages.length - 1);
        } catch (error) { throw operationError(item.index, error); }
      }
      if (/<\/w:tc>$/.test(xml)) xml = xml.replace(/<\/w:tc>$/, `${appended}</w:tc>`);
      else if (/^<w:tc\b[^>]*\/>$/.test(xml)) xml = xml.replace(/\/>$/, `>${appended}</w:tc>`);
      else throw operationError(cellAppendImages[0].index, new Error('无法插入图片到该单元格'));
    }
    const buildInsertionChunk = (items: Planned[], dir: 'before' | 'after') => {
      let chunk = '';
      for (const [k, item] of items.entries()) {
        try {
          if (item.edit.op === 'insert') {
            const point = item.edit.position === 'before' ? item.start : item.end;
            let content = item.edit.compiledXml ?? markdownBlocks(item.edit.markdown, { paragraphProperties: sanitizeInsertedBodyParagraphPr(extractFirstParagraphPr(first.xml)), headingStyles: options.headingStyles, yellow: item.edit.yellow, widthTwips: layoutBox(documentXml, point).width / 635 }).xml;
            if (!item.edit.compiledXml && item.edit.pageBreakBefore) content = injectPageBreakBefore(content);
            insertedBlocksByIndex.set(item.index, parseDocumentBody(`<w:document><w:body>${content}</w:body></w:document>`).blocks);
            chunk += content;
          } else {
            const paragraph = buildPreparedImageParagraph(item, dir === 'after' && k === items.length - 1);
            insertedBlocksByIndex.set(item.index, parseDocumentBody(`<w:document><w:body>${paragraph}</w:body></w:document>`).blocks);
            chunk += paragraph;
          }
        } catch (error) { throw operationError(item.index, error); }
      }
      return chunk;
    };
    const beforeXml = buildInsertionChunk(beforeInserts, 'before');
    const afterXml = buildInsertionChunk(afterInserts, 'after');
    xml = beforeXml + xml + afterXml;
    return { start: first.start, end: first.end, xml, index: first.index };
  }).sort((a, b) => b.start - a.start);
  for (let i = 1; i < replacements.length; i++) {
    if (replacements[i].end > replacements[i - 1].start) throw operationError(replacements[i].index, new Error('同一批次中的编辑区域重叠'));
  }
  const deletedParagraphs = nonTocPlanned.filter(item => item.edit.op === 'delete' && item.kind === 'paragraph');
  if (deletedParagraphs.length > 0) {
    const docElements = xmlElements(documentXml);
    const docChildren = elementChildren(docElements);
    const pIndexByStart = new Map<number, number>();
    for (let i = 0; i < docElements.length; i++) {
      if (docElements[i].name === 'w:p') pIndexByStart.set(docElements[i].start, i);
    }
    const deletedStarts = new Map<number, number>();
    const affectedContainers = new Set<number>();
    for (const item of nonTocPlanned) {
      if (item.edit.op !== 'delete') continue;
      deletedStarts.set(item.start, item.index);
      if (item.kind === 'paragraph') {
        const elIdx = pIndexByStart.get(item.start);
        const parentIdx = elIdx !== undefined ? docElements[elIdx].parent : null;
        if (parentIdx !== null) affectedContainers.add(parentIdx);
      }
    }
    const beforeInsertedKinds = new Map<number, Array<'p' | 'tbl'>>();
    const beforeTocKinds = new Map<number, Array<'p'>>();
    const afterTocKinds = new Map<number, Array<'p'>>();
    const afterInsertedKinds = new Map<number, Array<'p' | 'tbl'>>();
    const appendKinds = <K extends 'p' | 'tbl'>(targetMap: Map<number, K[]>, key: number, kinds: K[]) => {
      if (!kinds.length) return;
      const list = targetMap.get(key) ?? [];
      list.push(...kinds);
      targetMap.set(key, list);
    };
    for (const item of nonTocPlanned) {
      if (item.edit.op === 'insert') {
        const kinds = (insertedBlocksByIndex.get(item.index) ?? [])
          .filter(b => b.kind === 'paragraph' || b.kind === 'table')
          .map(b => (b.kind === 'paragraph' ? 'p' : 'tbl') as 'p' | 'tbl');
        appendKinds(item.edit.position === 'before' ? beforeInsertedKinds : afterInsertedKinds, item.start, kinds);
      } else if (item.edit.op === 'insert_prepared_image' && item.kind !== 'cell') {
        const kinds = (insertedBlocksByIndex.get(item.index) ?? [])
          .filter(b => b.kind === 'paragraph' || b.kind === 'table')
          .map(b => (b.kind === 'paragraph' ? 'p' : 'tbl') as 'p' | 'tbl');
        appendKinds(item.edit.position === 'before' && !imageReplaceTargets.has(item.index) ? beforeInsertedKinds : afterInsertedKinds, item.start, kinds);
      }
    }
    for (const toc of tocEdits) {
      const targetStart = resolveAddress(documentXml, toc.edit.at).start;
      appendKinds(toc.edit.position === 'before' ? beforeTocKinds : afterTocKinds, targetStart, ['p']);
    }
    for (const containerIdx of affectedContainers) {
      const state: { lastBlock: 'none' | 'p' | 'tbl'; sawDeletedP: boolean; mergedDelIdx: number } = {
        lastBlock: 'none',
        sawDeletedP: false,
        mergedDelIdx: 0,
      };
      const pushKind = (k: 'p' | 'tbl') => {
        if (k === 'p') {
          state.lastBlock = 'p';
          state.sawDeletedP = false;
          return;
        }
        if (state.lastBlock === 'tbl' && state.sawDeletedP) {
          throw operationError(state.mergedDelIdx, new Error('删除段落会导致相邻两个表格合并，请至少保留一个分隔段落，或同时删除其中一个表格'));
        }
        state.lastBlock = 'tbl';
        state.sawDeletedP = false;
      };
      const walkWrapperContent = (wrapperIdx: number) => {
        for (const childIdx of docChildren[wrapperIdx]) {
          const child = docElements[childIdx];
          if (child.name === 'w:p' || child.name === 'w:tbl') pushKind(child.name === 'w:p' ? 'p' : 'tbl');
          else if (child.name === 'w:sdt' || child.name === 'w:sdtContent' || child.name === 'w:customXml') walkWrapperContent(childIdx);
        }
      };
      for (const childIdx of docChildren[containerIdx]) {
        const child = docElements[childIdx];
        if (child.name === 'w:sdt' || child.name === 'w:customXml') {
          walkWrapperContent(childIdx);
          continue;
        }
        if (child.name !== 'w:p' && child.name !== 'w:tbl') continue;
        for (const k of beforeInsertedKinds.get(child.start) ?? []) pushKind(k);
        for (const k of beforeTocKinds.get(child.start) ?? []) pushKind(k);
        const delEditIdx = deletedStarts.get(child.start);
        if (delEditIdx !== undefined) {
          if (child.name === 'w:p' && state.lastBlock === 'tbl') {
            state.sawDeletedP = true;
            state.mergedDelIdx = delEditIdx;
          }
        } else {
          pushKind(child.name === 'w:p' ? 'p' : 'tbl');
        }
        for (const k of afterTocKinds.get(child.start) ?? []) pushKind(k);
        for (const k of afterInsertedKinds.get(child.start) ?? []) pushKind(k);
      }
    }
  }
  let output = replacements.reduce((result, item) => result.slice(0, item.start) + item.xml + result.slice(item.end), documentXml);
  if (removed.size) {
    const markers = xmlElements(output).filter(element => ['w:bookmarkStart', 'w:bookmarkEnd'].includes(element.name) && removed.has(/\bw:id\s*=\s*["']([^"']+)["']/.exec(output.slice(element.start, element.openEnd))?.[1] ?? ''));
    output = markers.reverse().reduce((result, marker) => result.slice(0, marker.start) + result.slice(marker.end), output);
  }
  const active = sealRanges(output);
  sealCopyRanges(output);
  if (options.pendingFacts?.size) {
    const adopting = active.filter(scope => options.pendingFacts!.has(scope.name));
    if (adopting.length !== options.pendingFacts.size || adopting.some(scope => !scope.name.startsWith('_Seal_F_'))) throw new Error('待转为待定的事实范围不存在');
    for (const scope of adopting) if (scope.start < scope.end) output = highlightRange(output, scope.start, scope.end);
    const markers = xmlElements(output).filter(element => element.name === 'w:bookmarkStart');
    for (const marker of markers.reverse()) {
      const tag = output.slice(marker.start, marker.openEnd);
      const name = /\bw:name\s*=\s*["']([^"']+)["']/.exec(tag)?.[1];
      if (name && options.pendingFacts.has(name)) output = output.slice(0, marker.start) + tag.replace(name, name.replace('_Seal_F_', '_Seal_P_')) + output.slice(marker.openEnd);
    }
    sealRanges(output);
    sealCopyRanges(output);
  }

  const tocEffects: AppliedTocEffect[] = [];
  const nonTocInsertedAddresses = new Map<number, string[]>();
  const hasTopLevelInserts = nonTocPlanned.some(
    item =>
      (item.edit.op === 'insert' || (item.edit.op === 'insert_prepared_image' && item.kind !== 'cell')) &&
      /^[pt]:\d+$/.test(item.edit.at),
  );
  if (tocEdits.length > 0 || hasTopLevelInserts) {
    const mapTopLevelAddressAfterNonToc = (at: string): string => {
      const match = /^([pt]):(\d+)$/.exec(at)!;
      const kindChar = match[1];
      const origIdx = Number(match[2]);
      const target = resolveAddress(documentXml, at);
      let delta = 0;
      for (const item of nonTocPlanned) {
        if (item.edit.op === 'delete') {
          const m = /^([pt]):(\d+)$/.exec(item.edit.at);
          if (m && m[1] === kindChar && Number(m[2]) < origIdx) delta -= 1;
        } else if (item.edit.op === 'insert' && /^[pt]:\d+$/.test(item.edit.at)) {
          if (item.start < target.start || (item.start === target.start && item.edit.position === 'before')) {
            const blocks = insertedBlocksByIndex.get(item.index) ?? [];
            delta += blocks.filter(b => b.kind === (kindChar === 'p' ? 'paragraph' : 'table')).length;
          }
        } else if (item.edit.op === 'insert_prepared_image' && /^[pt]:\d+$/.test(item.edit.at)) {
          if (item.start < target.start || (item.start === target.start && !imageReplaceTargets.has(item.index) && item.edit.position === 'before')) {
            const blocks = insertedBlocksByIndex.get(item.index) ?? [];
            delta += blocks.filter(b => b.kind === (kindChar === 'p' ? 'paragraph' : 'table')).length;
          }
        }
      }
      return `${kindChar}:${origIdx + delta}`;
    };

    const intermediateBody = parseDocumentBody(output).blocks.filter(b => b.kind === 'paragraph' || b.kind === 'table');
    const intermediateAddr = (b: TopLevelBlock) => `${b.kind === 'paragraph' ? 'p' : 't'}:${b.index}`;
    const topLevelGrouped = new Map<string, { before: Planned[]; inPlace: Planned[]; after: Planned[] }>();
    for (const item of nonTocPlanned) {
      if ((item.edit.op === 'insert' || (item.edit.op === 'insert_prepared_image' && item.kind !== 'cell')) && /^[pt]:\d+$/.test(item.edit.at)) {
        const entry = topLevelGrouped.get(item.edit.at) ?? { before: [], inPlace: [], after: [] };
        if (item.edit.op === 'insert') {
          if (item.edit.position === 'before') entry.before.push(item);
          else entry.after.push(item);
        } else if (imageReplaceTargets.has(item.index)) {
          entry.inPlace.push(item);
        } else if (item.edit.position === 'before') {
          entry.before.push(item);
        } else {
          entry.after.push(item);
        }
        topLevelGrouped.set(item.edit.at, entry);
      }
    }
    const blockCount = (item: Planned) =>
      (insertedBlocksByIndex.get(item.index) ?? []).filter(b => b.kind === 'paragraph' || b.kind === 'table').length;
    for (const [at, bucket] of topLevelGrouped) {
      const anchorAddr = mapTopLevelAddressAfterNonToc(at);
      const anchorPos = intermediateBody.findIndex(b => intermediateAddr(b) === anchorAddr);
      if (anchorPos < 0) continue;
      const beforeTotal = bucket.before.reduce((sum, item) => sum + blockCount(item), 0);
      let cursor = anchorPos - beforeTotal;
      for (const item of bucket.before) {
        const count = blockCount(item);
        nonTocInsertedAddresses.set(item.index, intermediateBody.slice(cursor, cursor + count).map(intermediateAddr));
        cursor += count;
      }
      cursor = anchorPos + 1;
      for (const item of bucket.inPlace) {
        const count = blockCount(item);
        nonTocInsertedAddresses.set(item.index, intermediateBody.slice(cursor, cursor + count).map(intermediateAddr));
        cursor += count;
      }
      for (const item of bucket.after) {
        const count = blockCount(item);
        nonTocInsertedAddresses.set(item.index, intermediateBody.slice(cursor, cursor + count).map(intermediateAddr));
        cursor += count;
      }
    }

    if (tocEdits.length > 0) {
      for (const tocItem of tocEdits) {
      try {
        const mappedBeforeToc = mapTopLevelAddressAfterNonToc(tocItem.edit.at);
        let currentAt = mappedBeforeToc;
        const pMatch = /^p:(\d+)$/.exec(currentAt);
        if (pMatch) {
          let pIdx = Number(pMatch[1]);
          for (const prev of tocEffects) {
            const shiftStart = prev.paragraphsBeforeReplaceRange + prev.oldRangeParagraphCount;
            if (pIdx >= shiftStart) {
              pIdx += prev.newRangeParagraphCount - prev.oldRangeParagraphCount;
            }
          }
          currentAt = `p:${pIdx}`;
        }
        const activeField = findAdjacentTocField(
          output,
          options.stylesXml ?? '',
          currentAt,
          tocItem.edit.position,
          tocItem.edit.maxLevel ?? 6,
        );
        if (activeField) {
          const activeBlocks = parseDocumentBody(output).blocks;
          const activeStartP = activeBlocks[activeField.startBlockIdx]?.index ?? -1;
          const activeEndP = activeBlocks[activeField.endBlockIdx]?.index ?? -1;
          for (const addrs of nonTocInsertedAddresses.values()) {
            for (const addr of addrs) {
              const m = /^p:(\d+)$/.exec(addr);
              if (m && Number(m[1]) >= activeStartP && Number(m[1]) <= activeEndP) {
                throw new Error('同一批次中新增内容落入待替换旧目录区间，请拆分批次后再刷新目录');
              }
            }
          }
        }
        const res = applyInsertToc(
          output,
          { ...tocItem.edit, at: currentAt },
          options.stylesXml ?? '',
          { placeholderPage: options.tocPlaceholderPage ?? '' },
        );
        output = res.xml;
        const shiftStart = res.paragraphsBeforeReplaceRange + res.oldRangeParagraphCount;
        const deltaP = res.newRangeParagraphCount - res.oldRangeParagraphCount;
        for (const [editIdx, addrs] of nonTocInsertedAddresses) {
          nonTocInsertedAddresses.set(
            editIdx,
            addrs.map(addr => {
              const m = /^p:(\d+)$/.exec(addr);
              if (!m) return addr;
              const num = Number(m[1]);
              return num >= shiftStart ? `p:${num + deltaP}` : addr;
            }),
          );
        }
        tocEffects.push({
          originalAt: tocItem.edit.at,
          mappedAnchorBeforeToc: mappedBeforeToc,
          position: tocItem.edit.position,
          insertAtParagraphIndex: res.insertAtParagraphIndex,
          paragraphsBeforeReplaceRange: res.paragraphsBeforeReplaceRange,
          oldRangeParagraphCount: res.oldRangeParagraphCount,
          newRangeParagraphCount: res.newRangeParagraphCount,
          removedParagraphs: res.removedParagraphs,
          insertedParagraphs: res.insertedParagraphs,
          insertedAddresses: res.insertedAddresses,
          entries: res.entries,
          ...(res.anchorTitle ? { anchorTitle: res.anchorTitle } : {}),
        });
      } catch (error) {
        throw operationError(tocItem.index, error);
      }
    }
    }
  }

  return { xml: output, tocEffects, nonTocInsertedAddresses };
}
