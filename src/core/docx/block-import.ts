import { isCellEdgeBlock } from './addresses.js';
import { addContentTypeDefault, addContentTypeOverride, appendXmlChild, pendingImageLabel, startCellBlocks, terminateCellBlocks } from './image-insert.js';
import { styleChain, wordStyles, xmlAttributes } from './outline.js';
import { resolveRelationshipTarget, validatePackageStructure } from './package-structure.js';
import { collectBookmarkNames, removeOrphanMarkers, renameSealBookmarksInFragment } from './range-extraction.js';
import { remapCopiedIdentities, reserveCopiedIdentities, type RowIdentities } from './row-copies.js';
import { editableText } from './visible-surgery.js';
import { elementChildren, escapeXml, parseDocumentBody, unescapeXml, xmlElements, type TopLevelBlock, type XmlElement } from './xml.js';
import { sha256Hex, validateImageBytes } from './zip.js';

const decoder = new TextDecoder('utf-8', { fatal: true });
const encoder = new TextEncoder();

const W_NS = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const RELATIONSHIPS_NS = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const WP_NS = 'http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing';
const A_NS = 'http://schemas.openxmlformats.org/drawingml/2006/main';
const PIC_NS = 'http://schemas.openxmlformats.org/drawingml/2006/picture';
const PICTURE_GRAPHIC_URI = PIC_NS;
const MC_NS = 'http://schemas.openxmlformats.org/markup-compatibility/2006';
const XML_NAMESPACE_URI = 'http://www.w3.org/XML/1998/namespace';
const STYLES_MIME = 'application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml';
const NUMBERING_MIME = 'application/vnd.openxmlformats-officedocument.wordprocessingml.numbering+xml';
const RELS_MIME = 'application/vnd.openxmlformats-package.relationships+xml';

const CANONICAL_PREFIX_BY_URI: Readonly<Record<string, string>> = {
  [W_NS]: 'w',
  [WP_NS]: 'wp',
  [A_NS]: 'a',
  [PIC_NS]: 'pic',
};

const FORBIDDEN_NAMESPACE_URIS = new Set([
  'urn:schemas-microsoft-com:vml',
  'urn:schemas-microsoft-com:office:office',
  'urn:schemas-microsoft-com:office:word',
  'http://schemas.openxmlformats.org/drawingml/2006/chart',
  'http://schemas.openxmlformats.org/drawingml/2006/diagram',
  'http://schemas.microsoft.com/office/word/2010/wordprocessingCanvas',
  'http://schemas.microsoft.com/office/word/2010/wordprocessingGroup',
  'http://schemas.microsoft.com/office/word/2010/wordprocessingShape',
  'http://schemas.microsoft.com/office/word/2010/wordprocessingInk',
]);

const STANDARD_XMLNS: Readonly<Record<string, string>> = {
  w: W_NS,
  r: RELATIONSHIPS_NS,
  wp: WP_NS,
  a: A_NS,
  pic: PIC_NS,
  wp14: 'http://schemas.microsoft.com/office/word/2010/wordprocessingDrawing',
  w14: 'http://schemas.microsoft.com/office/word/2010/wordml',
  w15: 'http://schemas.microsoft.com/office/word/2012/wordml',
  w16: 'http://schemas.microsoft.com/office/word/2018/wordml',
  mc: MC_NS,
};

const FORBIDDEN_W_LOCAL_NAMES = new Set([
  'ins',
  'del',
  'moveFrom',
  'moveTo',
  'rPrChange',
  'pPrChange',
  'tblPrChange',
  'trPrChange',
  'tcPrChange',
  'tblGridChange',
  'sectPrChange',
  'numberingChange',
  'customXmlInsRangeStart',
  'customXmlInsRangeEnd',
  'customXmlDelRangeStart',
  'customXmlDelRangeEnd',
  'customXmlMoveFromRangeStart',
  'customXmlMoveFromRangeEnd',
  'customXmlMoveToRangeStart',
  'customXmlMoveToRangeEnd',
  'commentRangeStart',
  'commentRangeEnd',
  'commentReference',
  'footnoteReference',
  'endnoteReference',
  'object',
  'control',
  'subDoc',
  'altChunk',
  'pict',
  'movie',
  'txbxContent',
  'dataBinding',
  'customXml',
]);

const FORBIDDEN_PREFIXES = new Set(['c', 'dgm', 'v', 'o', 'wpc', 'wpg', 'wps']);

interface NamespaceContext {
  prefixes: Map<string, string>;
  defaultNs?: string;
}

interface ScopedAttr {
  name: string;
  prefix: string;
  localName: string;
  nsUri?: string;
  value: string;
}

interface ScopedElement {
  index: number;
  el: XmlElement;
  prefix: string;
  localName: string;
  nsUri?: string;
  attrs: ScopedAttr[];
  rawAttrs: ReadonlyMap<string, string>;
}

interface ParsedRelationship {
  id: string;
  type: string;
  target: string;
  targetMode?: string;
}

interface IndexedStyle {
  id: string;
  type: string;
  name?: string;
  isDefault: boolean;
  xml: string;
  deps: string[];
  numIds: string[];
}

interface IndexedNumbering {
  abstractNums: Map<string, string>;
  nums: Map<string, { numId: string; abstractNumId?: string; xml: string }>;
}

/** Parse and validate an inclusive top-level block range such as `p:N..t:M`. */
export function parseDocxBlockRange(range: string): { from: string; to: string } {
  const match = /^((?:p|t):(?:0|[1-9]\d*))\.\.((?:p|t):(?:0|[1-9]\d*))$/.exec(range);
  if (!match) {
    throw new Error(`原 Word 块范围格式无效（应为 p:N..p:M 或 p:N..t:M）：${range}`);
  }
  return { from: match[1], to: match[2] };
}

function blockAddress(block: TopLevelBlock): string {
  return block.kind === 'paragraph' ? `p:${block.index}` : block.kind === 'table' ? `t:${block.index}` : '';
}

function parseRootXmlns(xml: string, rootLocalName?: string): NamespaceContext {
  const elements = xmlElements(xml);
  const root = rootLocalName
    ? elements.find(el => el.parent === null && el.name.split(':').pop() === rootLocalName)
    : elements.find(el => el.parent === null);
  const prefixes = new Map<string, string>();
  let defaultNs: string | undefined;
  if (!root) return { prefixes, defaultNs };
  for (const [key, value] of xmlAttributes(xml, root)) {
    if (key === 'xmlns') {
      defaultNs = value || undefined;
    } else if (key.startsWith('xmlns:')) {
      const prefix = key.slice('xmlns:'.length);
      if (value) prefixes.set(prefix, value);
      else prefixes.delete(prefix);
    }
  }
  return { prefixes, defaultNs };
}

function rootXmlns(xml: string, rootLocalName?: string): Map<string, string> {
  return parseRootXmlns(xml, rootLocalName).prefixes;
}

function walkScopedElements(
  xml: string,
  inheritedPrefixes?: ReadonlyMap<string, string>,
  inheritedDefaultNs?: string,
): ScopedElement[] {
  const elements = xmlElements(xml);
  const scopes: NamespaceContext[] = [];
  const result: ScopedElement[] = [];
  for (let index = 0; index < elements.length; index++) {
    const el = elements[index];
    const parentScope = el.parent !== null ? scopes[el.parent] : undefined;
    const prefixes = new Map<string, string>(parentScope ? parentScope.prefixes : inheritedPrefixes);
    let defaultNs = parentScope ? parentScope.defaultNs : inheritedDefaultNs;
    const rawAttrs = xmlAttributes(xml, el);
    for (const [key, value] of rawAttrs) {
      if (key === 'xmlns') {
        defaultNs = value || undefined;
      } else if (key.startsWith('xmlns:')) {
        const declPrefix = key.slice('xmlns:'.length);
        if (value) prefixes.set(declPrefix, value);
        else prefixes.delete(declPrefix);
      }
    }
    scopes[index] = { prefixes, defaultNs };
    const colon = el.name.indexOf(':');
    const prefix = colon > 0 ? el.name.slice(0, colon) : '';
    const localName = colon > 0 ? el.name.slice(colon + 1) : el.name;
    const nsUri = prefix ? (prefix === 'xml' ? XML_NAMESPACE_URI : prefixes.get(prefix)) : defaultNs;
    const attrs: ScopedAttr[] = [];
    for (const [attrName, value] of rawAttrs) {
      if (attrName === 'xmlns' || attrName.startsWith('xmlns:')) continue;
      const aColon = attrName.indexOf(':');
      const aPrefix = aColon > 0 ? attrName.slice(0, aColon) : '';
      const aLocal = aColon > 0 ? attrName.slice(aColon + 1) : attrName;
      // Unprefixed attributes have no namespace in XML Namespaces 1.0.
      const aNsUri = aPrefix ? (aPrefix === 'xml' ? XML_NAMESPACE_URI : prefixes.get(aPrefix)) : undefined;
      attrs.push({ name: attrName, prefix: aPrefix, localName: aLocal, nsUri: aNsUri, value });
    }
    result.push({ index, el, prefix, localName, nsUri, attrs, rawAttrs });
  }
  return result;
}

function hasOnlyWhitespaceAndComments(xml: string): boolean {
  return xml.replace(/<!--[\s\S]*?-->/g, '').trim() === '';
}

async function resolveBlockSlice(sourceDocx: Uint8Array, range: { from: string; to: string }): Promise<{
  sourceParts: Map<string, Uint8Array>;
  sourceDocXml: string;
  sourceDocNs: NamespaceContext;
  selectedBlocks: TopLevelBlock[];
  rawSliceXml: string;
}> {
  const sourceParts = await validatePackageStructure(sourceDocx);
  const sourceDocXml = decoder.decode(sourceParts.get('word/document.xml')!);
  const sourceDocNs = parseRootXmlns(sourceDocXml, 'document');
  const body = parseDocumentBody(sourceDocXml);
  const fromIdx = body.blocks.findIndex(block => blockAddress(block) === range.from);
  const toIdx = body.blocks.findIndex(block => blockAddress(block) === range.to);
  if (fromIdx < 0 || toIdx < fromIdx) {
    throw new Error(`原 Word 复制范围无效：${range.from}..${range.to}`);
  }
  const selectedBlocks: TopLevelBlock[] = [];
  const rawSliceParts: string[] = [];
  for (const block of body.blocks.slice(fromIdx, toIdx + 1)) {
    if (block.kind === 'paragraph' || block.kind === 'table') {
      selectedBlocks.push(block);
      rawSliceParts.push(block.xml);
      continue;
    }
    const scoped = walkScopedElements(block.xml, sourceDocNs.prefixes, sourceDocNs.defaultNs);
    const topEls = scoped.filter(node => node.el.parent === null);
    let cursor = 0;
    for (const node of topEls) {
      if (!hasOnlyWhitespaceAndComments(block.xml.slice(cursor, node.el.start))) {
        throw new Error(`原 Word 复制范围（${range.from}..${range.to}）包含意外的顶层文本内容，为防止静默丢内容拒绝直接复制；请清理源文件或改用 mode: "markdown"`);
      }
      const isAllowedBookmark =
        node.nsUri === W_NS &&
        (node.el.name === 'w:bookmarkStart' || node.el.name === 'w:bookmarkEnd') &&
        !scoped.some(other => other.el.parent === node.index) &&
        hasOnlyWhitespaceAndComments(block.xml.slice(node.el.openEnd, node.el.closeStart));
      if (!isAllowedBookmark) {
        throw new Error(
          `原 Word 复制范围（${range.from}..${range.to}）包含不支持的顶层容器或元素「${node.el.name}」，为防止静默丢内容拒绝直接复制；请清理源文件或改用 mode: "markdown"`,
        );
      }
      cursor = node.el.end;
    }
    if (!hasOnlyWhitespaceAndComments(block.xml.slice(cursor))) {
      throw new Error(`原 Word 复制范围（${range.from}..${range.to}）包含意外的顶层文本内容，为防止静默丢内容拒绝直接复制；请清理源文件或改用 mode: "markdown"`);
    }
    rawSliceParts.push(block.xml);
  }
  if (selectedBlocks.length === 0) {
    throw new Error(`原 Word 复制范围不包含段落或表格块：${range.from}..${range.to}`);
  }
  return { sourceParts, sourceDocXml, sourceDocNs, selectedBlocks, rawSliceXml: rawSliceParts.join('') };
}

/** Preview top-level block kinds produced by importing `range`, accounting for cell-edge spacer paragraphs. */
export async function previewDocxBlockKinds(
  sourceDocx: Uint8Array,
  range: { from: string; to: string },
  edge?: { beforeFirst?: boolean; afterLast?: boolean },
): Promise<TopLevelBlock[]> {
  const { selectedBlocks } = await resolveBlockSlice(sourceDocx, range);
  let previewXml = selectedBlocks.map(block => (block.kind === 'table' ? '<w:tbl/>' : '<w:p/>')).join('');
  if (edge?.afterLast) previewXml = terminateCellBlocks(previewXml);
  if (edge?.beforeFirst) previewXml = startCellBlocks(previewXml);
  return parseDocumentBody(`<w:document><w:body>${previewXml}</w:body></w:document>`).blocks;
}

function collectUsedPrefixes(fragmentXml: string): Set<string> {
  const elements = xmlElements(fragmentXml);
  const declaredScopes: Array<Set<string>> = [];
  const needed = new Set<string>();
  for (let idx = 0; idx < elements.length; idx++) {
    const el = elements[idx];
    const scope = el.parent !== null ? new Set(declaredScopes[el.parent]) : new Set<string>();
    const attrs = xmlAttributes(fragmentXml, el);
    for (const [key] of attrs) {
      if (key.startsWith('xmlns:')) {
        scope.add(key.slice('xmlns:'.length));
      }
    }
    declaredScopes[idx] = scope;
    const colon = el.name.indexOf(':');
    if (colon > 0) {
      const prefix = el.name.slice(0, colon);
      if (prefix !== 'xml' && !scope.has(prefix)) needed.add(prefix);
    }
    for (const [key] of attrs) {
      const attrColon = key.indexOf(':');
      if (attrColon > 0) {
        const prefix = key.slice(0, attrColon);
        if (prefix !== 'xml' && prefix !== 'xmlns' && !scope.has(prefix)) {
          needed.add(prefix);
        }
      }
    }
  }
  return needed;
}

function injectMissingXmlnsOnRoot(
  elementXml: string,
  targetRootNs: ReadonlyMap<string, string>,
  sourceRootNs: ReadonlyMap<string, string>,
): string {
  const elements = xmlElements(elementXml);
  const root = elements.find(el => el.parent === null);
  if (!root) return elementXml;
  const open = elementXml.slice(root.start, root.openEnd);
  const ownNs = new Map<string, string>();
  for (const [key, value] of xmlAttributes(elementXml, root)) {
    if (key.startsWith('xmlns:')) ownNs.set(key.slice('xmlns:'.length), value);
  }
  const missing: Array<[string, string]> = [];
  for (const prefix of collectUsedPrefixes(elementXml)) {
    if (ownNs.has(prefix)) continue;
    const sourceUri = sourceRootNs.get(prefix) ?? STANDARD_XMLNS[prefix];
    if (!sourceUri) {
      if (targetRootNs.has(prefix)) continue;
      throw new Error(`原 Word 片段包含未声明的 XML 命名空间前缀「${prefix}」，拒绝写入；请清理源文件或改用 mode: "markdown"`);
    }
    if (targetRootNs.get(prefix) === sourceUri) continue;
    missing.push([prefix, sourceUri]);
  }
  if (missing.length === 0) return elementXml;
  const insertAt = open.endsWith('/>') ? root.openEnd - 2 : root.openEnd - 1;
  const decls = missing.map(([prefix, uri]) => ` xmlns:${prefix}="${escapeXml(uri)}"`).join('');
  return elementXml.slice(0, insertAt) + decls + elementXml.slice(insertAt);
}

function stripParagraphSectionBreaks(xml: string): string {
  const elements = xmlElements(xml);
  const sectPrs = elements
    .filter(el => el.name === 'w:sectPr')
    .filter(el => {
      let parent = el.parent;
      while (parent !== null) {
        if (elements[parent].name === 'w:sectPr') return false;
        parent = elements[parent].parent;
      }
      return true;
    })
    .sort((a, b) => b.start - a.start);
  return sectPrs.reduce((acc, el) => acc.slice(0, el.start) + acc.slice(el.end), xml);
}

function assertCanonicalPrefix(nsUri: string | undefined, prefix: string, qName: string): void {
  if (!nsUri) return;
  const canonical = CANONICAL_PREFIX_BY_URI[nsUri];
  if (canonical && prefix !== canonical) {
    throw new Error(
      `原 Word 块使用了非规范 OOXML 命名空间前缀「${prefix || '(默认命名空间)'}」（${qName} 期望前缀「${canonical}」），拒绝导入；请清理源文件或改用 mode: "markdown"`,
    );
  }
}

function assertSupportedSliceXml(xml: string, sourceDocNs: NamespaceContext): void {
  const scoped = walkScopedElements(xml, sourceDocNs.prefixes, sourceDocNs.defaultNs);
  for (const node of scoped) {
    const { el, prefix, localName, nsUri } = node;
    assertCanonicalPrefix(nsUri, prefix, el.name);
    if (
      (nsUri && FORBIDDEN_NAMESPACE_URIS.has(nsUri)) ||
      FORBIDDEN_PREFIXES.has(prefix) ||
      (nsUri === W_NS && FORBIDDEN_W_LOCAL_NAMES.has(localName)) ||
      (nsUri === MC_NS && localName === 'AlternateContent') ||
      (nsUri === WP_NS && localName === 'anchor')
    ) {
      throw new Error(`原 Word 块包含跨文档复制尚不支持的元素「${el.name}」，请清理源文件修订/批注/脚注/兼容分支/复杂对象或改用 mode: "markdown"`);
    }
    if (nsUri === A_NS && localName === 'graphicData') {
      const uri = node.rawAttrs.get('uri') ?? '';
      if (uri !== PICTURE_GRAPHIC_URI) {
        throw new Error(`原 Word 块包含非图片 DrawingML 对象（${uri || '未知类型'}），请改用 mode: "markdown" 或转存为静态图片`);
      }
    }
    if (nsUri === WP_NS && localName === 'inline') {
      const children = scoped.filter(other => other.el.start > el.start && other.el.end <= el.end);
      if (
        !children.some(other => other.nsUri === WP_NS && other.localName === 'docPr') ||
        !children.some(other => other.nsUri === WP_NS && other.localName === 'extent')
      ) {
        throw new Error('原 Word 块中的内嵌图片缺少必要尺寸或标识属性（wp:docPr / wp:extent），拒绝导入；请改用 mode: "markdown"');
      }
    }
    for (const attr of node.attrs) {
      assertCanonicalPrefix(attr.nsUri, attr.prefix, attr.name);
      if (attr.nsUri === RELATIONSHIPS_NS) continue;
      if ((attr.nsUri && FORBIDDEN_NAMESPACE_URIS.has(attr.nsUri)) || (attr.prefix && FORBIDDEN_PREFIXES.has(attr.prefix))) {
        throw new Error(`原 Word 块包含受限旧式属性「${attr.name}」，请清理源文件或改用 mode: "markdown"`);
      }
    }
  }
}

function parseRelsMap(relsXml: string): Map<string, ParsedRelationship> {
  const map = new Map<string, ParsedRelationship>();
  for (const el of xmlElements(relsXml)) {
    if (el.name.split(':').pop() !== 'Relationship') continue;
    const attrs = xmlAttributes(relsXml, el);
    const id = attrs.get('Id');
    const type = attrs.get('Type');
    const target = attrs.get('Target');
    if (id && type && target) {
      map.set(id, { id, type, target, targetMode: attrs.get('TargetMode') });
    }
  }
  return map;
}

function findPartViaRels(
  parts: ReadonlyMap<string, Uint8Array>,
  rels: ReadonlyMap<string, ParsedRelationship>,
  typeSuffix: string,
  fallbackPath: string,
): string | undefined {
  for (const rel of rels.values()) {
    if (rel.type.endsWith(typeSuffix) && rel.targetMode !== 'External') {
      const resolved = resolveRelationshipTarget('word/', rel.target);
      if (parts.has(resolved)) return resolved;
    }
  }
  return parts.has(fallbackPath) ? fallbackPath : undefined;
}

function allocateNextMediaPath(parts: ReadonlyMap<string, Uint8Array>, extension: string): string {
  let seq = 1;
  while (parts.has(`word/media/seal-copy-${seq}.${extension}`)) seq++;
  return `word/media/seal-copy-${seq}.${extension}`;
}

function allocateNextRelId(relsXml: string, reserved?: Set<string>): string {
  const used = reserved ?? new Set([...relsXml.matchAll(/\bId=["']([^"']+)["']/g)].map(m => m[1]));
  let num = 1;
  while (used.has(`rId${num}`)) num++;
  const id = `rId${num}`;
  used.add(id);
  return id;
}

function ensureTargetPartWithRels(
  parts: Map<string, Uint8Array>,
  relsPath: string,
  typeSuffix: string,
  defaultPartPath: string,
  defaultRelTarget: string,
  defaultTypeUri: string,
  mime: string,
  emptyRootXml: string,
): { partPath: string; relsXml: string } {
  let types = decoder.decode(parts.get('[Content_Types].xml')!);
  types = addContentTypeDefault(types, 'rels', RELS_MIME);
  let relsXml = parts.has(relsPath)
    ? decoder.decode(parts.get(relsPath)!)
    : '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"></Relationships>';
  const rels = parseRelsMap(relsXml);
  let partPath = findPartViaRels(parts, rels, typeSuffix, defaultPartPath);
  if (!partPath) {
    partPath = defaultPartPath;
    if (!parts.has(partPath)) {
      parts.set(partPath, encoder.encode(emptyRootXml));
    }
    const relId = allocateNextRelId(relsXml);
    relsXml = appendXmlChild(
      relsXml,
      'Relationships',
      prefix => `<${prefix}Relationship Id="${relId}" Type="${defaultTypeUri}" Target="${defaultRelTarget}"/>`,
    );
    parts.set(relsPath, encoder.encode(relsXml));
  }
  types = addContentTypeOverride(types, partPath, mime);
  parts.set('[Content_Types].xml', encoder.encode(types));
  return { partPath, relsXml };
}

function indexSourceStyles(stylesXml: string): Map<string, IndexedStyle> {
  const result = new Map<string, IndexedStyle>();
  if (!stylesXml) return result;
  const elements = xmlElements(stylesXml);
  const children = elementChildren(elements);
  const root = elements.findIndex(el => el.parent === null && el.name === 'w:styles');
  if (root < 0) return result;
  for (const idx of children[root]) {
    const el = elements[idx];
    if (el.name !== 'w:style') continue;
    const attrs = xmlAttributes(stylesXml, el);
    const id = attrs.get('w:styleId');
    if (!id) continue;
    const isDefault = ['1', 'true', 'on'].includes(attrs.get('w:default') ?? '');
    const xml = stylesXml.slice(el.start, el.end);
    const inner = xmlElements(xml);
    const deps: string[] = [];
    const numIds: string[] = [];
    let name: string | undefined;
    for (const node of inner) {
      const val = xmlAttributes(xml, node).get('w:val');
      if (!val) continue;
      if (node.name === 'w:name') name = val;
      else if (node.name === 'w:basedOn' || node.name === 'w:link' || node.name === 'w:next') deps.push(val);
      else if (node.name === 'w:numId' && val !== '0') numIds.push(val);
    }
    result.set(id, { id, type: attrs.get('w:type') ?? 'paragraph', name, isDefault, xml, deps, numIds });
  }
  return result;
}

function indexSourceNumbering(numberingXml: string): IndexedNumbering {
  const abstractNums = new Map<string, string>();
  const nums = new Map<string, { numId: string; abstractNumId?: string; xml: string }>();
  if (!numberingXml) return { abstractNums, nums };
  const elements = xmlElements(numberingXml);
  const children = elementChildren(elements);
  const root = elements.findIndex(el => el.parent === null && el.name === 'w:numbering');
  if (root < 0) return { abstractNums, nums };
  for (const idx of children[root]) {
    const el = elements[idx];
    if (el.name === 'w:abstractNum') {
      const abstractNumId = xmlAttributes(numberingXml, el).get('w:abstractNumId');
      if (abstractNumId) abstractNums.set(abstractNumId, numberingXml.slice(el.start, el.end));
    } else if (el.name === 'w:num') {
      const numId = xmlAttributes(numberingXml, el).get('w:numId');
      if (!numId) continue;
      let abstractNumId: string | undefined;
      for (const childIdx of children[idx]) {
        if (elements[childIdx].name === 'w:abstractNumId') {
          abstractNumId = xmlAttributes(numberingXml, elements[childIdx]).get('w:val');
          break;
        }
      }
      nums.set(numId, { numId, abstractNumId, xml: numberingXml.slice(el.start, el.end) });
    }
  }
  return { abstractNums, nums };
}

function extractValRefs(xml: string, elementName: string, ignoreZero = false): string[] {
  const vals: string[] = [];
  for (const el of xmlElements(xml)) {
    if (el.name !== elementName) continue;
    const val = xmlAttributes(xml, el).get('w:val');
    if (val && (!ignoreZero || val !== '0')) vals.push(val);
  }
  return vals;
}

function rewriteValRefs(
  xml: string,
  targetNames: ReadonlySet<string>,
  mapValue: (elementName: string, oldVal: string) => string | null,
): string {
  const elements = xmlElements(xml);
  const edits: Array<{ start: number; end: number; text: string }> = [];
  for (const el of elements) {
    if (!targetNames.has(el.name)) continue;
    const open = xml.slice(el.start, el.openEnd);
    const valMatch = /\bw:val\s*=\s*(["'])([\s\S]*?)\1/.exec(open);
    if (!valMatch) continue;
    const oldVal = unescapeXml(valMatch[2]);
    const nextVal = mapValue(el.name, oldVal);
    if (nextVal === oldVal) continue;
    if (nextVal === null) {
      edits.push({ start: el.start, end: el.end, text: '' });
      continue;
    }
    const replacement = open.slice(0, valMatch.index) + `w:val="${escapeXml(nextVal)}"` + open.slice(valMatch.index + valMatch[0].length);
    edits.push({ start: el.start, end: el.openEnd, text: replacement });
  }
  return edits.sort((a, b) => b.start - a.start).reduce((acc, edit) => acc.slice(0, edit.start) + edit.text + acc.slice(edit.end), xml);
}

function assertSafeNumberingFragment(
  xml: string,
  numberingNs: NamespaceContext,
): { pStyles: string[]; numStyleLinks: string[]; styleLinks: string[] } {
  const pStyles: string[] = [];
  const numStyleLinks: string[] = [];
  const styleLinks: string[] = [];
  for (const node of walkScopedElements(xml, numberingNs.prefixes, numberingNs.defaultNs)) {
    assertCanonicalPrefix(node.nsUri, node.prefix, node.el.name);
    if ((node.nsUri && FORBIDDEN_NAMESPACE_URIS.has(node.nsUri)) || FORBIDDEN_PREFIXES.has(node.prefix)) {
      throw new Error(`原 Word 编号样式包含不支持的命名空间或扩展元素「${node.el.name}」，请清理后重试或改用 mode: "markdown"`);
    }
    if (node.nsUri === W_NS && node.localName === 'lvlPicBulletId') {
      throw new Error('原 Word 编号样式包含不支持的图片项目符号（w:lvlPicBulletId），请清理后重试或改用 mode: "markdown"');
    }
    for (const attr of node.attrs) {
      assertCanonicalPrefix(attr.nsUri, attr.prefix, attr.name);
      if (attr.nsUri === RELATIONSHIPS_NS) {
        throw new Error('原 Word 编号定义包含外部关系引用，拒绝导入；请改用 mode: "markdown"');
      }
      if ((attr.nsUri && FORBIDDEN_NAMESPACE_URIS.has(attr.nsUri)) || (attr.prefix && FORBIDDEN_PREFIXES.has(attr.prefix))) {
        throw new Error('原 Word 编号定义包含受限旧式属性，拒绝导入；请改用 mode: "markdown"');
      }
    }
    if (node.nsUri === W_NS) {
      const val = node.rawAttrs.get('w:val');
      if (!val) continue;
      if (node.localName === 'pStyle') pStyles.push(val);
      else if (node.localName === 'numStyleLink') numStyleLinks.push(val);
      else if (node.localName === 'styleLink') styleLinks.push(val);
    }
  }
  return { pStyles, numStyleLinks, styleLinks };
}

function assertSafeStyleFragment(xml: string, stylesNs: NamespaceContext): void {
  for (const node of walkScopedElements(xml, stylesNs.prefixes, stylesNs.defaultNs)) {
    assertCanonicalPrefix(node.nsUri, node.prefix, node.el.name);
    if ((node.nsUri && FORBIDDEN_NAMESPACE_URIS.has(node.nsUri)) || FORBIDDEN_PREFIXES.has(node.prefix)) {
      throw new Error(`原 Word 样式定义包含不支持的命名空间或扩展元素「${node.el.name}」，请清理后重试或改用 mode: "markdown"`);
    }
    for (const attr of node.attrs) {
      assertCanonicalPrefix(attr.nsUri, attr.prefix, attr.name);
      if (attr.nsUri === RELATIONSHIPS_NS) {
        throw new Error('原 Word 样式定义包含外部关系引用，拒绝导入；请改用 mode: "markdown"');
      }
      if ((attr.nsUri && FORBIDDEN_NAMESPACE_URIS.has(attr.nsUri)) || (attr.prefix && FORBIDDEN_PREFIXES.has(attr.prefix))) {
        throw new Error('原 Word 样式定义包含受限旧式属性，拒绝导入；请改用 mode: "markdown"');
      }
    }
  }
}

function directRPrChildren(innerXml: string): Array<{ name: string; xml: string }> {
  if (!innerXml.trim()) return [];
  const wrapped = `<w:rPr>${innerXml}</w:rPr>`;
  const elements = xmlElements(wrapped);
  const root = elements.findIndex(el => el.parent === null && el.name === 'w:rPr');
  if (root < 0) return [];
  return elements
    .filter(el => el.parent === root && el.name !== 'w:rStyle')
    .map(el => ({ name: el.name, xml: wrapped.slice(el.start, el.end) }));
}

function mergeRPrInner(baseInner: string, overrideInner: string): string {
  const merged = directRPrChildren(baseInner);
  for (const entry of directRPrChildren(overrideInner)) {
    const existingIdx = merged.findIndex(item => item.name === entry.name);
    if (existingIdx >= 0) merged[existingIdx] = entry;
    else merged.push(entry);
  }
  return merged.map(item => item.xml).join('');
}

function extractSourceDocDefaults(
  stylesXml: string,
  stylesNs: NamespaceContext,
  defaultCharStyle?: IndexedStyle,
): { pPrInner: string; rPrInner: string } {
  let pPrInner = '';
  let rPrInner = '';
  if (stylesXml) {
    const elements = xmlElements(stylesXml);
    const root = elements.findIndex(el => el.parent === null && el.name === 'w:styles');
    const defEl = root >= 0 ? elements.find(el => el.parent === root && el.name === 'w:docDefaults') : undefined;
    if (defEl) {
      const rawDefaults = stylesXml.slice(defEl.start, defEl.end);
      assertSafeStyleFragment(rawDefaults, stylesNs);
      const cleanDefaults = stripRevisionChangeElements(rawDefaults);
      const defElements = xmlElements(cleanDefaults);
      const defRoot = defElements.findIndex(el => el.parent === null && el.name === 'w:docDefaults');
      if (defRoot >= 0) {
        const pPrDefIdx = defElements.findIndex(el => el.parent === defRoot && el.name === 'w:pPrDefault');
        const pPr = pPrDefIdx >= 0 ? defElements.find(el => el.parent === pPrDefIdx && el.name === 'w:pPr') : undefined;
        if (pPr && pPr.openEnd < pPr.closeStart) {
          pPrInner = cleanDefaults.slice(pPr.openEnd, pPr.closeStart);
        }
        const rPrDefIdx = defElements.findIndex(el => el.parent === defRoot && el.name === 'w:rPrDefault');
        const rPr = rPrDefIdx >= 0 ? defElements.find(el => el.parent === rPrDefIdx && el.name === 'w:rPr') : undefined;
        if (rPr && rPr.openEnd < rPr.closeStart) {
          rPrInner = cleanDefaults.slice(rPr.openEnd, rPr.closeStart);
        }
      }
    }
  }
  if (defaultCharStyle) {
    assertSafeStyleFragment(defaultCharStyle.xml, stylesNs);
    const cleanChar = stripRevisionChangeElements(defaultCharStyle.xml);
    const charEls = xmlElements(cleanChar);
    const styleRoot = charEls.findIndex(el => el.parent === null && el.name === 'w:style');
    const rPr = styleRoot >= 0 ? charEls.find(el => el.parent === styleRoot && el.name === 'w:rPr') : undefined;
    if (rPr && rPr.openEnd < rPr.closeStart) {
      rPrInner = mergeRPrInner(rPrInner, cleanChar.slice(rPr.openEnd, rPr.closeStart));
    }
  }
  return { pPrInner, rPrInner };
}

function stripRevisionChangeElements(xml: string): string {
  const elements = xmlElements(xml);
  const changes = elements
    .filter(el => el.name.endsWith('PrChange') || el.name === 'w:tblGridChange' || el.name === 'w:numberingChange')
    .filter(el => {
      let parent = el.parent;
      while (parent !== null) {
        const pName = elements[parent].name;
        if (pName.endsWith('PrChange') || pName === 'w:tblGridChange' || pName === 'w:numberingChange') {
          return false;
        }
        parent = elements[parent].parent;
      }
      return true;
    })
    .sort((a, b) => b.start - a.start);
  return changes.reduce((acc, el) => acc.slice(0, el.start) + acc.slice(el.end), xml);
}

function ensureStyleOutlineLevel(styleXml: string, level: number): string {
  const elements = xmlElements(styleXml);
  const root = elements.findIndex(el => el.parent === null && el.name === 'w:style');
  if (root < 0) return styleXml;
  const pPrIdx = elements.findIndex(el => el.parent === root && el.name === 'w:pPr');
  const outlineEl = `<w:outlineLvl w:val="${level - 1}"/>`;
  if (pPrIdx >= 0) {
    const pPr = elements[pPrIdx];
    const hasExplicit = elements.some(el => el.parent === pPrIdx && el.name === 'w:outlineLvl');
    if (hasExplicit) return styleXml;
    if (pPr.openEnd === pPr.end) {
      const open = styleXml.slice(pPr.start, pPr.end).replace(/\s*\/>$/, `>${outlineEl}</w:pPr>`);
      return styleXml.slice(0, pPr.start) + open + styleXml.slice(pPr.end);
    }
    return styleXml.slice(0, pPr.closeStart) + outlineEl + styleXml.slice(pPr.closeStart);
  }
  const anchor = elements.find(el => el.parent === root && ['w:rPr', 'w:tblPr', 'w:trPr', 'w:tcPr', 'w:tblStylePr'].includes(el.name));
  const insertAt = anchor ? anchor.start : elements[root].closeStart;
  return styleXml.slice(0, insertAt) + `<w:pPr>${outlineEl}</w:pPr>` + styleXml.slice(insertAt);
}

function cloneStyleElement(
  rawStyleXml: string,
  style: IndexedStyle,
  newStyleId: string,
  stylePrefix: string,
  importedStyleIds: ReadonlySet<string>,
  numIdMap: ReadonlyMap<string, string>,
  resolvedHeadingLevel: number,
  targetStylesRootNs: ReadonlyMap<string, string>,
  sourceStylesRootNs: ReadonlyMap<string, string>,
  docDefaultsStyleId?: string,
): string {
  const elements = xmlElements(rawStyleXml);
  const root = elements[0];
  let open = rawStyleXml.slice(root.start, root.openEnd);
  open = open.replace(/\s+\bw:default\s*=\s*(["'])[^"']*\1/g, '');
  if (/\bw:styleId\s*=/.test(open)) {
    open = open.replace(/\bw:styleId\s*=\s*(["'])[^"']*\1/, `w:styleId="${escapeXml(newStyleId)}"`);
  } else {
    const insertAt = open.endsWith('/>') ? open.length - 2 : open.length - 1;
    open = open.slice(0, insertAt) + ` w:styleId="${escapeXml(newStyleId)}"` + open.slice(insertAt);
  }
  let xml = root.openEnd === root.end ? `${open.replace(/\s*\/>$/, '>')}</w:style>` : open + rawStyleXml.slice(root.openEnd);
  xml = xml.replace(/<w:rsid\b[^>]*\/>/g, '');
  xml = stripRevisionChangeElements(xml);

  const hasName = xmlElements(xml).some(el => el.name === 'w:name');
  if (hasName) {
    xml = rewriteValRefs(xml, new Set(['w:name']), (_name, oldVal) => `${stylePrefix}${oldVal}`);
  } else {
    const styleRoot = xmlElements(xml)[0];
    const insertAt = styleRoot.openEnd;
    xml = xml.slice(0, insertAt) + `<w:name w:val="${escapeXml(`${stylePrefix}${style.name ?? style.id}`)}"/>` + xml.slice(insertAt);
  }

  xml = rewriteValRefs(xml, new Set(['w:basedOn', 'w:link', 'w:next']), (_elName, oldVal) =>
    importedStyleIds.has(oldVal) ? `${stylePrefix}${oldVal}` : null,
  );
  if (docDefaultsStyleId && style.type === 'paragraph') {
    const styleEls = xmlElements(xml);
    const styleRootIdx = styleEls.findIndex(el => el.parent === null && el.name === 'w:style');
    if (styleRootIdx >= 0 && !styleEls.some(el => el.parent === styleRootIdx && el.name === 'w:basedOn')) {
      const anchor =
        styleEls.find(el => el.parent === styleRootIdx && el.name === 'w:aliases') ??
        styleEls.find(el => el.parent === styleRootIdx && el.name === 'w:name');
      const insertAt = anchor ? anchor.end : styleEls[styleRootIdx].openEnd;
      xml = xml.slice(0, insertAt) + `<w:basedOn w:val="${escapeXml(docDefaultsStyleId)}"/>` + xml.slice(insertAt);
    }
  }
  xml = rewriteValRefs(xml, new Set(['w:numId']), (_elName, oldVal) => {
    if (oldVal === '0') return '0';
    const mapped = numIdMap.get(oldVal);
    if (!mapped) {
      throw new Error(`原 Word 样式引用的编号（w:numId="${oldVal}"）未能映射，拒绝导入；请清理源文件或改用 mode: "markdown"`);
    }
    return mapped;
  });
  if (style.type === 'paragraph' && resolvedHeadingLevel >= 1 && resolvedHeadingLevel <= 9) {
    xml = ensureStyleOutlineLevel(xml, resolvedHeadingLevel);
  }
  return injectMissingXmlnsOnRoot(xml, targetStylesRootNs, sourceStylesRootNs);
}

function insertNumberingFragments(
  targetNumberingXml: string,
  abstractFragments: readonly string[],
  numFragments: readonly string[],
): string {
  let xml = targetNumberingXml;
  const elements = xmlElements(xml);
  const root = elements.find(el => el.parent === null && el.name === 'w:numbering');
  if (!root) throw new Error('目标文档 word/numbering.xml 缺少 w:numbering 根元素');
  if (root.openEnd === root.end) {
    const open = xml.slice(root.start, root.openEnd).replace(/\s*\/>$/, '>');
    xml = xml.slice(0, root.start) + `${open}</w:numbering>` + xml.slice(root.end);
  }
  if (abstractFragments.length > 0) {
    const refreshed = xmlElements(xml);
    const refreshedRootIdx = refreshed.findIndex(el => el.parent === null && el.name === 'w:numbering');
    const firstNum = refreshed.find(el => el.parent === refreshedRootIdx && el.name === 'w:num');
    const insertAt = firstNum ? firstNum.start : refreshed[refreshedRootIdx].closeStart;
    xml = xml.slice(0, insertAt) + abstractFragments.join('') + xml.slice(insertAt);
  }
  if (numFragments.length > 0) {
    const refreshed = xmlElements(xml);
    const refreshedRoot = refreshed.find(el => el.parent === null && el.name === 'w:numbering')!;
    xml = xml.slice(0, refreshedRoot.closeStart) + numFragments.join('') + xml.slice(refreshedRoot.closeStart);
  }
  return xml;
}

function hasDirectStyleChild(
  xml: string,
  elements: readonly XmlElement[],
  children: readonly number[][],
  containerIdx: number,
  prTag: string,
  styleTag: string,
  knownStyleIds?: ReadonlySet<string>,
): { prIdx: number; hasStyle: boolean } {
  const prIdx = children[containerIdx].find(childIdx => elements[childIdx].name === prTag) ?? -1;
  if (prIdx < 0) return { prIdx: -1, hasStyle: false };
  const styleChildIdx = children[prIdx].find(childIdx => elements[childIdx].name === styleTag);
  if (styleChildIdx === undefined) return { prIdx, hasStyle: false };
  if (!knownStyleIds) return { prIdx, hasStyle: true };
  const val = xmlAttributes(xml, elements[styleChildIdx]).get('w:val');
  return { prIdx, hasStyle: !!val && knownStyleIds.has(val) };
}

function buildDirectStyleEdit(
  xml: string,
  containerEl: XmlElement,
  prEl: XmlElement | undefined,
  prTag: string,
  styleTag: string,
  styleId: string,
): { start: number; end: number; text: string } {
  const styleNode = `<${styleTag} w:val="${escapeXml(styleId)}"/>`;
  if (!prEl) {
    const prNode = `<${prTag}>${styleNode}</${prTag}>`;
    if (containerEl.openEnd === containerEl.end) {
      const tagName = containerEl.name;
      const open = xml.slice(containerEl.start, containerEl.end).replace(/\s*\/>$/, '>');
      return { start: containerEl.start, end: containerEl.end, text: `${open}${prNode}</${tagName}>` };
    }
    return { start: containerEl.openEnd, end: containerEl.openEnd, text: prNode };
  }
  if (prEl.openEnd === prEl.end) {
    const open = xml.slice(prEl.start, prEl.end).replace(/\s*\/>$/, '>');
    return { start: prEl.start, end: prEl.end, text: `${open}${styleNode}</${prTag}>` };
  }
  return { start: prEl.openEnd, end: prEl.openEnd, text: styleNode };
}

function injectImplicitBlockStyles(
  xml: string,
  implicitParagraphStyleId?: string,
  implicitTableStyleId?: string,
): string {
  if (!implicitParagraphStyleId && !implicitTableStyleId) return xml;
  const elements = xmlElements(xml);
  const children = elementChildren(elements);
  const edits: Array<{ start: number; end: number; text: string }> = [];
  for (let idx = 0; idx < elements.length; idx++) {
    const el = elements[idx];
    if (el.name === 'w:p' && implicitParagraphStyleId) {
      const { prIdx, hasStyle } = hasDirectStyleChild(xml, elements, children, idx, 'w:pPr', 'w:pStyle');
      if (!hasStyle) {
        edits.push(buildDirectStyleEdit(xml, el, prIdx >= 0 ? elements[prIdx] : undefined, 'w:pPr', 'w:pStyle', implicitParagraphStyleId));
      }
    } else if (el.name === 'w:tbl' && implicitTableStyleId) {
      const { prIdx, hasStyle } = hasDirectStyleChild(xml, elements, children, idx, 'w:tblPr', 'w:tblStyle');
      if (!hasStyle) {
        edits.push(buildDirectStyleEdit(xml, el, prIdx >= 0 ? elements[prIdx] : undefined, 'w:tblPr', 'w:tblStyle', implicitTableStyleId));
      }
    }
  }
  return edits.sort((a, b) => b.start - a.start).reduce((acc, edit) => acc.slice(0, edit.start) + edit.text + acc.slice(edit.end), xml);
}

function injectPendingLabelsForImages(xml: string): string {
  const elements = xmlElements(xml);
  const children = elementChildren(elements);
  const insertions: Array<{ pos: number; labelIdx: number }> = [];
  let pendingImgIdx = 0;
  for (let idx = 0; idx < elements.length; idx++) {
    const el = elements[idx];
    if (el.name !== 'w:p' || el.openEnd === el.end) continue;
    const pXml = xml.slice(el.start, el.end);
    const hasDrawing = elements.some(node => node.start > el.start && node.end <= el.end && node.name === 'w:drawing');
    if (!hasDrawing) continue;
    if (editableText(pXml).trim().length > 0) continue;
    const pPrIdx = children[idx].find(childIdx => elements[childIdx].name === 'w:pPr');
    const pos = pPrIdx !== undefined ? elements[pPrIdx].end : el.openEnd;
    insertions.push({ pos, labelIdx: pendingImgIdx++ });
  }
  return insertions
    .sort((a, b) => b.pos - a.pos)
    .reduce(
      (acc, ins) =>
        acc.slice(0, ins.pos) +
        `<w:r><w:t xml:space="preserve">${escapeXml(pendingImageLabel(ins.labelIdx))}</w:t></w:r>` +
        acc.slice(ins.pos),
      xml,
    );
}

interface FieldToken {
  start: number;
  end: number;
  value: string;
  quoted: boolean;
}

const UNSAFE_FIELD_TYPES = new Set([
  'INCLUDETEXT',
  'INCLUDEPICTURE',
  'LINK',
  'EMBED',
  'RD',
  'DATABASE',
  'DDE',
  'DDEAUTO',
  'IMPORT',
  'ASK',
  'SET',
  'FILLIN',
]);

const SAFE_BOOKMARK_FREE_FIELDS = new Set([
  'PAGE',
  'NUMPAGES',
  'SECTION',
  'SECTIONPAGES',
  'DATE',
  'TIME',
  'CREATEDATE',
  'SAVEDATE',
  'PRINTDATE',
  'FILENAME',
  'TITLE',
  'AUTHOR',
  'SUBJECT',
  'KEYWORDS',
  'COMMENTS',
  'LASTSAVEDBY',
  'DOCPROPERTY',
  'DOCVARIABLE',
  'LISTNUM',
  'SYMBOL',
  'MERGEFIELD',
  'AUTONUM',
  'AUTONUMLGL',
  'AUTONUMOUT',
  'REVNUM',
  'EDITTIME',
  'FILESIZE',
  'NUMWORDS',
  'NUMCHARS',
  'TEMPLATE',
  'USERNAME',
  'USERINITIALS',
  'USERADDRESS',
  'MACROBUTTON',
  'TC',
  'EQ',
  'ADVANCE',
  'BARCODE',
  'QUOTE',
]);

const FIELD_SWITCHES_WITH_ARG: Readonly<Record<string, ReadonlySet<string>>> = {
  REF: new Set(['\\d', '\\*', '\\#', '\\@']),
  PAGEREF: new Set(['\\*', '\\#', '\\@']),
  NOTEREF: new Set(['\\*', '\\#', '\\@']),
  GOTOBUTTON: new Set(['\\*', '\\#', '\\@']),
  STYLEREF: new Set(['\\*', '\\#', '\\@']),
  HYPERLINK: new Set(['\\l', '\\o', '\\t', '\\*']),
  TOC: new Set(['\\a', '\\b', '\\c', '\\d', '\\f', '\\l', '\\o', '\\p', '\\s', '\\t', '\\*']),
  INDEX: new Set(['\\b', '\\c', '\\d', '\\e', '\\f', '\\g', '\\h', '\\k', '\\l', '\\p', '\\s', '\\*']),
  XE: new Set(['\\f', '\\r', '\\t', '\\y', '\\*']),
  SEQ: new Set(['\\r', '\\s', '\\*', '\\#', '\\@']),
};

function positionalFieldTokens(tokens: readonly FieldToken[], argSwitches: ReadonlySet<string>): FieldToken[] {
  const positional: FieldToken[] = [];
  for (let i = 1; i < tokens.length; i++) {
    const tok = tokens[i];
    if (!tok.quoted && tok.value.startsWith('\\')) {
      if (argSwitches.has(tok.value.toLowerCase()) && i + 1 < tokens.length) i++;
      continue;
    }
    positional.push(tok);
  }
  return positional;
}

type ScannedFieldEntry =
  | { kind: 'simple'; instr: string; attrStart: number; attrEnd: number }
  | { kind: 'complex'; instr: string; instrNodes: XmlElement[] };

function scanFieldEntries(sliceXml: string): ScannedFieldEntry[] {
  const elements = xmlElements(sliceXml);
  const fldStack: Array<{ state: 'instr' | 'result'; instrNodes: XmlElement[] }> = [];
  const entries: ScannedFieldEntry[] = [];

  for (let idx = 0; idx < elements.length; idx++) {
    const el = elements[idx];
    if (el.name === 'w:fldSimple') {
      if (fldStack.length > 0 && fldStack[fldStack.length - 1].state === 'instr') {
        throw new Error('原 Word 块包含指令区嵌套复杂域，跨文档复制尚不支持；请清理域或改用 mode: "markdown"');
      }
      const open = sliceXml.slice(el.start, el.openEnd);
      const instrMatch = /\bw:instr\s*=\s*(["'])([\s\S]*?)\1/.exec(open);
      if (instrMatch) {
        entries.push({
          kind: 'simple',
          instr: unescapeXml(instrMatch[2]),
          attrStart: el.start + instrMatch.index,
          attrEnd: el.start + instrMatch.index + instrMatch[0].length,
        });
      }
    } else if (el.name === 'w:fldChar') {
      const fldCharType = xmlAttributes(sliceXml, el).get('w:fldCharType');
      if (fldCharType === 'begin') {
        if (fldStack.length > 0 && fldStack[fldStack.length - 1].state === 'instr') {
          throw new Error('原 Word 块包含指令区嵌套复杂域，跨文档复制尚不支持；请清理域或改用 mode: "markdown"');
        }
        fldStack.push({ state: 'instr', instrNodes: [] });
      } else if (fldCharType === 'separate') {
        if (fldStack.length === 0 || fldStack[fldStack.length - 1].state !== 'instr') {
          throw new Error('原 Word 块包含不匹配的复杂域分隔符（w:fldChar separate），拒绝导入；请改用 mode: "markdown"');
        }
        fldStack[fldStack.length - 1].state = 'result';
      } else if (fldCharType === 'end') {
        if (fldStack.length === 0) {
          throw new Error('原 Word 块包含不匹配的复杂域结束符（w:fldChar end），拒绝导入；请改用 mode: "markdown"');
        }
        const instrNodes = fldStack.pop()!.instrNodes;
        if (instrNodes.length > 0) {
          const instr = instrNodes
            .map(node => (node.openEnd < node.closeStart ? unescapeXml(sliceXml.slice(node.openEnd, node.closeStart)) : ''))
            .join('');
          entries.push({ kind: 'complex', instr, instrNodes });
        }
      } else {
        throw new Error(`原 Word 块包含未知类型的复杂域标记（${fldCharType ?? '缺失'}），拒绝导入；请改用 mode: "markdown"`);
      }
    } else if (el.name === 'w:instrText') {
      if (fldStack.length === 0 || fldStack[fldStack.length - 1].state !== 'instr') {
        throw new Error('原 Word 块包含位于有效域指令区之外的 w:instrText，拒绝导入；请改用 mode: "markdown"');
      }
      if (elements.some(other => other.parent === idx)) {
        throw new Error('原 Word 块包含非纯文本结构的域指令节点，拒绝导入；请改用 mode: "markdown"');
      }
      fldStack[fldStack.length - 1].instrNodes.push(el);
    }
  }

  if (fldStack.length > 0) {
    throw new Error('原 Word 块包含未闭合的复杂域（缺少 w:fldChar end），拒绝导入；请改用 mode: "markdown"');
  }
  return entries;
}

function extractStyleRefArgs(sliceXml: string): string[] {
  const args: string[] = [];
  for (const entry of scanFieldEntries(sliceXml)) {
    const tokens = tokenizeFieldInstruction(entry.instr);
    if (tokens.length === 0 || tokens[0].value.toUpperCase() !== 'STYLEREF') continue;
    const styleTok = positionalFieldTokens(tokens, FIELD_SWITCHES_WITH_ARG.STYLEREF)[0];
    if (styleTok) args.push(styleTok.value);
  }
  return args;
}

function tokenizeFieldInstruction(instr: string): FieldToken[] {
  const tokens: FieldToken[] = [];
  let i = 0;
  while (i < instr.length) {
    while (i < instr.length && /\s/.test(instr[i])) i++;
    if (i >= instr.length) break;
    const start = i;
    if (instr[i] === '"') {
      i++;
      let value = '';
      let closed = false;
      while (i < instr.length) {
        if (instr[i] === '\\' && i + 1 < instr.length && (instr[i + 1] === '"' || instr[i + 1] === '\\')) {
          value += instr[i + 1];
          i += 2;
          continue;
        }
        if (instr[i] === '"') {
          i++;
          closed = true;
          break;
        }
        value += instr[i++];
      }
      if (!closed) {
        throw new Error('原 Word 块包含未闭合引号的域指令，拒绝导入；请清理源文件或改用 mode: "markdown"');
      }
      tokens.push({ start, end: i, value, quoted: true });
    } else {
      while (i < instr.length && !/\s/.test(instr[i])) {
        if (instr[i] === '"') {
          throw new Error('原 Word 块包含复杂引号组合的域指令，无法安全重写书签；请清理源文件或改用 mode: "markdown"');
        }
        i++;
      }
      tokens.push({ start, end: i, value: instr.slice(start, i), quoted: false });
    }
  }
  return tokens;
}

function formatFieldToken(token: FieldToken, nextName: string): string {
  if (!token.quoted && !/[\s"\\]/.test(nextName)) return nextName;
  return `"${nextName.replace(/\\/g, '\\\\').replace(/"/g, '\\"')}"`;
}

function rewriteInstructionBookmark(
  instr: string,
  bookmarkRenameByLower: ReadonlyMap<string, string>,
  styleRenameByLower: ReadonlyMap<string, string>,
): string {
  const tokens = tokenizeFieldInstruction(instr);
  if (tokens.length === 0) return instr;
  const fieldType = tokens[0].value.toUpperCase();
  if (UNSAFE_FIELD_TYPES.has(fieldType)) {
    throw new Error(`原 Word 块包含外部或可变状态域「${fieldType}」，跨文档复制尚不支持；请清理域或改用 mode: "markdown"`);
  }
  if (SAFE_BOOKMARK_FREE_FIELDS.has(fieldType)) return instr;

  if (fieldType === 'STYLEREF') {
    const styleTok = positionalFieldTokens(tokens, FIELD_SWITCHES_WITH_ARG.STYLEREF)[0];
    if (!styleTok) {
      throw new Error('原 Word 块中的 STYLEREF 域缺少样式参数，拒绝导入；请清理域或改用 mode: "markdown"');
    }
    const renamedStyle = styleRenameByLower.get(styleTok.value.toLowerCase());
    if (!renamedStyle) {
      throw new Error(
        `原 Word 块中的 STYLEREF 域引用的样式「${styleTok.value}」未在源文档中定义或无法安全隔离重写，拒绝导入；请清理域或改用 mode: "markdown"`,
      );
    }
    return instr.slice(0, styleTok.start) + formatFieldToken(styleTok, renamedStyle) + instr.slice(styleTok.end);
  }

  let targetToken: FieldToken | undefined;
  if (fieldType === 'REF' || fieldType === 'PAGEREF' || fieldType === 'NOTEREF' || fieldType === 'GOTOBUTTON' || fieldType === 'SEQ') {
    const positional = positionalFieldTokens(tokens, FIELD_SWITCHES_WITH_ARG[fieldType]);
    targetToken = fieldType === 'SEQ' ? positional[1] : positional[0];
  } else if (fieldType === 'HYPERLINK' || fieldType === 'TOC' || fieldType === 'INDEX' || fieldType === 'XE') {
    const argSwitches = FIELD_SWITCHES_WITH_ARG[fieldType];
    const targetSwitch = fieldType === 'HYPERLINK' ? '\\l' : fieldType === 'XE' ? '\\r' : '\\b';
    let hasExternalUrl = false;
    for (let i = 1; i < tokens.length; i++) {
      const tok = tokens[i];
      if (!tok.quoted && tok.value.startsWith('\\')) {
        const sw = tok.value.toLowerCase();
        if (sw === targetSwitch) {
          const arg = tokens[i + 1];
          if (!arg) {
            throw new Error(`原 Word 块中的 ${fieldType} 域缺少 ${targetSwitch} 书签参数，拒绝导入；请清理域或改用 mode: "markdown"`);
          }
          targetToken = arg;
          i++;
          continue;
        }
        if (argSwitches.has(sw) && i + 1 < tokens.length) i++;
        continue;
      }
      if (fieldType === 'HYPERLINK') {
        if (/^(?:https?:\/\/|mailto:)/i.test(tok.value)) {
          hasExternalUrl = true;
        } else if (!tok.value.startsWith('#')) {
          throw new Error(`原 Word 块包含不安全的 HYPERLINK 域目标（${tok.value}），拒绝导入；请清理域或改用 mode: "markdown"`);
        }
      }
    }
    if (fieldType === 'HYPERLINK' && hasExternalUrl) {
      return instr;
    }
  } else {
    if (fieldType.startsWith('=') || bookmarkRenameByLower.size > 0) {
      throw new Error(`原 Word 块包含无法安全解析或重写书签引用的域「${tokens[0].value}」，拒绝导入；请清理域或改用 mode: "markdown"`);
    }
    return instr;
  }

  if (!targetToken) return instr;
  const replacement = bookmarkRenameByLower.get(targetToken.value.toLowerCase());
  if (!replacement) {
    throw new Error(
      `原 Word 块中的 ${fieldType} 域引用了切片外的书签「${targetToken.value}」，为防止误绑定目标文档同名书签拒绝导入；请扩大复制范围、清理域或改用 mode: "markdown"`,
    );
  }
  return instr.slice(0, targetToken.start) + formatFieldToken(targetToken, replacement) + instr.slice(targetToken.end);
}

function rewriteFieldBookmarkRefs(
  sliceXml: string,
  bookmarkRenameByLower: ReadonlyMap<string, string>,
  styleRenameByLower: ReadonlyMap<string, string>,
): string {
  const edits: Array<{ start: number; end: number; text: string }> = [];
  for (const entry of scanFieldEntries(sliceXml)) {
    const nextInstr = rewriteInstructionBookmark(entry.instr, bookmarkRenameByLower, styleRenameByLower);
    if (nextInstr === entry.instr) continue;
    if (entry.kind === 'simple') {
      edits.push({
        start: entry.attrStart,
        end: entry.attrEnd,
        text: `w:instr="${escapeXml(nextInstr)}"`,
      });
    } else {
      edits.push({
        start: entry.instrNodes[0].start,
        end: entry.instrNodes[0].end,
        text: `<w:instrText xml:space="preserve">${escapeXml(nextInstr)}</w:instrText>`,
      });
      for (let i = 1; i < entry.instrNodes.length; i++) {
        edits.push({ start: entry.instrNodes[i].start, end: entry.instrNodes[i].end, text: '<w:instrText/>' });
      }
    }
  }

  return edits.sort((a, b) => b.start - a.start).reduce((acc, edit) => acc.slice(0, edit.start) + edit.text + acc.slice(edit.end), sliceXml);
}

function validateInternalHyperlinkAnchors(
  sliceXml: string,
  sourceDocNs: NamespaceContext,
  sliceBookmarkNamesLower: ReadonlySet<string>,
): string[] {
  const checkedOrigAnchorsLower: string[] = [];
  for (const node of walkScopedElements(sliceXml, sourceDocNs.prefixes, sourceDocNs.defaultNs)) {
    if (node.nsUri !== W_NS || node.localName !== 'hyperlink') continue;
    if (node.attrs.some(a => a.nsUri === RELATIONSHIPS_NS && a.localName === 'id')) continue;
    if (!node.rawAttrs.has('w:anchor')) continue;
    const anchor = node.rawAttrs.get('w:anchor') ?? '';
    if (!anchor || !sliceBookmarkNamesLower.has(anchor.toLowerCase())) {
      throw new Error(
        `原 Word 块中的内部超链接引用了切片外的书签「${anchor || '(空)'}」，为防止误绑定目标文档同名书签拒绝导入；请扩大复制范围、清理超链接或改用 mode: "markdown"`,
      );
    }
    checkedOrigAnchorsLower.push(anchor.toLowerCase());
  }
  return checkedOrigAnchorsLower;
}

function rewriteInternalHyperlinkAnchors(
  sliceXml: string,
  sourceDocNs: NamespaceContext,
  checkedOrigAnchorsLower: readonly string[],
  bookmarkRenameByLower: ReadonlyMap<string, string>,
): string {
  if (checkedOrigAnchorsLower.length === 0) return sliceXml;
  const edits: Array<{ start: number; end: number; text: string }> = [];
  let cursor = 0;
  for (const node of walkScopedElements(sliceXml, sourceDocNs.prefixes, sourceDocNs.defaultNs)) {
    if (node.nsUri !== W_NS || node.localName !== 'hyperlink') continue;
    if (node.attrs.some(a => a.nsUri === RELATIONSHIPS_NS && a.localName === 'id')) continue;
    if (!node.rawAttrs.has('w:anchor')) continue;
    const origLower = checkedOrigAnchorsLower[cursor++];
    if (!origLower) continue;
    const targetName = bookmarkRenameByLower.get(origLower);
    if (!targetName) continue;
    const currentAnchor = node.rawAttrs.get('w:anchor');
    if (currentAnchor === targetName) continue;
    const open = sliceXml.slice(node.el.start, node.el.openEnd);
    const m = /\bw:anchor\s*=\s*(["'])([\s\S]*?)\1/.exec(open);
    if (m) {
      edits.push({
        start: node.el.start + m.index,
        end: node.el.start + m.index + m[0].length,
        text: `w:anchor="${escapeXml(targetName)}"`,
      });
    }
  }
  return edits.sort((a, b) => b.start - a.start).reduce((acc, edit) => acc.slice(0, edit.start) + edit.text + acc.slice(edit.end), sliceXml);
}

function renameImportedDocPrNames(xml: string): string {
  return xml.replace(/<wp:docPr\b[^>]*>/g, tag => {
    const idMatch = /\bid\s*=\s*(["'])(\d+)\1/.exec(tag);
    if (!idMatch) return tag;
    const sealName = `Seal image ${idMatch[2]}`;
    if (/\bname\s*=/.test(tag)) {
      return tag.replace(/\bname\s*=\s*(["'])[^"']*\1/, `name="${sealName}"`);
    }
    const insertAt = tag.endsWith('/>') ? tag.length - 2 : tag.length - 1;
    return `${tag.slice(0, insertAt)} name="${sealName}"${tag.slice(insertAt)}`;
  });
}

function rewriteSliceRelationships(
  sliceXml: string,
  sourceDocNs: NamespaceContext,
  sourceRels: ReadonlyMap<string, ParsedRelationship>,
  sourceParts: ReadonlyMap<string, Uint8Array>,
  targetParts: Map<string, Uint8Array>,
): Promise<{ xml: string; mediaHashes: string[] }> {
  return (async () => {
    const scoped = walkScopedElements(sliceXml, sourceDocNs.prefixes, sourceDocNs.defaultNs);
    let types = decoder.decode(targetParts.get('[Content_Types].xml')!);
    types = addContentTypeDefault(types, 'rels', RELS_MIME);
    const relsPath = 'word/_rels/document.xml.rels';
    let relsXml = targetParts.has(relsPath)
      ? decoder.decode(targetParts.get(relsPath)!)
      : '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"></Relationships>';
    const usedRelIds = new Set([...relsXml.matchAll(/\bId=["']([^"']+)["']/g)].map(m => m[1]));

    const copiedMediaRelByPart = new Map<string, { rId: string; hash: string }>();
    const copiedLinkRelByTarget = new Map<string, string>();
    const mediaHashes: string[] = [];
    const tagEdits: Array<{ start: number; end: number; text: string }> = [];

    for (const node of scoped) {
      const el = node.el;
      const relAttrByName = new Map(node.attrs.filter(a => a.nsUri === RELATIONSHIPS_NS).map(a => [a.name, a]));
      if (relAttrByName.size === 0) continue;
      const open = sliceXml.slice(el.start, el.openEnd);
      const attrMatches = [...open.matchAll(/([A-Za-z_][\w:.-]*)\s*=\s*(["'])([\s\S]*?)\2/g)];
      const attrRewrites: Array<{ start: number; end: number; replacement: string }> = [];
      for (const m of attrMatches) {
        const attrName = m[1];
        const relAttr = relAttrByName.get(attrName);
        if (!relAttr) continue;
        const localAttr = relAttr.localName;
        const relId = unescapeXml(m[3]);
        const rel = sourceRels.get(relId);
        if (!rel) {
          throw new Error(`原 Word 块引用了缺失的关系「${relId}」，拒绝导入；请清理源文件或改用 mode: "markdown"`);
        }

        if (localAttr === 'embed' && rel.type.endsWith('/image') && rel.targetMode !== 'External') {
          const mediaPart = resolveRelationshipTarget('word/', rel.target);
          let mapped = copiedMediaRelByPart.get(mediaPart);
          if (!mapped) {
            const bytes = sourceParts.get(mediaPart);
            if (!bytes) {
              throw new Error(`原 Word 块引用的图片部件缺失：${mediaPart}`);
            }
            const isPng = bytes.length >= 8 && bytes[0] === 0x89 && bytes[1] === 0x50;
            const isJpeg = bytes.length >= 2 && bytes[0] === 0xff && bytes[1] === 0xd8;
            if (!isPng && !isJpeg) {
              throw new Error(`原 Word 块包含跨文档直拷尚不支持的图片格式（${mediaPart}，仅支持原生 PNG/JPEG），请改用 mode: "markdown" 以使用预览图`);
            }
            const extension = isPng ? 'png' : 'jpg';
            const mime = isPng ? 'image/png' : 'image/jpeg';
            await validateImageBytes(bytes, mime);
            const targetMediaPath = allocateNextMediaPath(targetParts, extension);
            const filename = targetMediaPath.slice('word/'.length);
            targetParts.set(targetMediaPath, bytes.slice());
            types = addContentTypeDefault(types, extension, mime);
            const newRelId = allocateNextRelId(relsXml, usedRelIds);
            relsXml = appendXmlChild(
              relsXml,
              'Relationships',
              p => `<${p}Relationship Id="${newRelId}" Type="${RELATIONSHIPS_NS}/image" Target="${filename}"/>`,
            );
            mapped = { rId: newRelId, hash: sha256Hex(bytes) };
            copiedMediaRelByPart.set(mediaPart, mapped);
          }
          mediaHashes.push(mapped.hash);
          attrRewrites.push({
            start: m.index!,
            end: m.index! + m[0].length,
            replacement: `${attrName}="${mapped.rId}"`,
          });
          continue;
        }

        if (
          node.nsUri === W_NS &&
          node.localName === 'hyperlink' &&
          localAttr === 'id' &&
          rel.type.endsWith('/hyperlink') &&
          rel.targetMode === 'External' &&
          /^(?:https?:\/\/|mailto:)/i.test(rel.target)
        ) {
          let newRelId = copiedLinkRelByTarget.get(rel.target);
          if (!newRelId) {
            newRelId = allocateNextRelId(relsXml, usedRelIds);
            relsXml = appendXmlChild(
              relsXml,
              'Relationships',
              p => `<${p}Relationship Id="${newRelId}" Type="${RELATIONSHIPS_NS}/hyperlink" Target="${escapeXml(rel.target)}" TargetMode="External"/>`,
            );
            copiedLinkRelByTarget.set(rel.target, newRelId);
          }
          attrRewrites.push({
            start: m.index!,
            end: m.index! + m[0].length,
            replacement: `${attrName}="${newRelId}"`,
          });
          continue;
        }

        throw new Error(
          `原 Word 块包含不支持的外部或复杂关系（${el.name} ${attrName} -> ${rel.type}${rel.targetMode ? ` TargetMode=${rel.targetMode}` : ''}），拒绝导入；请清理源文件或改用 mode: "markdown"`,
        );
      }

      if (attrRewrites.length > 0) {
        const nextOpen = attrRewrites
          .sort((a, b) => b.start - a.start)
          .reduce((acc, edit) => acc.slice(0, edit.start) + edit.replacement + acc.slice(edit.end), open);
        tagEdits.push({ start: el.start, end: el.openEnd, text: nextOpen });
      }
    }

    targetParts.set('[Content_Types].xml', encoder.encode(types));
    if (targetParts.has(relsPath) || copiedMediaRelByPart.size > 0 || copiedLinkRelByTarget.size > 0) {
      targetParts.set(relsPath, encoder.encode(relsXml));
    }

    const updatedXml = tagEdits
      .sort((a, b) => b.start - a.start)
      .reduce((acc, edit) => acc.slice(0, edit.start) + edit.text + acc.slice(edit.end), sliceXml);
    return { xml: updatedXml, mediaHashes };
  })();
}

/**
 * Import top-level paragraph and table blocks from `sourceDocx` (`sourceRange`) into `targetParts`.
 * Fails closed on tracked changes, comments, footnotes, legacy VML/OLE objects, or unsafe relationships.
 */
export async function importDocxBlocks(options: {
  targetParts: Map<string, Uint8Array>;
  targetDocumentXml: string;
  existingExtraXml?: string;
  reservedBookmarkIds?: ReadonlySet<number>;
  at: string;
  position: 'before' | 'after';
  sourceDocx: Uint8Array;
  sourceRange: { from: string; to: string };
  pendingImages?: boolean;
  copySeal?: { name: string; id: number };
}): Promise<{ compiledXml: string; mediaHashes: string[]; importedBlockCount: number }> {
  const { sourceParts, sourceDocXml, sourceDocNs, selectedBlocks, rawSliceXml } = await resolveBlockSlice(
    options.sourceDocx,
    options.sourceRange,
  );
  const sourceDocRootNs = sourceDocNs.prefixes;
  const targetDocRootNs = rootXmlns(options.targetDocumentXml, 'document');

  let sliceXml = stripParagraphSectionBreaks(rawSliceXml);
  assertSupportedSliceXml(sliceXml, sourceDocNs);

  const sourceRelsPath = 'word/_rels/document.xml.rels';
  const sourceRels = sourceParts.has(sourceRelsPath)
    ? parseRelsMap(decoder.decode(sourceParts.get(sourceRelsPath)!))
    : new Map<string, ParsedRelationship>();

  const relResult = await rewriteSliceRelationships(
    sliceXml,
    sourceDocNs,
    sourceRels,
    sourceParts,
    options.targetParts,
  );
  sliceXml = relResult.xml;

  // Compute closed dependency set of styles + numbering referenced by the slice.
  const sourceStylesPath = findPartViaRels(sourceParts, sourceRels, '/styles', 'word/styles.xml');
  const sourceStylesXml = sourceStylesPath ? decoder.decode(sourceParts.get(sourceStylesPath)!) : '';
  const sourceStylesNs = parseRootXmlns(sourceStylesXml, 'styles');
  const sourceStylesRootNs = sourceStylesNs.prefixes;
  const sourceStyleMap = indexSourceStyles(sourceStylesXml);
  const sourceNumberingPath = findPartViaRels(sourceParts, sourceRels, '/numbering', 'word/numbering.xml');
  const sourceNumberingXml = sourceNumberingPath ? decoder.decode(sourceParts.get(sourceNumberingPath)!) : '';
  const sourceNumberingNs = parseRootXmlns(sourceNumberingXml, 'numbering');
  const sourceNumberingRootNs = sourceNumberingNs.prefixes;
  const sourceNumbering = indexSourceNumbering(sourceNumberingXml);

  const defaultParagraphStyle = [...sourceStyleMap.values()].find(s => s.type === 'paragraph' && s.isDefault);
  const defaultTableStyle = [...sourceStyleMap.values()].find(s => s.type === 'table' && s.isDefault);
  const defaultCharacterStyle = [...sourceStyleMap.values()].find(s => s.type === 'character' && s.isDefault);
  const { pPrInner, rPrInner } = extractSourceDocDefaults(sourceStylesXml, sourceStylesNs, defaultCharacterStyle);

  const sliceElements = xmlElements(sliceXml);
  const sliceChildren = elementChildren(sliceElements);
  const knownSourceStyleIds = new Set(sourceStyleMap.keys());
  let hasUnstyledParagraph = false;
  let hasUnstyledTable = false;
  for (let idx = 0; idx < sliceElements.length; idx++) {
    const el = sliceElements[idx];
    if (el.name === 'w:p' && !hasUnstyledParagraph) {
      if (!hasDirectStyleChild(sliceXml, sliceElements, sliceChildren, idx, 'w:pPr', 'w:pStyle', knownSourceStyleIds).hasStyle) {
        hasUnstyledParagraph = true;
      }
    } else if (el.name === 'w:tbl' && !hasUnstyledTable) {
      if (!hasDirectStyleChild(sliceXml, sliceElements, sliceChildren, idx, 'w:tblPr', 'w:tblStyle', knownSourceStyleIds).hasStyle) {
        hasUnstyledTable = true;
      }
    }
    if (hasUnstyledParagraph && hasUnstyledTable) break;
  }

  const visitedStyles = new Set<string>();
  const styleQueue = extractValRefs(sliceXml, 'w:pStyle')
    .concat(extractValRefs(sliceXml, 'w:rStyle'))
    .concat(extractValRefs(sliceXml, 'w:tblStyle'));
  const sourceStyleByNameLower = new Map<string, string>();
  const sourceStyleByIdLower = new Map<string, string>();
  for (const style of sourceStyleMap.values()) {
    if (style.name && !sourceStyleByNameLower.has(style.name.toLowerCase())) {
      sourceStyleByNameLower.set(style.name.toLowerCase(), style.id);
    }
    if (!sourceStyleByIdLower.has(style.id.toLowerCase())) {
      sourceStyleByIdLower.set(style.id.toLowerCase(), style.id);
    }
  }
  for (const styleArg of extractStyleRefArgs(sliceXml)) {
    const key = styleArg.toLowerCase();
    const resolvedId = sourceStyleByNameLower.get(key) ?? sourceStyleByIdLower.get(key);
    if (resolvedId) styleQueue.push(resolvedId);
  }
  if (hasUnstyledParagraph && defaultParagraphStyle) styleQueue.push(defaultParagraphStyle.id);
  if (hasUnstyledTable && defaultTableStyle) styleQueue.push(defaultTableStyle.id);

  const visitedNums = new Set<string>();
  const numQueue = extractValRefs(sliceXml, 'w:numId', true);
  const neededAbstractNumIds: string[] = [];
  const seenAbstractNumIds = new Set<string>();
  const safeNumXmlById = new Map<string, { abstractNumId: string; xml: string }>();

  while (styleQueue.length > 0 || numQueue.length > 0) {
    while (styleQueue.length > 0) {
      const styleId = styleQueue.shift()!;
      if (visitedStyles.has(styleId)) continue;
      const style = sourceStyleMap.get(styleId);
      if (!style) continue;
      assertSafeStyleFragment(style.xml, sourceStylesNs);
      visitedStyles.add(styleId);
      for (const dep of style.deps) styleQueue.push(dep);
      for (const numId of style.numIds) numQueue.push(numId);
    }
    while (numQueue.length > 0) {
      const numId = numQueue.shift()!;
      if (visitedNums.has(numId)) continue;
      const num = sourceNumbering.nums.get(numId);
      if (!num) {
        throw new Error(`原 Word 块引用的编号（w:numId="${numId}"）在 word/numbering.xml 中缺失，拒绝导入；请清理源文件或改用 mode: "markdown"`);
      }
      if (!num.abstractNumId) {
        throw new Error(`原 Word 编号「${numId}」缺少 w:abstractNumId 定义，拒绝导入；请改用 mode: "markdown"`);
      }
      const abstractXml = sourceNumbering.abstractNums.get(num.abstractNumId);
      if (!abstractXml) {
        throw new Error(`原 Word 编号「${numId}」引用的 abstractNum（${num.abstractNumId}）缺失，拒绝导入；请改用 mode: "markdown"`);
      }
      visitedNums.add(numId);
      const numDeps = assertSafeNumberingFragment(num.xml, sourceNumberingNs);
      const absDeps = assertSafeNumberingFragment(abstractXml, sourceNumberingNs);
      const numStyleLinks = [...numDeps.numStyleLinks, ...absDeps.numStyleLinks];
      for (const linkedId of numStyleLinks) {
        const linkedStyle = sourceStyleMap.get(linkedId);
        if (
          !linkedStyle ||
          linkedStyle.numIds.length === 0 ||
          linkedStyle.numIds.some(id => !sourceNumbering.nums.has(id))
        ) {
          throw new Error(
            `原 Word 编号定义引用的编号样式「${linkedId}」缺失或无法解析，拒绝导入；请改用 mode: "markdown"`,
          );
        }
      }
      for (const sDep of [...numDeps.pStyles, ...absDeps.pStyles, ...numStyleLinks, ...numDeps.styleLinks, ...absDeps.styleLinks]) {
        styleQueue.push(sDep);
      }
      safeNumXmlById.set(numId, { abstractNumId: num.abstractNumId, xml: num.xml });
      if (!seenAbstractNumIds.has(num.abstractNumId)) {
        seenAbstractNumIds.add(num.abstractNumId);
        neededAbstractNumIds.push(num.abstractNumId);
      }
    }
  }

  const targetRelsPath = 'word/_rels/document.xml.rels';
  const targetRels = options.targetParts.has(targetRelsPath)
    ? parseRelsMap(decoder.decode(options.targetParts.get(targetRelsPath)!))
    : new Map<string, ParsedRelationship>();
  const existingTargetStylesPath = findPartViaRels(options.targetParts, targetRels, '/styles', 'word/styles.xml');
  const existingTargetStylesXml = existingTargetStylesPath
    ? decoder.decode(options.targetParts.get(existingTargetStylesPath)!)
    : '';
  const existingTargetStylesPreview = indexSourceStyles(existingTargetStylesXml);
  const sourceHash8 = sha256Hex(options.sourceDocx).slice(0, 8);
  let stylePrefix = `SealCopy_${sourceHash8}_`;
  if (
    visitedNums.size > 0 &&
    [...visitedStyles].some(id => existingTargetStylesPreview.has(`${stylePrefix}${id}`))
  ) {
    let seq = 2;
    while (
      [...visitedStyles].some(id =>
        existingTargetStylesPreview.has(`SealCopy_${sourceHash8}_n${seq}_${id}`),
      ) ||
      existingTargetStylesPreview.has(`SealCopy_${sourceHash8}_n${seq}___DocDefaults`)
    ) {
      seq++;
    }
    stylePrefix = `SealCopy_${sourceHash8}_n${seq}_`;
  }
  const numberingStyleTagSet = new Set(['w:pStyle', 'w:numStyleLink', 'w:styleLink']);
  const numIdMap = new Map<string, string>();
  if (visitedNums.size > 0) {
    const targetNumbering = ensureTargetPartWithRels(
      options.targetParts,
      'word/_rels/document.xml.rels',
      '/numbering',
      'word/numbering.xml',
      'numbering.xml',
      `${RELATIONSHIPS_NS}/numbering`,
      NUMBERING_MIME,
      '<w:numbering xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"></w:numbering>',
    );
    const targetNumberingXml = decoder.decode(options.targetParts.get(targetNumbering.partPath)!);
    const targetNumberingNs = rootXmlns(targetNumberingXml, 'numbering');
    const targetNumberingIndex = indexSourceNumbering(targetNumberingXml);
    let nextAbstractId =
      Math.max(0, ...[...targetNumberingIndex.abstractNums.keys()].map(Number).filter(Number.isFinite)) + 1;
    let nextNumId =
      Math.max(0, ...[...targetNumberingIndex.nums.keys()].map(Number).filter(Number.isFinite)) + 1;

    const abstractIdMap = new Map<string, string>();
    const clonedAbstracts: string[] = [];
    for (const origAbsId of neededAbstractNumIds) {
      const newAbsId = String(nextAbstractId++);
      abstractIdMap.set(origAbsId, newAbsId);
      let absXml = sourceNumbering.abstractNums.get(origAbsId)!;
      absXml = absXml.replace(
        /\bw:abstractNumId\s*=\s*(["'])[^"']*\1/,
        `w:abstractNumId="${newAbsId}"`,
      );
      absXml = rewriteValRefs(absXml, numberingStyleTagSet, (_name, oldStyle) =>
        visitedStyles.has(oldStyle) ? `${stylePrefix}${oldStyle}` : null,
      );
      clonedAbstracts.push(injectMissingXmlnsOnRoot(absXml, targetNumberingNs, sourceNumberingRootNs));
    }

    const clonedNums: string[] = [];
    for (const origNumId of visitedNums) {
      const newNumId = String(nextNumId++);
      numIdMap.set(origNumId, newNumId);
      const entry = safeNumXmlById.get(origNumId)!;
      let numXml = entry.xml.replace(/\bw:numId\s*=\s*(["'])[^"']*\1/, `w:numId="${newNumId}"`);
      numXml = rewriteValRefs(numXml, new Set(['w:abstractNumId']), () => abstractIdMap.get(entry.abstractNumId)!);
      numXml = rewriteValRefs(numXml, numberingStyleTagSet, (_name, oldStyle) =>
        visitedStyles.has(oldStyle) ? `${stylePrefix}${oldStyle}` : null,
      );
      clonedNums.push(injectMissingXmlnsOnRoot(numXml, targetNumberingNs, sourceNumberingRootNs));
    }

    options.targetParts.set(
      targetNumbering.partPath,
      encoder.encode(insertNumberingFragments(targetNumberingXml, clonedAbstracts, clonedNums)),
    );
  }

  const hasSyntheticDocDefaults = pPrInner.trim().length > 0 || rPrInner.trim().length > 0;
  const docDefaultsStyleId = `${stylePrefix}__DocDefaults`;
  if (visitedStyles.size > 0 || hasSyntheticDocDefaults) {
    const targetStyles = ensureTargetPartWithRels(
      options.targetParts,
      'word/_rels/document.xml.rels',
      '/styles',
      'word/styles.xml',
      'styles.xml',
      `${RELATIONSHIPS_NS}/styles`,
      STYLES_MIME,
      '<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"></w:styles>',
    );
    let targetStylesXml = decoder.decode(options.targetParts.get(targetStyles.partPath)!);
    const targetStylesRoot = xmlElements(targetStylesXml).find(el => el.parent === null && el.name === 'w:styles');
    if (!targetStylesRoot) throw new Error('目标文档 word/styles.xml 缺少 w:styles 根元素');
    if (targetStylesRoot.openEnd === targetStylesRoot.end) {
      const open = targetStylesXml.slice(targetStylesRoot.start, targetStylesRoot.openEnd).replace(/\s*\/>$/, '>');
      targetStylesXml =
        targetStylesXml.slice(0, targetStylesRoot.start) + `${open}</w:styles>` + targetStylesXml.slice(targetStylesRoot.end);
    }
    const targetStylesRootNs = rootXmlns(targetStylesXml, 'styles');
    const existingTargetStyles = indexSourceStyles(targetStylesXml);
    const parsedSourceStyles = wordStyles(sourceStylesXml);

    const resolveChainHeadingLevel = (styleId: string): number => {
      const chain = styleChain(parsedSourceStyles, styleId, 'paragraph');
      for (let i = chain.length - 1; i >= 0; i--) {
        if (chain[i].outlineLevel !== undefined) {
          return chain[i].outlineLevel === 9 ? 0 : chain[i].outlineLevel! + 1;
        }
      }
      for (let i = chain.length - 1; i >= 0; i--) {
        const m = /^(?:heading|标题)\s*([1-9])$/i.exec(chain[i].name ?? chain[i].id);
        if (m) return Number(m[1]);
      }
      return parsedSourceStyles.defaultOutline !== undefined && parsedSourceStyles.defaultOutline !== 9
        ? parsedSourceStyles.defaultOutline + 1
        : 0;
    };

    const clonedStyles: string[] = [];
    if (hasSyntheticDocDefaults && !existingTargetStyles.has(docDefaultsStyleId)) {
      const defaultsXml =
        `<w:style w:type="paragraph" w:styleId="${escapeXml(docDefaultsStyleId)}">` +
        `<w:name w:val="${escapeXml(docDefaultsStyleId)}"/>` +
        `${pPrInner.trim() ? `<w:pPr>${pPrInner}</w:pPr>` : ''}` +
        `${rPrInner.trim() ? `<w:rPr>${rPrInner}</w:rPr>` : ''}` +
        '</w:style>';
      clonedStyles.push(injectMissingXmlnsOnRoot(defaultsXml, targetStylesRootNs, sourceStylesRootNs));
    }

    for (const origId of visitedStyles) {
      const newStyleId = `${stylePrefix}${origId}`;
      if (existingTargetStyles.has(newStyleId)) continue;
      const sourceStyle = sourceStyleMap.get(origId)!;
      const resolvedLevel = sourceStyle.type === 'paragraph' ? resolveChainHeadingLevel(origId) : 0;
      clonedStyles.push(
        cloneStyleElement(
          sourceStyle.xml,
          sourceStyle,
          newStyleId,
          stylePrefix,
          visitedStyles,
          numIdMap,
          resolvedLevel,
          targetStylesRootNs,
          sourceStylesRootNs,
          hasSyntheticDocDefaults ? docDefaultsStyleId : undefined,
        ),
      );
    }

    if (clonedStyles.length > 0) {
      const closeAt = xmlElements(targetStylesXml).find(el => el.parent === null && el.name === 'w:styles')!.closeStart;
      targetStylesXml = targetStylesXml.slice(0, closeAt) + clonedStyles.join('') + targetStylesXml.slice(closeAt);
      options.targetParts.set(targetStyles.partPath, encoder.encode(targetStylesXml));
    }
  }

  sliceXml = rewriteValRefs(sliceXml, new Set(['w:pStyle', 'w:rStyle', 'w:tblStyle']), (_elName, oldVal) =>
    visitedStyles.has(oldVal) ? `${stylePrefix}${oldVal}` : null,
  );

  const implicitParagraphStyleId =
    defaultParagraphStyle && visitedStyles.has(defaultParagraphStyle.id)
      ? `${stylePrefix}${defaultParagraphStyle.id}`
      : hasSyntheticDocDefaults
        ? docDefaultsStyleId
        : undefined;
  const implicitTableStyleId =
    defaultTableStyle && visitedStyles.has(defaultTableStyle.id)
      ? `${stylePrefix}${defaultTableStyle.id}`
      : undefined;
  sliceXml = injectImplicitBlockStyles(sliceXml, implicitParagraphStyleId, implicitTableStyleId);

  sliceXml = rewriteValRefs(sliceXml, new Set(['w:numId']), (_elName, oldVal) => {
    if (oldVal === '0') return '0';
    const mapped = numIdMap.get(oldVal);
    if (!mapped) {
      throw new Error(`原 Word 块引用的编号（w:numId="${oldVal}"）未能映射，拒绝导入；请清理源文件或改用 mode: "markdown"`);
    }
    return mapped;
  });

  // Clean orphaned paired markers, verify internal hyperlink targets stay inside the slice,
  // and rename any inherited _Seal_* bookmarks from the source doc.
  sliceXml = removeOrphanMarkers(sliceXml).xml;
  const sliceBookmarkNamesLower = new Set(
    [...collectBookmarkNames(sliceXml)].map(name => name.toLowerCase()),
  );
  const checkedInternalHyperlinkAnchors = validateInternalHyperlinkAnchors(
    sliceXml,
    sourceDocNs,
    sliceBookmarkNamesLower,
  );
  const usedBookmarkNames = collectBookmarkNames(options.targetDocumentXml);
  if (options.existingExtraXml) collectBookmarkNames(options.existingExtraXml, usedBookmarkNames);
  if (options.copySeal?.name) usedBookmarkNames.add(options.copySeal.name);
  collectBookmarkNames(sliceXml, usedBookmarkNames);
  const sealRenamed = renameSealBookmarksInFragment(sliceXml, 'word/document.xml', usedBookmarkNames);
  sliceXml = sealRenamed.xml;

  // Remap all internal identities against target document + earlier edits in this batch.
  const bookmarkNameMap = new Map<string, string>();
  const identities: RowIdentities = {
    drawing: 1,
    anchor: 1,
    usedDrawings: new Set<number>(),
    usedAnchors: new Set<number>(),
    names: new Set<string>(),
    markers: new Set<number>(),
    bookmarkNameMap,
  };
  reserveCopiedIdentities(options.targetDocumentXml, identities);
  if (options.existingExtraXml) reserveCopiedIdentities(options.existingExtraXml, identities);
  if (options.reservedBookmarkIds) {
    for (const id of options.reservedBookmarkIds) identities.markers!.add(id);
  }
  if (options.copySeal) {
    identities.markers!.add(options.copySeal.id);
    identities.names!.add(options.copySeal.name);
  }
  sliceXml = remapCopiedIdentities(sliceXml, identities);
  sliceXml = renameImportedDocPrNames(sliceXml);

  const bookmarkRenameByLower = new Map<string, string>();
  for (const [oldName, newName] of bookmarkNameMap) {
    bookmarkRenameByLower.set(oldName.toLowerCase(), newName);
  }
  for (const item of sealRenamed.renamed) {
    const finalName = bookmarkNameMap.get(item.after) ?? item.after;
    bookmarkRenameByLower.set(item.before.toLowerCase(), finalName);
  }
  sliceXml = rewriteInternalHyperlinkAnchors(
    sliceXml,
    sourceDocNs,
    checkedInternalHyperlinkAnchors,
    bookmarkRenameByLower,
  );
  const styleRenameByLower = new Map<string, string>();
  for (const origId of visitedStyles) {
    const sourceStyle = sourceStyleMap.get(origId);
    if (!sourceStyle) continue;
    const renamed = `${stylePrefix}${sourceStyle.name ?? origId}`;
    styleRenameByLower.set(origId.toLowerCase(), renamed);
    if (sourceStyle.name) {
      styleRenameByLower.set(sourceStyle.name.toLowerCase(), renamed);
    }
  }
  sliceXml = rewriteFieldBookmarkRefs(sliceXml, bookmarkRenameByLower, styleRenameByLower);

  if (options.pendingImages) {
    sliceXml = injectPendingLabelsForImages(sliceXml);
  }

  // Inject missing namespace declarations onto each imported top-level block for standalone XML validity.
  const blockNodes = parseDocumentBody(`<w:document><w:body>${sliceXml}</w:body></w:document>`).blocks;
  const injectedBlocks = blockNodes.map(block => injectMissingXmlnsOnRoot(block.xml, targetDocRootNs, sourceDocRootNs));
  sliceXml = injectedBlocks.join('');

  if (options.position === 'after' && isCellEdgeBlock(options.targetDocumentXml, options.at, 'last')) {
    sliceXml = terminateCellBlocks(sliceXml);
  }
  if (options.position === 'before' && isCellEdgeBlock(options.targetDocumentXml, options.at, 'first')) {
    sliceXml = startCellBlocks(sliceXml);
  }
  if (options.copySeal) {
    sliceXml = `<w:bookmarkStart w:id="${options.copySeal.id}" w:name="${options.copySeal.name}"/>${sliceXml}<w:bookmarkEnd w:id="${options.copySeal.id}"/>`;
  }

  return {
    compiledXml: sliceXml,
    mediaHashes: relResult.mediaHashes,
    importedBlockCount: selectedBlocks.length,
  };
}
