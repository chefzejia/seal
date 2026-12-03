import { resolveRelationshipTarget } from './package-structure.js';
import { elementChildren, xmlAttributes, xmlElements, type XmlElement } from './xml.js';

export interface WordStyle {
  id: string;
  type: string;
  parent?: string;
  name?: string;
  outlineLevel?: number;
  hidden?: boolean;
  isDefault: boolean;
}

export interface IndexedWordStyle extends WordStyle {
  elementIndex: number;
  pPrIndex: number;
  rPrIndex: number;
  tblPrIndex: number;
  trPrIndex: number;
  tcPrIndex: number;
}

export interface WordStyles {
  styles: ReadonlyMap<string, WordStyle>;
  defaultParagraph?: string;
  defaultCharacter?: string;
  defaultOutline?: number;
  defaultHidden: boolean;
}

export interface WordStyleIndex {
  xml: string;
  elements: readonly XmlElement[];
  children: readonly (readonly number[])[];
  byTypeAndId: ReadonlyMap<string, IndexedWordStyle>;
  styles: ReadonlyMap<string, IndexedWordStyle>;
  defaultStyleIdByType: ReadonlyMap<string, string>;
  defaultParagraph?: string;
  defaultCharacter?: string;
  defaultPPrIndex: number;
  defaultRPrIndex: number;
  defaultOutline?: number;
  defaultHidden: boolean;
}

const ON_FLAG = (value: string | undefined): boolean =>
  value === undefined || ['1', 'true', 'on'].includes(value.toLowerCase());

const IS_DEFAULT_ATTR = (value: string | undefined): boolean =>
  ['1', 'true', 'on'].includes((value ?? '').toLowerCase());

function typeKey(type: string, id: string): string {
  return `${type}\0${id}`;
}

export function childElementIndex(
  elements: readonly XmlElement[],
  children: readonly (readonly number[])[],
  parentIndex: number,
  name: string,
): number {
  if (parentIndex < 0) return -1;
  for (const childIdx of children[parentIndex]) {
    if (elements[childIdx].name === name) return childIdx;
  }
  return -1;
}

/** Parse `<w:styles>` once into an immutable index of styles, defaults, and direct property nodes. */
export function parseWordStyleIndex(stylesXml = ''): WordStyleIndex {
  if (!stylesXml) {
    return {
      xml: '',
      elements: [],
      children: [],
      byTypeAndId: new Map(),
      styles: new Map(),
      defaultStyleIdByType: new Map(),
      defaultPPrIndex: -1,
      defaultRPrIndex: -1,
      defaultHidden: false,
    };
  }
  const elements = xmlElements(stylesXml);
  const children = elementChildren(elements);
  const byTypeAndId = new Map<string, IndexedWordStyle>();
  const styles = new Map<string, IndexedWordStyle>();
  const defaultStyleIdByType = new Map<string, string>();
  const child = (parent: number, name: string) =>
    childElementIndex(elements, children, parent, name);
  const valAttr = (index: number): string | undefined =>
    index < 0 ? undefined : xmlAttributes(stylesXml, elements[index]).get('w:val');
  const parseLevel = (index: number): number | undefined => {
    const val = valAttr(index);
    return val !== undefined && /^[0-9]$/.test(val) ? Number(val) : undefined;
  };

  const root = elements.findIndex(element => element.name === 'w:styles');
  let defaultParagraph: string | undefined;
  let defaultCharacter: string | undefined;

  if (root >= 0) {
    for (const index of children[root]) {
      const element = elements[index];
      if (element.name !== 'w:style') continue;
      const attrs = xmlAttributes(stylesXml, element);
      const id = attrs.get('w:styleId');
      if (!id) continue;
      const type = attrs.get('w:type') ?? 'paragraph';
      const pPrIndex = child(index, 'w:pPr');
      const rPrIndex = child(index, 'w:rPr');
      const vanishIndex = child(rPrIndex, 'w:vanish');
      const isDefault = IS_DEFAULT_ATTR(attrs.get('w:default'));
      const entry: IndexedWordStyle = {
        id,
        type,
        parent: valAttr(child(index, 'w:basedOn')),
        name: valAttr(child(index, 'w:name')),
        outlineLevel: parseLevel(child(pPrIndex, 'w:outlineLvl')),
        hidden: vanishIndex < 0 ? undefined : ON_FLAG(valAttr(vanishIndex)),
        isDefault,
        elementIndex: index,
        pPrIndex,
        rPrIndex,
        tblPrIndex: child(index, 'w:tblPr'),
        trPrIndex: child(index, 'w:trPr'),
        tcPrIndex: child(index, 'w:tcPr'),
      };
      byTypeAndId.set(typeKey(type, id), entry);
      styles.set(id, entry);
      if (isDefault) {
        if (!defaultStyleIdByType.has(type)) defaultStyleIdByType.set(type, id);
        if (type === 'paragraph') defaultParagraph = id;
        if (type === 'character') defaultCharacter = id;
      }
    }
  }

  const defaults = child(root, 'w:docDefaults');
  const defaultPPrIndex = child(child(defaults, 'w:pPrDefault'), 'w:pPr');
  const defaultRPrIndex = child(child(defaults, 'w:rPrDefault'), 'w:rPr');
  const defaultVanishIndex = child(defaultRPrIndex, 'w:vanish');

  return {
    xml: stylesXml,
    elements,
    children,
    byTypeAndId,
    styles,
    defaultStyleIdByType,
    defaultParagraph,
    defaultCharacter,
    defaultPPrIndex,
    defaultRPrIndex,
    defaultOutline: parseLevel(child(defaultPPrIndex, 'w:outlineLvl')),
    defaultHidden:
      defaultVanishIndex >= 0 && ON_FLAG(valAttr(defaultVanishIndex)),
  };
}

/** Walk same-type `w:basedOn` chain from most-general ancestor to `id`. */
export function resolveStyleChain(
  index: WordStyleIndex,
  id: string | undefined,
  type: string,
  options?: { onCycle?: 'throw' | 'break' },
): IndexedWordStyle[] {
  const result: IndexedWordStyle[] = [];
  const seen = new Set<string>();
  const onCycle = options?.onCycle ?? 'throw';
  let current = id;
  while (current) {
    if (seen.has(current)) {
      if (onCycle === 'break') break;
      throw new Error(`样式继承循环：${current}`);
    }
    seen.add(current);
    const style = index.byTypeAndId.get(typeKey(type, current));
    if (!style) break;
    result.unshift(style);
    current = style.parent;
  }
  return result;
}

export function wordStyles(stylesXml = ''): WordStyles {
  const parsed = parseWordStyleIndex(stylesXml);
  return {
    styles: parsed.styles,
    defaultParagraph: parsed.defaultParagraph,
    defaultCharacter: parsed.defaultCharacter,
    defaultOutline: parsed.defaultOutline,
    defaultHidden: parsed.defaultHidden,
  };
}

/** A missing or differently typed parent does not participate in OOXML style inheritance. */
export function styleChain(styles: WordStyles, id: string | undefined, type: string): WordStyle[] {
  const result: WordStyle[] = [];
  const seen = new Set<string>();
  let current = id;
  while (current) {
    if (seen.has(current)) throw new Error(`样式继承循环：${current}`);
    seen.add(current);
    const style = styles.styles.get(current);
    if (!style || style.type !== type) break;
    result.unshift(style);
    current = style.parent;
  }
  return result;
}

const HEADING_STYLE_LEVEL_PATTERN = /^(?:heading|标题)\s*([1-9])$/i;

/** Resolve outline heading level (1–9, or 0 for body text) from a base-to-derived style chain. */
export function styleResolvedHeadingLevel(
  chain: readonly WordStyle[],
  defaults?: number,
): number {
  for (let i = chain.length - 1; i >= 0; i--) {
    const level = chain[i].outlineLevel;
    if (level !== undefined) return level === 9 ? 0 : level + 1;
  }
  for (let i = chain.length - 1; i >= 0; i--) {
    const match = HEADING_STYLE_LEVEL_PATTERN.exec(chain[i].name ?? chain[i].id);
    if (match) return Number(match[1]);
  }
  return defaults !== undefined && defaults !== 9 ? defaults + 1 : 0;
}

/** Resolve document styles XML via `word/_rels/document.xml.rels` with `word/styles.xml` fallback. */
export function resolveStylesPartXml(
  parts: ReadonlyMap<string, Uint8Array>,
  options?: { strictMissingRel?: boolean },
): string {
  const decoder = new TextDecoder('utf-8', { fatal: true });
  const relsBytes = parts.get('word/_rels/document.xml.rels');
  if (relsBytes) {
    const relsXml = decoder.decode(relsBytes);
    for (const el of xmlElements(relsXml)) {
      if (el.name.split(':').pop() !== 'Relationship') continue;
      const attrs = xmlAttributes(relsXml, el);
      if (attrs.get('TargetMode') === 'External') continue;
      const type = attrs.get('Type') ?? '';
      const target = attrs.get('Target');
      if (type.endsWith('/relationships/styles') && target) {
        const resolved = resolveRelationshipTarget('word/', target);
        const bytes = parts.get(resolved);
        if (!bytes) {
          if (options?.strictMissingRel) {
            throw new Error(`缺失样式部件：${resolved}`);
          }
          return '';
        }
        return decoder.decode(bytes);
      }
    }
  }
  const fallback = parts.get('word/styles.xml');
  return fallback ? decoder.decode(fallback) : '';
}
