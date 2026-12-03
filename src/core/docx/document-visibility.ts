import { resolveRelationshipTarget } from "./package-structure.js";
import {
  childElementIndex,
  parseWordStyleIndex,
  resolveStyleChain,
  styleChain,
  styleResolvedHeadingLevel,
  type WordStyle,
  type WordStyles,
} from "./styles.js";
import { elementChildren, unescapeXml, xmlAttributes, xmlElements } from "./xml.js";
import { sha256Hex } from "./zip.js";

const HEADING_STYLE_LEVEL_PATTERN = /^(?:heading|标题)\s*([1-9])$/i;

export interface VisibleBodyParagraphInfo {
  text: string;
  start: number;
  end: number;
  headingLevel: number;
  inTable: boolean;
}

function paragraphHeadingLevel(
  docXml: string,
  elements: readonly ReturnType<typeof xmlElements>[number][],
  children: readonly number[][],
  paraIdx: number,
  styles: WordStyles | null,
  excludedSpans: readonly XmlSpan[] = [],
): number {
  const pPrIdx = activeChildrenOf(elements, children, paraIdx, excludedSpans).find(
    (childIdx) => elements[childIdx].name === "w:pPr",
  );
  let styleId: string | undefined;
  if (pPrIdx !== undefined) {
    const pPrChildren = activeChildrenOf(elements, children, pPrIdx, excludedSpans);
    const explicitIdx = pPrChildren.find(
      (childIdx) => elements[childIdx].name === "w:outlineLvl",
    );
    if (explicitIdx !== undefined) {
      const val = xmlAttributes(docXml, elements[explicitIdx]).get("w:val");
      return val !== undefined && /^[0-8]$/.test(val) ? Number(val) + 1 : 0;
    }
    const styleIdx = pPrChildren.find(
      (childIdx) => elements[childIdx].name === "w:pStyle",
    );
    if (styleIdx !== undefined) {
      styleId = xmlAttributes(docXml, elements[styleIdx]).get("w:val");
    }
  }
  if (!styles) {
    const match = styleId ? HEADING_STYLE_LEVEL_PATTERN.exec(styleId) : null;
    return match ? Number(match[1]) : 0;
  }
  const effectiveStyleId = styleId ?? styles.defaultParagraph;
  const level = styleResolvedHeadingLevel(
    styleChain(styles, effectiveStyleId, "paragraph"),
    styles.defaultOutline,
  );
  if (level > 0) return level;
  if (effectiveStyleId && !styles.styles.has(effectiveStyleId)) {
    const match = HEADING_STYLE_LEVEL_PATTERN.exec(effectiveStyleId);
    if (match) return Number(match[1]);
  }
  return 0;
}

export interface XmlSpan {
  start: number;
  end: number;
}

export interface AlternateContentProfile {
  excludedSpans: readonly XmlSpan[];
  projectedStylesXml: string;
}

function isSpanExcluded(
  start: number,
  end: number,
  excludedSpans: readonly XmlSpan[],
): boolean {
  for (const span of excludedSpans) {
    if (start >= span.start && end <= span.end) return true;
    if (span.start > start) break;
  }
  return false;
}

export function isOffsetExcluded(
  pos: number,
  excludedSpans: readonly XmlSpan[],
): boolean {
  for (const span of excludedSpans) {
    if (pos >= span.start && pos < span.end) return true;
    if (span.start > pos) break;
  }
  return false;
}

function mergeSortedSpans(spans: XmlSpan[]): XmlSpan[] {
  if (spans.length <= 1) return spans;
  spans.sort((a, b) => a.start - b.start || a.end - b.end);
  const merged: XmlSpan[] = [spans[0]];
  for (let i = 1; i < spans.length; i++) {
    const prev = merged[merged.length - 1];
    const cur = spans[i];
    if (cur.start <= prev.end) {
      if (cur.end > prev.end) prev.end = cur.end;
    } else {
      merged.push(cur);
    }
  }
  return merged;
}

const MC_NAMESPACE_URI =
  "http://schemas.openxmlformats.org/markup-compatibility/2006";
const MAX_ALTERNATE_CONTENT_URI_CLASSES = 8;
const MAX_ALTERNATE_CONTENT_PROFILES = 64;

type AlternateContentProfilesResult =
  | { kind: "ok"; profiles: AlternateContentProfile[] }
  | { kind: "error"; reason: string };

interface ParsedAltNode {
  altIdx: number;
  choices: Array<{ idx: number; requiredUris: string[] }>;
  fallbackIdx: number | null;
  allBranchIndices: number[];
}

type ParsedAltPartResult =
  | {
      kind: "ok";
      elements: ReturnType<typeof xmlElements>;
      altNodes: ParsedAltNode[];
    }
  | { kind: "error"; reason: string };

function parseAlternateContentPart(xml: string): ParsedAltPartResult {
  if (!xml) return { kind: "ok", elements: [], altNodes: [] };
  const elements = xmlElements(xml);
  const children = elementChildren(elements);
  const nsByElement = new Array<ReadonlyMap<string, string>>(elements.length);
  const rootNs = new Map<string, string>([
    ["xml", "http://www.w3.org/XML/1998/namespace"],
  ]);
  const buildScopes = (idx: number, parentNs: ReadonlyMap<string, string>): void => {
    const el = elements[idx];
    const attrs = xmlAttributes(xml, el);
    let ns: Map<string, string> | null = null;
    for (const [k, v] of attrs) {
      if (k === "xmlns") {
        if (!ns) ns = new Map(parentNs);
        if (v) ns.set("", v);
        else ns.delete("");
      } else if (k.startsWith("xmlns:")) {
        if (!ns) ns = new Map(parentNs);
        const prefix = k.slice(6);
        if (v) ns.set(prefix, v);
        else ns.delete(prefix);
      }
    }
    const effective = ns ?? parentNs;
    nsByElement[idx] = effective;
    for (const childIdx of children[idx]) {
      buildScopes(childIdx, effective);
    }
  };
  for (let i = 0; i < elements.length; i++) {
    if (elements[i].parent === null) {
      buildScopes(i, rootNs);
    }
  }

  const isMcElement = (idx: number, localName: string): boolean => {
    const name = elements[idx].name;
    const colon = name.indexOf(":");
    const prefix = colon < 0 ? "" : name.slice(0, colon);
    const local = colon < 0 ? name : name.slice(colon + 1);
    if (local !== localName) return false;
    const uri = nsByElement[idx]?.get(prefix);
    return uri === MC_NAMESPACE_URI || (uri === undefined && prefix === "mc");
  };

  const altNodes: ParsedAltNode[] = [];
  for (let i = 0; i < elements.length; i++) {
    if (!isMcElement(i, "AlternateContent")) continue;
    const choices: Array<{ idx: number; requiredUris: string[] }> = [];
    let fallbackIdx: number | null = null;
    const allBranchIndices: number[] = [];
    for (const childIdx of children[i]) {
      if (isMcElement(childIdx, "Choice")) {
        const reqAttr = xmlAttributes(xml, elements[childIdx]).get("Requires");
        const prefixes = (reqAttr ?? "").trim().split(/\s+/).filter(Boolean);
        if (prefixes.length === 0) {
          return {
            kind: "error",
            reason: "文档包含缺少有效 Requires 属性的 mc:Choice 分支，无法确定兼容渲染行为",
          };
        }
        const scope = nsByElement[childIdx];
        const resolvedSet = new Set<string>();
        for (const prefix of prefixes) {
          const uri = scope?.get(prefix);
          if (!uri) {
            return {
              kind: "error",
              reason: `mc:Choice 的 Requires 引用了未声明的命名空间前缀「${prefix}」，无法确定兼容渲染行为`,
            };
          }
          resolvedSet.add(uri);
        }
        choices.push({ idx: childIdx, requiredUris: [...resolvedSet] });
        allBranchIndices.push(childIdx);
      } else if (isMcElement(childIdx, "Fallback")) {
        if (fallbackIdx === null) fallbackIdx = childIdx;
        allBranchIndices.push(childIdx);
      }
    }
    if (allBranchIndices.length > 0) {
      altNodes.push({ altIdx: i, choices, fallbackIdx, allBranchIndices });
    }
  }
  return { kind: "ok", elements, altNodes };
}

function projectXmlByAlternateChoices(
  xml: string,
  elements: readonly ReturnType<typeof xmlElements>[number][],
  sortedAltIndices: readonly number[],
  chosenBranchByAltIdx: ReadonlyMap<number, number | null>,
): string {
  if (sortedAltIndices.length === 0) return xml;
  const renderRange = (rangeStart: number, rangeEnd: number): string => {
    if (rangeEnd <= rangeStart) return "";
    const out: string[] = [];
    let cursor = rangeStart;
    for (const altIdx of sortedAltIndices) {
      const altEl = elements[altIdx];
      if (altEl.end <= rangeStart) continue;
      if (altEl.start >= rangeEnd) break;
      if (altEl.start < cursor) continue;
      out.push(xml.slice(cursor, altEl.start));
      const chosenIdx = chosenBranchByAltIdx.get(altIdx) ?? null;
      if (chosenIdx !== null) {
        const chosenEl = elements[chosenIdx];
        out.push(renderRange(chosenEl.openEnd, chosenEl.closeStart));
      }
      cursor = altEl.end;
    }
    out.push(xml.slice(cursor, rangeEnd));
    return out.join("");
  };
  return renderRange(0, xml.length);
}

/**
 * Resolve ALL reachable OOXML Markup Compatibility (ECMA-376 Part 3 §10.2.1) consumer profiles
 * jointly across word/document.xml and word/styles.xml.
 * - Resolves every Choice/@Requires prefix against the Choice element's in-scope XML namespace URI.
 * - Shares a single consumer capability mask across both parts so incompatible cross-part branch
 *   combinations are never synthesized while every reachable consumer view is verified.
 * - Fails closed on missing/unbound Requires prefixes or when reachable profile combinations exceed
 *   the deterministic verification budget (never silently samples or truncates).
 */
export function alternateContentProfiles(
  docXml: string,
  stylesXml = "",
): AlternateContentProfilesResult {
  const docPart = parseAlternateContentPart(docXml);
  if (docPart.kind === "error") return docPart;
  const stylesPart = parseAlternateContentPart(stylesXml);
  if (stylesPart.kind === "error") return stylesPart;

  if (docPart.altNodes.length === 0 && stylesPart.altNodes.length === 0) {
    return {
      kind: "ok",
      profiles: [{ excludedSpans: [], projectedStylesXml: stylesXml }],
    };
  }

  const uriIncidence = new Map<string, number[]>();
  let globalChoiceSeq = 0;
  for (const part of [docPart, stylesPart]) {
    for (const alt of part.altNodes) {
      for (const choice of alt.choices) {
        const seq = globalChoiceSeq++;
        for (const uri of choice.requiredUris) {
          const list = uriIncidence.get(uri) ?? [];
          list.push(seq);
          uriIncidence.set(uri, list);
        }
      }
    }
  }

  // Exact algebraic compression: URIs that appear in the exact same set of Choice
  // elements are logically equivalent (every Choice requires ALL of its listed URIs).
  const classIdByUri = new Map<string, number>();
  const classSigToId = new Map<string, number>();
  for (const [uri, seqs] of uriIncidence) {
    const sig = seqs.join(",");
    let cid = classSigToId.get(sig);
    if (cid === undefined) {
      cid = classSigToId.size;
      classSigToId.set(sig, cid);
    }
    classIdByUri.set(uri, cid);
  }
  const classCount = classSigToId.size;
  if (classCount > MAX_ALTERNATE_CONTENT_URI_CLASSES) {
    return {
      kind: "error",
      reason: `文档包含 ${classCount} 组相互独立的 mc:AlternateContent 兼容命名空间能力（超过精确核验上限 ${MAX_ALTERNATE_CONTENT_URI_CLASSES}），无法保证所有 Word 版本下大纲与证据一致`,
    };
  }

  const compileAltNodes = (nodes: readonly ParsedAltNode[]) =>
    nodes.map((alt) => ({
      altIdx: alt.altIdx,
      choices: alt.choices.map((c) => {
        let reqMask = 0;
        for (const uri of c.requiredUris) {
          reqMask |= 1 << classIdByUri.get(uri)!;
        }
        return { idx: c.idx, reqMask };
      }),
      fallbackIdx: alt.fallbackIdx,
      allBranchIndices: alt.allBranchIndices,
    }));

  const docAltMasks = compileAltNodes(docPart.altNodes);
  const stylesAltMasks = compileAltNodes(stylesPart.altNodes);
  const sortedStylesAltIndices = stylesPart.altNodes
    .map((alt) => alt.altIdx)
    .sort((a, b) => stylesPart.elements[a].start - stylesPart.elements[b].start);

  const profiles: AlternateContentProfile[] = [];
  const seenProfileSigs = new Set<string>();
  const projectedStylesCache = new Map<string, string>();
  const totalMasks = 1 << classCount;
  for (let mask = 0; mask < totalMasks; mask++) {
    const excluded: XmlSpan[] = [];
    for (const alt of docAltMasks) {
      let chosen: number | null = null;
      for (const choice of alt.choices) {
        if ((mask & choice.reqMask) === choice.reqMask) {
          chosen = choice.idx;
          break;
        }
      }
      if (chosen === null) chosen = alt.fallbackIdx;
      for (const bIdx of alt.allBranchIndices) {
        if (bIdx !== chosen) {
          excluded.push({
            start: docPart.elements[bIdx].start,
            end: docPart.elements[bIdx].end,
          });
        }
      }
    }
    const merged = mergeSortedSpans(excluded);
    const docSig = merged.map((s) => `${s.start}:${s.end}`).join(",");

    const chosenStylesBranchByAltIdx = new Map<number, number | null>();
    const stylesSigParts: string[] = [];
    for (const alt of stylesAltMasks) {
      let chosen: number | null = null;
      for (const choice of alt.choices) {
        if ((mask & choice.reqMask) === choice.reqMask) {
          chosen = choice.idx;
          break;
        }
      }
      if (chosen === null) chosen = alt.fallbackIdx;
      chosenStylesBranchByAltIdx.set(alt.altIdx, chosen);
      stylesSigParts.push(`${alt.altIdx}:${chosen ?? -1}`);
    }
    const stylesSig = stylesSigParts.join(",");
    const profileSig = `${docSig}|${stylesSig}`;
    if (seenProfileSigs.has(profileSig)) continue;
    seenProfileSigs.add(profileSig);
    if (profiles.length >= MAX_ALTERNATE_CONTENT_PROFILES) {
      return {
        kind: "error",
        reason: `文档包含超过 ${MAX_ALTERNATE_CONTENT_PROFILES} 种可达的 mc:AlternateContent 兼容分支组合，无法完成全覆盖核验`,
      };
    }
    let projectedStylesXml = projectedStylesCache.get(stylesSig);
    if (projectedStylesXml === undefined) {
      projectedStylesXml = projectXmlByAlternateChoices(
        stylesXml,
        stylesPart.elements,
        sortedStylesAltIndices,
        chosenStylesBranchByAltIdx,
      );
      projectedStylesCache.set(stylesSig, projectedStylesXml);
    }
    profiles.push({ excludedSpans: merged, projectedStylesXml });
  }
  return { kind: "ok", profiles };
}

type TableStyleConditionType =
  | "wholeTable"
  | "band1Vert"
  | "band2Vert"
  | "band1Horz"
  | "band2Horz"
  | "firstRow"
  | "lastRow"
  | "firstCol"
  | "lastCol"
  | "nwCell"
  | "neCell"
  | "swCell"
  | "seCell";

const TABLE_CELL_CONDITION_ORDER: readonly Exclude<TableStyleConditionType, "wholeTable">[] = [
  "band1Vert",
  "band2Vert",
  "band1Horz",
  "band2Horz",
  "firstRow",
  "lastRow",
  "firstCol",
  "lastCol",
  "nwCell",
  "neCell",
  "swCell",
  "seCell",
];

const TABLE_CONDITION_SET = new Set<string>(["wholeTable", ...TABLE_CELL_CONDITION_ORDER]);

interface RunVisibilityProps {
  vanish?: boolean;
  webHidden?: boolean;
}

interface TableLookFlags {
  firstRow: boolean;
  lastRow: boolean;
  firstCol: boolean;
  lastCol: boolean;
  noHBand: boolean;
  noVBand: boolean;
}

interface TableStyleExtra {
  rowBandSize?: number;
  colBandSize?: number;
  tblLook?: TableLookFlags;
  conditions: ReadonlyMap<TableStyleConditionType, RunVisibilityProps>;
}

interface StyleVisibilityInfo {
  styles: WordStyles | null;
  defaultTable?: string;
  defaultVanish: boolean;
  defaultWebHidden: boolean;
  vanishByStyleId: ReadonlyMap<string, boolean>;
  webHiddenByStyleId: ReadonlyMap<string, boolean>;
  tableExtrasByStyleId: ReadonlyMap<string, TableStyleExtra>;
  hasAnyTableVisibility: boolean;
}

const isOffXmlVal = (val: string | undefined): boolean =>
  val !== undefined && ["0", "false", "off"].includes(val.toLowerCase());

const isTrueXmlAttr = (val: string | undefined): boolean =>
  val !== undefined && ["1", "true", "on"].includes(val.toLowerCase());

function parsePositiveIntVal(val: string | undefined): number | undefined {
  if (!val || !/^\d+$/.test(val)) return undefined;
  const n = Number(val);
  return Number.isSafeInteger(n) && n >= 1 ? n : undefined;
}

function parseTblLookElement(
  xml: string,
  el: ReturnType<typeof xmlElements>[number],
): TableLookFlags {
  const attrs = xmlAttributes(xml, el);
  const rawHex = attrs.get("w:val");
  const mask = rawHex ? Number.parseInt(rawHex, 16) : 0;
  const safeMask = Number.isFinite(mask) ? mask : 0;
  const readFlag = (attrName: string, bit: number): boolean => {
    const attrVal = attrs.get(attrName);
    return attrVal !== undefined ? !isOffXmlVal(attrVal) : (safeMask & bit) !== 0;
  };
  return {
    firstRow: readFlag("w:firstRow", 0x0020),
    lastRow: readFlag("w:lastRow", 0x0040),
    firstCol: readFlag("w:firstColumn", 0x0080),
    lastCol: readFlag("w:lastColumn", 0x0100),
    noHBand: readFlag("w:noHBand", 0x0200),
    noVBand: readFlag("w:noVBand", 0x0400),
  };
}

const CNF_BIT_ORDER: readonly TableStyleConditionType[] = [
  "firstRow",
  "lastRow",
  "firstCol",
  "lastCol",
  "band1Vert",
  "band2Vert",
  "band1Horz",
  "band2Horz",
  "neCell",
  "nwCell",
  "seCell",
  "swCell",
];

const CNF_ATTR_MAP: ReadonlyArray<readonly [string, TableStyleConditionType]> = [
  ["w:firstRow", "firstRow"],
  ["w:lastRow", "lastRow"],
  ["w:firstColumn", "firstCol"],
  ["w:lastColumn", "lastCol"],
  ["w:oddVBand", "band1Vert"],
  ["w:evenVBand", "band2Vert"],
  ["w:oddHBand", "band1Horz"],
  ["w:evenHBand", "band2Horz"],
  ["w:firstRowLastColumn", "neCell"],
  ["w:firstRowFirstColumn", "nwCell"],
  ["w:lastRowLastColumn", "seCell"],
  ["w:lastRowFirstColumn", "swCell"],
];

function parseCnfStyleElement(
  xml: string,
  el: ReturnType<typeof xmlElements>[number],
): Set<TableStyleConditionType> {
  const attrs = xmlAttributes(xml, el);
  const active = new Set<TableStyleConditionType>();
  const bits = attrs.get("w:val");
  if (bits) {
    for (let i = 0; i < CNF_BIT_ORDER.length && i < bits.length; i++) {
      if (bits[i] === "1") active.add(CNF_BIT_ORDER[i]);
    }
  }
  for (const [attrName, cond] of CNF_ATTR_MAP) {
    const val = attrs.get(attrName);
    if (val === undefined) continue;
    if (!isOffXmlVal(val)) active.add(cond);
    else active.delete(cond);
  }
  return active;
}


export type StyleVisibilityResult =
  | { kind: "ok"; visibility: StyleVisibilityInfo }
  | { kind: "error"; reason: string };


export function parseStyleVisibility(stylesXml: string): StyleVisibilityResult {
  if (!stylesXml) {
    return {
      kind: "ok",
      visibility: {
        styles: null,
        defaultVanish: false,
        defaultWebHidden: false,
        vanishByStyleId: new Map(),
        webHiddenByStyleId: new Map(),
        tableExtrasByStyleId: new Map(),
        hasAnyTableVisibility: false,
      },
    };
  }
  try {
    const styleIndex = parseWordStyleIndex(stylesXml);
    for (const style of styleIndex.byTypeAndId.values()) {
      resolveStyleChain(styleIndex, style.id, style.type, { onCycle: "throw" });
    }
    const styles: WordStyles = {
      styles: styleIndex.styles,
      defaultParagraph: styleIndex.defaultParagraph,
      defaultCharacter: styleIndex.defaultCharacter,
      defaultOutline: styleIndex.defaultOutline,
      defaultHidden: styleIndex.defaultHidden,
    };
    let defaultTable: string | undefined;
    let defaultVanish = false;
    let defaultWebHidden = false;
    let hasAnyTableVisibility = false;
    const vanishByStyleId = new Map<string, boolean>();
    const webHiddenByStyleId = new Map<string, boolean>();
    const tableExtrasByStyleId = new Map<string, TableStyleExtra>();
    const sElements = styleIndex.elements;
    const sChildren = styleIndex.children;
    const root = sElements.findIndex((el) => el.name === "w:styles");
    const findChild = (parent: number, name: string): number =>
      childElementIndex(sElements, sChildren, parent, name);
    const getVal = (idx: number): string | undefined =>
      idx < 0 ? undefined : xmlAttributes(stylesXml, sElements[idx]).get("w:val");
    const readRPrVisibility = (rPrIdx: number): RunVisibilityProps => {
      if (rPrIdx < 0) return {};
      const props: RunVisibilityProps = {};
      const vIdx = findChild(rPrIdx, "w:vanish");
      if (vIdx >= 0) props.vanish = !isOffXmlVal(getVal(vIdx));
      const whIdx = findChild(rPrIdx, "w:webHidden");
      if (whIdx >= 0) props.webHidden = !isOffXmlVal(getVal(whIdx));
      return props;
    };
    if (root >= 0) {
      for (const idx of sChildren[root]) {
        const el = sElements[idx];
        if (el.name === "w:style") {
          const attrs = xmlAttributes(stylesXml, el);
          const styleId = attrs.get("w:styleId");
          if (!styleId) continue;
          const styleType = attrs.get("w:type") ?? "paragraph";
          if (styleType === "table" && isTrueXmlAttr(attrs.get("w:default"))) {
            defaultTable = styleId;
          }
          const rProps = readRPrVisibility(findChild(idx, "w:rPr"));
          if (rProps.vanish !== undefined) vanishByStyleId.set(styleId, rProps.vanish);
          if (rProps.webHidden !== undefined) webHiddenByStyleId.set(styleId, rProps.webHidden);
          if (styleType === "table") {
            if (rProps.vanish !== undefined || rProps.webHidden !== undefined) {
              hasAnyTableVisibility = true;
            }
            const tblPrIdx = findChild(idx, "w:tblPr");
            const rowBandSize = parsePositiveIntVal(
              getVal(findChild(tblPrIdx, "w:tblStyleRowBandSize")),
            );
            const colBandSize = parsePositiveIntVal(
              getVal(findChild(tblPrIdx, "w:tblStyleColBandSize")),
            );
            const tblLookIdx = findChild(tblPrIdx, "w:tblLook");
            const tblLook =
              tblLookIdx >= 0 ? parseTblLookElement(stylesXml, sElements[tblLookIdx]) : undefined;
            const conditions = new Map<TableStyleConditionType, RunVisibilityProps>();
            for (const childIdx of sChildren[idx]) {
              if (sElements[childIdx].name !== "w:tblStylePr") continue;
              const condType = xmlAttributes(stylesXml, sElements[childIdx]).get("w:type");
              if (!condType || !TABLE_CONDITION_SET.has(condType)) continue;
              const condProps = readRPrVisibility(findChild(childIdx, "w:rPr"));
              if (condProps.vanish !== undefined || condProps.webHidden !== undefined) {
                conditions.set(condType as TableStyleConditionType, condProps);
                hasAnyTableVisibility = true;
              }
            }
            if (
              rowBandSize !== undefined ||
              colBandSize !== undefined ||
              tblLook !== undefined ||
              conditions.size > 0
            ) {
              tableExtrasByStyleId.set(styleId, {
                rowBandSize,
                colBandSize,
                tblLook,
                conditions,
              });
            }
          }
        } else if (el.name === "w:docDefaults") {
          const dProps = readRPrVisibility(findChild(findChild(idx, "w:rPrDefault"), "w:rPr"));
          if (dProps.vanish !== undefined) defaultVanish = dProps.vanish;
          if (dProps.webHidden !== undefined) defaultWebHidden = dProps.webHidden;
        }
      }
    }
    return {
      kind: "ok",
      visibility: {
        styles,
        defaultTable,
        defaultVanish,
        defaultWebHidden,
        vanishByStyleId,
        webHiddenByStyleId,
        tableExtrasByStyleId,
        hasAnyTableVisibility,
      },
    };
  } catch (error) {
    return {
      kind: "error",
      reason: error instanceof Error ? error.message : String(error),
    };
  }
}

interface CachedTableMeta {
  tblStyleId?: string;
  tblLook?: TableLookFlags;
  rowBandSize?: number;
  colBandSize?: number;
  rowIndexByTr: Map<number, number>;
  rowCount: number;
}

interface CachedRowMeta {
  colIndexByTc: Map<number, number>;
  colCount: number;
  gridBefore: number;
  gridAfter: number;
  trCnf?: Set<TableStyleConditionType>;
}

interface TableLayoutCache {
  tables: Map<number, CachedTableMeta>;
  rows: Map<number, CachedRowMeta>;
}

function isCompatWrapperName(name: string): boolean {
  const local = name.split(":").pop();
  return local === "AlternateContent" || local === "Choice" || local === "Fallback";
}

function activeChildrenOf(
  elements: readonly ReturnType<typeof xmlElements>[number][],
  children: readonly number[][],
  parentIdx: number,
  excludedSpans: readonly XmlSpan[],
): number[] {
  const result: number[] = [];
  const collect = (idx: number) => {
    for (const childIdx of children[idx]) {
      const child = elements[childIdx];
      if (isSpanExcluded(child.start, child.end, excludedSpans)) continue;
      if (isCompatWrapperName(child.name)) {
        collect(childIdx);
      } else {
        result.push(childIdx);
      }
    }
  };
  collect(parentIdx);
  return result;
}

function getCachedTableMeta(
  docXml: string,
  elements: readonly ReturnType<typeof xmlElements>[number][],
  children: readonly number[][],
  tblIdx: number,
  excludedSpans: readonly XmlSpan[],
  cache: TableLayoutCache,
): CachedTableMeta {
  const existing = cache.tables.get(tblIdx);
  if (existing) return existing;
  let tblStyleId: string | undefined;
  let tblLook: TableLookFlags | undefined;
  let rowBandSize: number | undefined;
  let colBandSize: number | undefined;
  const tblPrIdx = activeChildrenOf(elements, children, tblIdx, excludedSpans).find(
    (c) => elements[c].name === "w:tblPr",
  );
  if (tblPrIdx !== undefined) {
    for (const propIdx of activeChildrenOf(elements, children, tblPrIdx, excludedSpans)) {
      const prop = elements[propIdx];
      if (prop.name === "w:tblStyle") {
        tblStyleId = xmlAttributes(docXml, prop).get("w:val");
      } else if (prop.name === "w:tblLook") {
        tblLook = parseTblLookElement(docXml, prop);
      } else if (prop.name === "w:tblStyleRowBandSize") {
        rowBandSize = parsePositiveIntVal(xmlAttributes(docXml, prop).get("w:val"));
      } else if (prop.name === "w:tblStyleColBandSize") {
        colBandSize = parsePositiveIntVal(xmlAttributes(docXml, prop).get("w:val"));
      }
    }
  }
  const rows: number[] = [];
  const collectRows = (parentIdx: number) => {
    for (const childIdx of children[parentIdx]) {
      const child = elements[childIdx];
      if (isSpanExcluded(child.start, child.end, excludedSpans)) continue;
      const name = child.name;
      if (name === "w:del" || name === "w:moveFrom" || name.endsWith("PrChange")) continue;
      if (name === "w:tr") {
        if (!isDeletedTableRow(elements, children, childIdx, excludedSpans)) {
          rows.push(childIdx);
        }
      } else if (
        name === "w:sdt" ||
        name === "w:sdtContent" ||
        name === "w:customXml" ||
        name === "w:ins" ||
        name === "w:moveTo" ||
        isCompatWrapperName(name)
      ) {
        collectRows(childIdx);
      }
    }
  };
  collectRows(tblIdx);
  const rowIndexByTr = new Map<number, number>();
  rows.forEach((tr, i) => rowIndexByTr.set(tr, i));
  const meta: CachedTableMeta = {
    tblStyleId,
    tblLook,
    rowBandSize,
    colBandSize,
    rowIndexByTr,
    rowCount: rows.length,
  };
  cache.tables.set(tblIdx, meta);
  return meta;
}

function getCachedRowMeta(
  docXml: string,
  elements: readonly ReturnType<typeof xmlElements>[number][],
  children: readonly number[][],
  trIdx: number,
  excludedSpans: readonly XmlSpan[],
  cache: TableLayoutCache,
): CachedRowMeta {
  const existing = cache.rows.get(trIdx);
  if (existing) return existing;
  let gridBefore = 0;
  let gridAfter = 0;
  let trCnf: Set<TableStyleConditionType> | undefined;
  const trPrIdx = activeChildrenOf(elements, children, trIdx, excludedSpans).find(
    (c) => elements[c].name === "w:trPr",
  );
  if (trPrIdx !== undefined) {
    for (const propIdx of activeChildrenOf(elements, children, trPrIdx, excludedSpans)) {
      const prop = elements[propIdx];
      if (prop.name === "w:gridBefore") {
        gridBefore = parsePositiveIntVal(xmlAttributes(docXml, prop).get("w:val")) ?? 0;
      } else if (prop.name === "w:gridAfter") {
        gridAfter = parsePositiveIntVal(xmlAttributes(docXml, prop).get("w:val")) ?? 0;
      } else if (prop.name === "w:cnfStyle") {
        trCnf = parseCnfStyleElement(docXml, prop);
      }
    }
  }
  const cells: number[] = [];
  const collectCells = (parentIdx: number) => {
    for (const childIdx of children[parentIdx]) {
      const child = elements[childIdx];
      if (isSpanExcluded(child.start, child.end, excludedSpans)) continue;
      const name = child.name;
      if (name === "w:del" || name === "w:moveFrom" || name.endsWith("PrChange")) continue;
      if (name === "w:tc") {
        cells.push(childIdx);
      } else if (
        name === "w:sdt" ||
        name === "w:sdtContent" ||
        name === "w:customXml" ||
        name === "w:ins" ||
        name === "w:moveTo" ||
        isCompatWrapperName(name)
      ) {
        collectCells(childIdx);
      }
    }
  };
  collectCells(trIdx);
  const colIndexByTc = new Map<number, number>();
  cells.forEach((tc, i) => colIndexByTc.set(tc, i));
  const meta: CachedRowMeta = {
    colIndexByTc,
    colCount: cells.length,
    gridBefore,
    gridAfter,
    trCnf,
  };
  cache.rows.set(trIdx, meta);
  return meta;
}

function activeTableConditionsForCell(
  docXml: string,
  elements: readonly ReturnType<typeof xmlElements>[number][],
  children: readonly number[][],
  pPrIdx: number | undefined,
  tcIdx: number,
  trIdx: number,
  tblIdx: number,
  tableChain: readonly WordStyle[],
  visibility: StyleVisibilityInfo,
  excludedSpans: readonly XmlSpan[],
  cache: TableLayoutCache,
): Set<TableStyleConditionType> {
  if (pPrIdx !== undefined) {
    const pCnfIdx = activeChildrenOf(elements, children, pPrIdx, excludedSpans).find(
      (c) => elements[c].name === "w:cnfStyle",
    );
    if (pCnfIdx !== undefined) return parseCnfStyleElement(docXml, elements[pCnfIdx]);
  }
  const tcPrIdx = activeChildrenOf(elements, children, tcIdx, excludedSpans).find(
    (c) => elements[c].name === "w:tcPr",
  );
  if (tcPrIdx !== undefined) {
    const tcCnfIdx = activeChildrenOf(elements, children, tcPrIdx, excludedSpans).find(
      (c) => elements[c].name === "w:cnfStyle",
    );
    if (tcCnfIdx !== undefined) return parseCnfStyleElement(docXml, elements[tcCnfIdx]);
  }

  const tblMeta = getCachedTableMeta(docXml, elements, children, tblIdx, excludedSpans, cache);
  const rowMeta = getCachedRowMeta(docXml, elements, children, trIdx, excludedSpans, cache);
  let look: TableLookFlags = {
    firstRow: false,
    lastRow: false,
    firstCol: false,
    lastCol: false,
    noHBand: false,
    noVBand: false,
  };
  let rowBandSize = 1;
  let colBandSize = 1;
  for (const style of tableChain) {
    const extra = visibility.tableExtrasByStyleId.get(style.id);
    if (!extra) continue;
    if (extra.tblLook) look = extra.tblLook;
    if (extra.rowBandSize !== undefined) rowBandSize = extra.rowBandSize;
    if (extra.colBandSize !== undefined) colBandSize = extra.colBandSize;
  }
  if (tblMeta.tblLook) look = tblMeta.tblLook;
  if (tblMeta.rowBandSize !== undefined) rowBandSize = tblMeta.rowBandSize;
  if (tblMeta.colBandSize !== undefined) colBandSize = tblMeta.colBandSize;

  const rowIdx = tblMeta.rowIndexByTr.get(trIdx) ?? -1;
  const colIdx = rowMeta.colIndexByTc.get(tcIdx) ?? -1;
  const active = new Set<TableStyleConditionType>();
  if (rowIdx < 0 || colIdx < 0) return active;

  const trCnf = rowMeta.trCnf;
  const isFirstRow = (trCnf?.has("firstRow") ?? false) || (look.firstRow && rowIdx === 0);
  const isLastRow =
    (trCnf?.has("lastRow") ?? false) || (look.lastRow && rowIdx === tblMeta.rowCount - 1);
  const isFirstCol = look.firstCol && colIdx === 0 && rowMeta.gridBefore === 0;
  const isLastCol =
    look.lastCol && colIdx === rowMeta.colCount - 1 && rowMeta.gridAfter === 0;

  if (trCnf?.has("band1Horz")) {
    active.add("band1Horz");
  } else if (trCnf?.has("band2Horz")) {
    active.add("band2Horz");
  } else if (!look.noHBand && !isFirstRow && !isLastRow) {
    const hIdx = rowIdx - (look.firstRow ? 1 : 0);
    if (hIdx >= 0) {
      active.add(Math.floor(hIdx / rowBandSize) % 2 === 0 ? "band1Horz" : "band2Horz");
    }
  }

  if (!look.noVBand && !isFirstCol && !isLastCol) {
    const vIdx = colIdx - (look.firstCol ? 1 : 0);
    if (vIdx >= 0) {
      active.add(Math.floor(vIdx / colBandSize) % 2 === 0 ? "band1Vert" : "band2Vert");
    }
  }

  if (isFirstRow) active.add("firstRow");
  if (isLastRow) active.add("lastRow");
  if (isFirstCol) active.add("firstCol");
  if (isLastCol) active.add("lastCol");
  if (isFirstRow && isFirstCol) active.add("nwCell");
  if (isFirstRow && isLastCol) active.add("neCell");
  if (isLastRow && isFirstCol) active.add("swCell");
  if (isLastRow && isLastCol) active.add("seCell");
  return active;
}

function isEffectiveHiddenRun(
  docXml: string,
  elements: readonly ReturnType<typeof xmlElements>[number][],
  children: readonly number[][],
  runIdx: number,
  visibility: StyleVisibilityInfo,
  excludedSpans: readonly XmlSpan[] = [],
  tableCache?: TableLayoutCache,
): boolean {
  let pIdx: number | null = null;
  let tcIdx: number | null = null;
  let trIdx: number | null = null;
  let tblIdx: number | null = null;
  let cur = elements[runIdx].parent;
  while (cur !== null) {
    const name = elements[cur].name;
    if (name === "w:txbxContent") break;
    if (pIdx === null && name === "w:p") {
      pIdx = cur;
    } else if (tcIdx === null && name === "w:tc") {
      tcIdx = cur;
    } else if (tcIdx !== null && trIdx === null && name === "w:tr") {
      trIdx = cur;
    } else if (trIdx !== null && tblIdx === null && name === "w:tbl") {
      tblIdx = cur;
      break;
    }
    cur = elements[cur].parent;
  }

  let pPrIdx: number | undefined;
  let pStyleId: string | undefined;
  if (pIdx !== null) {
    pPrIdx = activeChildrenOf(elements, children, pIdx, excludedSpans).find(
      (c) => elements[c].name === "w:pPr",
    );
    if (pPrIdx !== undefined) {
      const pStyleIdx = activeChildrenOf(elements, children, pPrIdx, excludedSpans).find(
        (c) => elements[c].name === "w:pStyle",
      );
      if (pStyleIdx !== undefined) {
        pStyleId = xmlAttributes(docXml, elements[pStyleIdx]).get("w:val");
      }
    }
  }
  let rStyleId: string | undefined;
  let directVanish: boolean | undefined;
  let directWebHidden: boolean | undefined;
  for (const childIdx of activeChildrenOf(elements, children, runIdx, excludedSpans)) {
    if (elements[childIdx].name !== "w:rPr") continue;
    for (const propIdx of activeChildrenOf(elements, children, childIdx, excludedSpans)) {
      const prop = elements[propIdx];
      if (prop.name === "w:rStyle") {
        rStyleId = xmlAttributes(docXml, prop).get("w:val");
      } else if (prop.name === "w:vanish") {
        directVanish = !isOffXmlVal(xmlAttributes(docXml, prop).get("w:val"));
      } else if (prop.name === "w:webHidden") {
        directWebHidden = !isOffXmlVal(xmlAttributes(docXml, prop).get("w:val"));
      }
    }
  }

  let vanish = visibility.defaultVanish;
  let webHidden = visibility.defaultWebHidden;
  if (visibility.styles) {
    if (
      visibility.hasAnyTableVisibility &&
      tblIdx !== null &&
      trIdx !== null &&
      tcIdx !== null
    ) {
      const cache = tableCache ?? { tables: new Map(), rows: new Map() };
      const tblMeta = getCachedTableMeta(
        docXml,
        elements,
        children,
        tblIdx,
        excludedSpans,
        cache,
      );
      const tblChain = styleChain(
        visibility.styles,
        tblMeta.tblStyleId ?? visibility.defaultTable,
        "table",
      );
      if (tblChain.length > 0) {
        let tableVanish: boolean | undefined;
        let tableWebHidden: boolean | undefined;
        for (const style of tblChain) {
          const v = visibility.vanishByStyleId.get(style.id);
          if (v !== undefined) tableVanish = v;
          const wh = visibility.webHiddenByStyleId.get(style.id);
          if (wh !== undefined) tableWebHidden = wh;
          const wholeProps = visibility.tableExtrasByStyleId
            .get(style.id)
            ?.conditions.get("wholeTable");
          if (wholeProps) {
            if (wholeProps.vanish !== undefined) tableVanish = wholeProps.vanish;
            if (wholeProps.webHidden !== undefined) tableWebHidden = wholeProps.webHidden;
          }
        }
        const hasCellConds = tblChain.some((style) => {
          const conds = visibility.tableExtrasByStyleId.get(style.id)?.conditions;
          if (!conds || conds.size === 0) return false;
          return conds.size > 1 || !conds.has("wholeTable");
        });
        if (hasCellConds) {
          const activeConds = activeTableConditionsForCell(
            docXml,
            elements,
            children,
            pPrIdx,
            tcIdx,
            trIdx,
            tblIdx,
            tblChain,
            visibility,
            excludedSpans,
            cache,
          );
          for (const cond of TABLE_CELL_CONDITION_ORDER) {
            if (!activeConds.has(cond)) continue;
            let condVanish: boolean | undefined;
            let condWebHidden: boolean | undefined;
            for (const style of tblChain) {
              const condProps = visibility.tableExtrasByStyleId
                .get(style.id)
                ?.conditions.get(cond);
              if (!condProps) continue;
              if (condProps.vanish !== undefined) condVanish = condProps.vanish;
              if (condProps.webHidden !== undefined) condWebHidden = condProps.webHidden;
            }
            if (condVanish !== undefined) tableVanish = condVanish;
            if (condWebHidden !== undefined) tableWebHidden = condWebHidden;
          }
        }
        if (tableVanish !== undefined) vanish = tableVanish;
        if (tableWebHidden !== undefined) webHidden = tableWebHidden;
      }
    }

    // Per MS-OI29500 (Word paragraph/table style assignment semantics) and conservative
    // cross-consumer C17 visibility: any style layer setting <w:vanish/> keeps the run
    // hidden unless a higher-precedence style layer or direct <w:rPr> explicitly turns it
    // off with <w:vanish w:val="0|false|off"/> (never XOR-unhiding stacked <w:vanish/>).
    const chain = [
      ...styleChain(
        visibility.styles,
        pStyleId ?? visibility.styles.defaultParagraph,
        "paragraph",
      ),
      ...styleChain(
        visibility.styles,
        rStyleId ?? visibility.styles.defaultCharacter,
        "character",
      ),
    ];
    for (const style of chain) {
      const v = visibility.vanishByStyleId.get(style.id);
      if (v !== undefined) vanish = v;
      const wh = visibility.webHiddenByStyleId.get(style.id);
      if (wh !== undefined) webHidden = wh;
    }
  }
  if (directVanish !== undefined) vanish = directVanish;
  if (directWebHidden !== undefined) webHidden = directWebHidden;
  return vanish || webHidden;
}

function isHiddenMediaContainer(
  docXml: string,
  elements: readonly ReturnType<typeof xmlElements>[number][],
  children: readonly number[][],
  idx: number,
  excludedSpans: readonly XmlSpan[] = [],
): boolean {
  const el = elements[idx];
  const attrs = xmlAttributes(docXml, el);
  const cssStyle = attrs.get("style");
  if (
    cssStyle &&
    /(?:^|;)\s*(?:display\s*:\s*none|visibility\s*:\s*hidden)\s*(?:;|$)/i.test(
      cssStyle,
    )
  ) {
    return true;
  }
  for (const childIdx of activeChildrenOf(elements, children, idx, excludedSpans)) {
    const childLocal = elements[childIdx].name.split(":").pop() ?? "";
    if (childLocal === "docPr" || childLocal === "cNvPr") {
      if (isTrueXmlAttr(xmlAttributes(docXml, elements[childIdx]).get("hidden"))) {
        return true;
      }
    } else if (childLocal.startsWith("nv") && childLocal.endsWith("Pr")) {
      for (const grandIdx of activeChildrenOf(elements, children, childIdx, excludedSpans)) {
        const grandLocal = elements[grandIdx].name.split(":").pop() ?? "";
        if (
          grandLocal === "cNvPr" &&
          isTrueXmlAttr(xmlAttributes(docXml, elements[grandIdx]).get("hidden"))
        ) {
          return true;
        }
      }
    }
  }
  return false;
}

export interface ActiveTextFragment {
  start: number;
  end: number;
  text: string;
}

function isDeletedTableRow(
  elements: readonly ReturnType<typeof xmlElements>[number][],
  children: readonly number[][],
  trIdx: number,
  excludedSpans: readonly XmlSpan[],
): boolean {
  for (const childIdx of activeChildrenOf(elements, children, trIdx, excludedSpans)) {
    const child = elements[childIdx];
    if (child.name !== "w:trPr") continue;
    for (const propIdx of activeChildrenOf(elements, children, childIdx, excludedSpans)) {
      const prop = elements[propIdx];
      if (prop.name === "w:del" || prop.name === "w:moveFrom") return true;
    }
  }
  return false;
}

function paragraphMarkState(
  docXml: string,
  elements: readonly ReturnType<typeof xmlElements>[number][],
  children: readonly number[][],
  pIdx: number,
  excludedSpans: readonly XmlSpan[],
): "normal" | "deleted" | "hidden" {
  let hidden = false;
  for (const childIdx of activeChildrenOf(elements, children, pIdx, excludedSpans)) {
    const child = elements[childIdx];
    if (child.name !== "w:pPr") continue;
    for (const pPrChildIdx of activeChildrenOf(elements, children, childIdx, excludedSpans)) {
      const pPrChild = elements[pPrChildIdx];
      if (pPrChild.name !== "w:rPr") continue;
      for (const rPrChildIdx of activeChildrenOf(elements, children, pPrChildIdx, excludedSpans)) {
        const rPrChild = elements[rPrChildIdx];
        if (rPrChild.name === "w:del" || rPrChild.name === "w:moveFrom") {
          return "deleted";
        }
        if (
          (rPrChild.name === "w:vanish" || rPrChild.name === "w:webHidden") &&
          !isOffXmlVal(xmlAttributes(docXml, rPrChild).get("w:val"))
        ) {
          hidden = true;
        }
      }
    }
  }
  return hidden ? "hidden" : "normal";
}

export function visibleBodyNonTocParagraphInfos(
  docXml: string,
  visibility: StyleVisibilityInfo,
  excludedSpans: readonly XmlSpan[] = [],
  outActiveTextFragments?: ActiveTextFragment[],
  outProjectionErrors?: string[],
): VisibleBodyParagraphInfo[] {
  const elements = xmlElements(docXml);
  const children = elementChildren(elements);
  const bodyIndex = elements.findIndex((el) => el.name === "w:body");
  if (bodyIndex < 0) return [];
  const styles = visibility.styles;

  const isSkippedContainer = (name: string): boolean =>
    name === "w:del" ||
    name === "w:moveFrom" ||
    name === "w:txbxContent" ||
    name === "w:drawing" ||
    name === "w:pict" ||
    name === "w:object" ||
    name.endsWith("PrChange");

  const tableCache: TableLayoutCache = { tables: new Map(), rows: new Map() };
  const isHiddenRun = (runIdx: number): boolean =>
    isEffectiveHiddenRun(
      docXml,
      elements,
      children,
      runIdx,
      visibility,
      excludedSpans,
      tableCache,
    );

  const paragraphs: VisibleBodyParagraphInfo[] = [];
  const fieldStack: Array<{ instr: string; separated: boolean; isToc: boolean }> =
    [];
  const insideTocField = (): boolean => fieldStack.some((frame) => frame.isToc);
  let currentParaParts: string[] | null = null;
  let fldSimpleTocDepth = 0;
  let tableDepth = 0;

  interface PendingMergedPara {
    text: string;
    start: number;
    end: number;
    headingLevel: number;
    inTable: boolean;
    strictDeleted: boolean;
  }
  const mergeStack: Array<PendingMergedPara | null> = [null];
  const flushDanglingMerge = (reason: string): void => {
    const topIdx = mergeStack.length - 1;
    const pending = mergeStack[topIdx];
    if (!pending) return;
    mergeStack[topIdx] = null;
    if (pending.strictDeleted) {
      outProjectionErrors?.push(reason);
      return;
    }
    if (pending.text.length > 0) {
      paragraphs.push({
        text: pending.text,
        start: pending.start,
        end: pending.end,
        headingLevel: pending.headingLevel,
        inTable: pending.inTable,
      });
    }
  };

  const visit = (idx: number, inRun: boolean, runHidden: boolean): void => {
    const el = elements[idx];
    if (isSkippedContainer(el.name)) return;
    if (isSpanExcluded(el.start, el.end, excludedSpans)) return;

    if (el.name === "w:tbl") {
      flushDanglingMerge("存在跨表格的段落标记修订删除（w:pPr/w:rPr/w:del），无法可靠投影章节边界");
      tableDepth++;
      for (const childIdx of children[idx]) {
        visit(childIdx, false, false);
      }
      tableDepth--;
      return;
    }

    if (el.name === "w:tr") {
      if (isDeletedTableRow(elements, children, idx, excludedSpans)) return;
      for (const childIdx of children[idx]) {
        visit(childIdx, false, false);
      }
      return;
    }

    if (el.name === "w:tc") {
      mergeStack.push(null);
      for (const childIdx of children[idx]) {
        visit(childIdx, false, false);
      }
      flushDanglingMerge("单元格末尾存在悬空的段落标记修订删除（w:pPr/w:rPr/w:del），无法可靠投影章节边界");
      mergeStack.pop();
      return;
    }

    if (el.name === "w:p") {
      const prevParts = currentParaParts;
      currentParaParts = [];
      for (const childIdx of children[idx]) {
        visit(childIdx, false, false);
      }
      const text = currentParaParts.join("");
      const markState = paragraphMarkState(docXml, elements, children, idx, excludedSpans);
      const headingLevel = paragraphHeadingLevel(
        docXml,
        elements,
        children,
        idx,
        styles,
        excludedSpans,
      );
      const topIdx = mergeStack.length - 1;
      const pending = mergeStack[topIdx];
      const mergedText = (pending ? pending.text : "") + text;
      const mergedStart = pending ? pending.start : el.start;
      const mergedInTable = pending ? pending.inTable : tableDepth > 0;
      const mergedStrictDeleted =
        (pending?.strictDeleted ?? false) || markState === "deleted";
      if (markState === "deleted" || markState === "hidden") {
        mergeStack[topIdx] = {
          text: mergedText,
          start: mergedStart,
          end: el.end,
          headingLevel,
          inTable: mergedInTable,
          strictDeleted: mergedStrictDeleted,
        };
      } else {
        mergeStack[topIdx] = null;
        if (mergedText.length > 0) {
          paragraphs.push({
            text: mergedText,
            start: mergedStart,
            end: el.end,
            headingLevel,
            inTable: mergedInTable,
          });
        }
      }
      currentParaParts = prevParts;
      return;
    }

    if (el.name === "w:fldSimple") {
      const instr = xmlAttributes(docXml, el).get("w:instr") ?? "";
      const isToc = /\bTOC\b/i.test(instr);
      if (isToc) fldSimpleTocDepth++;
      for (const childIdx of children[idx]) {
        visit(childIdx, inRun, runHidden);
      }
      if (isToc) fldSimpleTocDepth--;
      return;
    }

    if (el.name === "w:r") {
      const hidden = isHiddenRun(idx);
      for (const childIdx of children[idx]) {
        visit(childIdx, true, hidden);
      }
      return;
    }

    if (el.name === "w:fldChar" && inRun) {
      const charType = xmlAttributes(docXml, el).get("w:fldCharType");
      if (charType === "begin") {
        fieldStack.push({ instr: "", separated: false, isToc: false });
      } else if (charType === "separate") {
        if (fieldStack.length > 0) {
          fieldStack[fieldStack.length - 1].separated = true;
        }
      } else if (charType === "end") {
        fieldStack.pop();
      }
      return;
    }

    if (el.name === "w:instrText" && inRun) {
      if (fieldStack.length > 0) {
        const top = fieldStack[fieldStack.length - 1];
        if (!top.separated) {
          top.instr += unescapeXml(docXml.slice(el.openEnd, el.closeStart));
          if (/\bTOC\b/i.test(top.instr)) {
            top.isToc = true;
          }
        }
      }
      return;
    }

    if (
      currentParaParts !== null &&
      inRun &&
      !runHidden &&
      !insideTocField() &&
      fldSimpleTocDepth === 0
    ) {
      if (el.name === "w:t") {
        const text = unescapeXml(docXml.slice(el.openEnd, el.closeStart));
        currentParaParts.push(text);
        if (outActiveTextFragments && text.length > 0) {
          outActiveTextFragments.push({ start: el.start, end: el.end, text });
        }
        return;
      }
      if (el.name === "w:tab") {
        currentParaParts.push("\t");
        if (outActiveTextFragments) {
          outActiveTextFragments.push({ start: el.start, end: el.end, text: "\t" });
        }
        return;
      }
      if (el.name === "w:br" || el.name === "w:cr") {
        currentParaParts.push("\n");
        if (outActiveTextFragments) {
          outActiveTextFragments.push({ start: el.start, end: el.end, text: "\n" });
        }
        return;
      }
    }

    for (const childIdx of children[idx]) {
      visit(childIdx, inRun, runHidden);
    }
  };

  for (const childIdx of children[bodyIndex]) {
    visit(childIdx, false, false);
  }
  flushDanglingMerge("文档末尾存在悬空的段落标记修订删除（w:pPr/w:rPr/w:del），无法可靠投影章节边界");
  return paragraphs;
}

/**
 * Extract visible body and table-cell paragraph texts from word/document.xml,
 * excluding TOC field caches (begin..end whose instruction matches /\bTOC\b/i, and w:fldSimple),
 * tracked deletions/moves (w:del, w:moveFrom, *PrChange), textboxes (w:txbxContent),
 * and runs with active w:vanish or w:webHidden.
 */
export function visibleBodyNonTocParagraphs(docXml: string): string[] {
  const result = alternateContentProfiles(docXml);
  const excludedSpans =
    result.kind === "ok" ? result.profiles[0].excludedSpans : [];
  const emptyVisibility: StyleVisibilityInfo = {
    styles: null,
    defaultVanish: false,
    defaultWebHidden: false,
    vanishByStyleId: new Map(),
    webHiddenByStyleId: new Map(),
    tableExtrasByStyleId: new Map(),
    hasAnyTableVisibility: false,
  };
  return visibleBodyNonTocParagraphInfos(
    docXml,
    emptyVisibility,
    excludedSpans,
  ).map((item) => item.text);
}

export interface ActiveMediaItem {
  start: number;
  end: number;
  hash: string;
}

export function activeDocumentMediaItems(
  parts: ReadonlyMap<string, Uint8Array>,
  visibility: StyleVisibilityInfo,
  excludedSpans: readonly XmlSpan[] = [],
): ActiveMediaItem[] {
  const items: ActiveMediaItem[] = [];
  const docBytes = parts.get("word/document.xml");
  if (!docBytes) return items;
  const decoder = new TextDecoder("utf-8", { fatal: true });
  const docXml = decoder.decode(docBytes);
  const relsBytes = parts.get("word/_rels/document.xml.rels");
  if (!relsBytes) return items;
  const relsXml = decoder.decode(relsBytes);
  const relTargets = new Map<string, string>();
  for (const element of xmlElements(relsXml)) {
    if (element.name.split(":").pop() !== "Relationship") continue;
    const attrs = xmlAttributes(relsXml, element);
    if (attrs.get("TargetMode") === "External") continue;
    const id = attrs.get("Id");
    const target = attrs.get("Target");
    if (!id || !target) continue;
    try {
      relTargets.set(id, resolveRelationshipTarget("word/", target));
    } catch {
      /* Invalid relationship targets are already caught by validatePackageStructure. */
    }
  }

  const elements = xmlElements(docXml);
  const children = elementChildren(elements);
  const hashByTargetPath = new Map<string, string>();
  const resolveMediaHash = (relId: string | undefined): string | undefined => {
    if (!relId) return undefined;
    const targetPath = relTargets.get(relId);
    if (!targetPath) return undefined;
    const cached = hashByTargetPath.get(targetPath);
    if (cached !== undefined) return cached;
    const mediaBytes = parts.get(targetPath);
    if (!mediaBytes || mediaBytes.length === 0) return undefined;
    const hash = sha256Hex(mediaBytes);
    hashByTargetPath.set(targetPath, hash);
    return hash;
  };

  const mediaTableCache: TableLayoutCache = { tables: new Map(), rows: new Map() };
  const collectMedia = (idx: number): void => {
    const el = elements[idx];
    if (
      el.name === "w:del" ||
      el.name === "w:moveFrom" ||
      el.name.endsWith("PrChange")
    ) {
      return;
    }
    if (isSpanExcluded(el.start, el.end, excludedSpans)) return;
    if (el.name === "w:tr" && isDeletedTableRow(elements, children, idx, excludedSpans)) {
      return;
    }
    if (
      el.name === "w:r" &&
      isEffectiveHiddenRun(
        docXml,
        elements,
        children,
        idx,
        visibility,
        excludedSpans,
        mediaTableCache,
      )
    ) {
      return;
    }
    if (isHiddenMediaContainer(docXml, elements, children, idx, excludedSpans)) return;

    const local = el.name.split(":").pop();
    if (local === "blip") {
      const hash = resolveMediaHash(xmlAttributes(docXml, el).get("r:embed"));
      if (hash) items.push({ start: el.start, end: el.end, hash });
    } else if (local === "imagedata") {
      const attrs = xmlAttributes(docXml, el);
      const hash = resolveMediaHash(attrs.get("r:id") ?? attrs.get("o:relid"));
      if (hash) items.push({ start: el.start, end: el.end, hash });
    }
    for (const childIdx of children[idx]) {
      collectMedia(childIdx);
    }
  };

  for (let i = 0; i < elements.length; i++) {
    if (elements[i].parent === null) {
      collectMedia(i);
    }
  }
  return items;
}
