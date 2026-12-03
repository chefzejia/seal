import type { ImageAlignment } from "./image-insert.js";
import { xmlAttributes } from "./outline.js";
import { assertXmlCharacters, escapeXml, xmlElements } from "./xml.js";
import { sha256Hex } from "./zip.js";

export const TYPOGRAPHY_FORMAT = "seal-typography-1" as const;

export type TypographyAlignment = "left" | "center" | "right" | "both";
export type TypographyLineRule = "auto" | "exact" | "atLeast";
export type TypographyHeadingLevel = "1" | "2" | "3" | "4" | "5" | "6";

export interface TypographyRunSpec {
  eastAsiaFont?: string;
  asciiFont?: string;
  fontSizePt?: number;
  bold?: boolean;
  italic?: boolean;
  color?: string;
}

export interface TypographyParagraphSpec extends TypographyRunSpec {
  alignment?: TypographyAlignment;
  spaceBeforePt?: number;
  spaceAfterPt?: number;
  lineRule?: TypographyLineRule;
  lineSpacing?: number;
  firstLineIndentChars?: number;
  keepNext?: boolean;
  pageBreakBefore?: boolean;
}

export interface TypographyTableBodySpec extends TypographyRunSpec {
  alignment?: TypographyAlignment;
  lineRule?: TypographyLineRule;
  lineSpacing?: number;
}

export interface TypographyTableHeaderSpec extends TypographyRunSpec {
  alignment?: TypographyAlignment;
  fillColor?: string;
}

export interface TypographyTableSpec {
  body?: TypographyTableBodySpec;
  header?: TypographyTableHeaderSpec;
  borderColor?: string;
  borderSizeEighthPt?: number;
  cellPaddingVerticalPt?: number;
  cellPaddingHorizontalPt?: number;
}

export interface TypographyImageSpec {
  defaultAlignment?: ImageAlignment;
}

export interface TypographySpec {
  format: typeof TYPOGRAPHY_FORMAT;
  sourceNote?: string;
  body?: TypographyParagraphSpec;
  headings?: Partial<Record<TypographyHeadingLevel, TypographyParagraphSpec>>;
  list?: TypographyParagraphSpec;
  table?: TypographyTableSpec;
  image?: TypographyImageSpec;
}

export type TypographyState =
  | { kind: "missing" }
  | { kind: "error"; reason: string }
  | { kind: "value"; spec: TypographySpec; digest: string };

const HEADING_LEVELS: readonly TypographyHeadingLevel[] = ["1", "2", "3", "4", "5", "6"];
const ALIGNMENTS = new Set<TypographyAlignment>(["left", "center", "right", "both"]);
const IMAGE_ALIGNMENTS = new Set<ImageAlignment>(["left", "center", "right"]);
const LINE_RULES = new Set<TypographyLineRule>(["auto", "exact", "atLeast"]);

const TOP_LEVEL_KEYS = new Set(["format", "sourceNote", "body", "headings", "list", "table", "image"]);
const RUN_KEYS = ["eastAsiaFont", "asciiFont", "fontSizePt", "bold", "italic", "color"] as const;
const PARAGRAPH_KEYS = new Set([
  ...RUN_KEYS,
  "alignment",
  "spaceBeforePt",
  "spaceAfterPt",
  "lineRule",
  "lineSpacing",
  "firstLineIndentChars",
  "keepNext",
  "pageBreakBefore",
]);
const TABLE_BODY_KEYS = new Set([...RUN_KEYS, "alignment", "lineRule", "lineSpacing"]);
const TABLE_HEADER_KEYS = new Set([...RUN_KEYS, "alignment", "fillColor"]);
const TABLE_KEYS = new Set([
  "body",
  "header",
  "borderColor",
  "borderSizeEighthPt",
  "cellPaddingVerticalPt",
  "cellPaddingHorizontalPt",
]);
const IMAGE_KEYS = new Set(["defaultAlignment"]);

function isPlainObject(value: unknown): value is Record<string, unknown> {
  return typeof value === "object" && value !== null && !Array.isArray(value);
}

function assertObject(value: unknown, context: string): Record<string, unknown> {
  if (!isPlainObject(value)) {
    throw new Error(`${context}必须是对象`);
  }
  return value;
}

function assertAllowedKeys(obj: Record<string, unknown>, allowed: ReadonlySet<string>, context: string): void {
  for (const key of Object.keys(obj)) {
    if (!allowed.has(key)) {
      throw new Error(`${context}包含不支持的字段 "${key}"`);
    }
  }
}

function assertFiniteRange(value: unknown, min: number, max: number, context: string): number {
  if (typeof value !== "number" || !Number.isFinite(value) || value < min || value > max) {
    throw new Error(`${context}必须是 ${min}..${max} 之间的有限数字`);
  }
  return value;
}

function assertBoolean(value: unknown, context: string): boolean {
  if (typeof value !== "boolean") {
    throw new Error(`${context}必须是布尔值`);
  }
  return value;
}

function assertTrimmedText(
  value: unknown,
  minLen: number,
  maxLen: number,
  context: string,
  disallowControlChars: boolean,
): string {
  if (typeof value !== "string") {
    throw new Error(`${context}必须是字符串`);
  }
  const trimmed = value.trim();
  if (trimmed.length < minLen || trimmed.length > maxLen) {
    throw new Error(`${context}长度必须在 ${minLen}..${maxLen} 个字符之间`);
  }
  if (disallowControlChars && /[\x00-\x1f\x7f]/.test(trimmed)) {
    throw new Error(`${context}不能包含控制字符`);
  }
  assertXmlCharacters(trimmed);
  return trimmed;
}

function normalizeHexColor(value: unknown, context: string): string {
  if (typeof value !== "string" || !/^#?[0-9A-Fa-f]{6}$/.test(value)) {
    throw new Error(`${context}必须是 6 位十六进制颜色（如 #1F4E79 或 1F4E79）`);
  }
  return value.replace(/^#/, "").toUpperCase();
}

function assignRunFields(obj: Record<string, unknown>, target: TypographyRunSpec, context: string): void {
  if (obj.eastAsiaFont !== undefined) {
    target.eastAsiaFont = assertTrimmedText(obj.eastAsiaFont, 1, 80, `${context}.eastAsiaFont`, true);
  }
  if (obj.asciiFont !== undefined) {
    target.asciiFont = assertTrimmedText(obj.asciiFont, 1, 80, `${context}.asciiFont`, true);
  }
  if (obj.fontSizePt !== undefined) {
    target.fontSizePt = assertFiniteRange(obj.fontSizePt, 5, 72, `${context}.fontSizePt`);
  }
  if (obj.bold !== undefined) {
    target.bold = assertBoolean(obj.bold, `${context}.bold`);
  }
  if (obj.italic !== undefined) {
    target.italic = assertBoolean(obj.italic, `${context}.italic`);
  }
  if (obj.color !== undefined) {
    target.color = normalizeHexColor(obj.color, `${context}.color`);
  }
}

function assignLineSpacingFields(
  obj: Record<string, unknown>,
  target: { lineRule?: TypographyLineRule; lineSpacing?: number },
  context: string,
): void {
  let effectiveRule: TypographyLineRule = "auto";
  if (obj.lineRule !== undefined) {
    if (typeof obj.lineRule !== "string" || !LINE_RULES.has(obj.lineRule as TypographyLineRule)) {
      throw new Error(`${context}.lineRule 必须是 auto、exact 或 atLeast`);
    }
    if (obj.lineSpacing === undefined) {
      throw new Error(`${context}.lineRule 设置时必须同时提供 lineSpacing`);
    }
    target.lineRule = obj.lineRule as TypographyLineRule;
    effectiveRule = target.lineRule;
  }
  if (obj.lineSpacing !== undefined) {
    const [min, max] = effectiveRule === "auto" ? [0.8, 4.0] : [6, 120];
    target.lineSpacing = assertFiniteRange(obj.lineSpacing, min, max, `${context}.lineSpacing`);
  }
}

function validateAlignment(value: unknown, context: string): TypographyAlignment {
  if (typeof value !== "string" || !ALIGNMENTS.has(value as TypographyAlignment)) {
    throw new Error(`${context} 必须是 left、center、right 或 both`);
  }
  return value as TypographyAlignment;
}

function validateParagraphSpec(raw: unknown, context: string): TypographyParagraphSpec {
  const obj = assertObject(raw, context);
  assertAllowedKeys(obj, PARAGRAPH_KEYS, context);
  const out: TypographyParagraphSpec = {};
  assignRunFields(obj, out, context);
  if (obj.alignment !== undefined) {
    out.alignment = validateAlignment(obj.alignment, `${context}.alignment`);
  }
  if (obj.spaceBeforePt !== undefined) {
    out.spaceBeforePt = assertFiniteRange(obj.spaceBeforePt, 0, 120, `${context}.spaceBeforePt`);
  }
  if (obj.spaceAfterPt !== undefined) {
    out.spaceAfterPt = assertFiniteRange(obj.spaceAfterPt, 0, 120, `${context}.spaceAfterPt`);
  }
  assignLineSpacingFields(obj, out, context);
  if (obj.firstLineIndentChars !== undefined) {
    out.firstLineIndentChars = assertFiniteRange(obj.firstLineIndentChars, 0, 8, `${context}.firstLineIndentChars`);
  }
  if (obj.keepNext !== undefined) {
    out.keepNext = assertBoolean(obj.keepNext, `${context}.keepNext`);
  }
  if (obj.pageBreakBefore !== undefined) {
    out.pageBreakBefore = assertBoolean(obj.pageBreakBefore, `${context}.pageBreakBefore`);
  }
  if (Object.keys(out).length === 0) {
    throw new Error(`${context} 至少需要配置一项排版属性`);
  }
  return out;
}

function validateTableBodySpec(raw: unknown, context: string): TypographyTableBodySpec {
  const obj = assertObject(raw, context);
  assertAllowedKeys(obj, TABLE_BODY_KEYS, context);
  const out: TypographyTableBodySpec = {};
  assignRunFields(obj, out, context);
  if (obj.alignment !== undefined) {
    out.alignment = validateAlignment(obj.alignment, `${context}.alignment`);
  }
  assignLineSpacingFields(obj, out, context);
  if (Object.keys(out).length === 0) {
    throw new Error(`${context} 至少需要配置一项排版属性`);
  }
  return out;
}

function validateTableHeaderSpec(raw: unknown, context: string): TypographyTableHeaderSpec {
  const obj = assertObject(raw, context);
  assertAllowedKeys(obj, TABLE_HEADER_KEYS, context);
  const out: TypographyTableHeaderSpec = {};
  assignRunFields(obj, out, context);
  if (obj.alignment !== undefined) {
    out.alignment = validateAlignment(obj.alignment, `${context}.alignment`);
  }
  if (obj.fillColor !== undefined) {
    out.fillColor = normalizeHexColor(obj.fillColor, `${context}.fillColor`);
  }
  if (Object.keys(out).length === 0) {
    throw new Error(`${context} 至少需要配置一项排版属性`);
  }
  return out;
}

function validateTableSpec(raw: unknown, context: string): TypographyTableSpec {
  const obj = assertObject(raw, context);
  assertAllowedKeys(obj, TABLE_KEYS, context);
  const out: TypographyTableSpec = {};
  if (obj.body !== undefined) {
    out.body = validateTableBodySpec(obj.body, `${context}.body`);
  }
  if (obj.header !== undefined) {
    out.header = validateTableHeaderSpec(obj.header, `${context}.header`);
  }
  if (obj.borderColor !== undefined) {
    out.borderColor = obj.borderColor === "auto" ? "auto" : normalizeHexColor(obj.borderColor, `${context}.borderColor`);
  }
  if (obj.borderSizeEighthPt !== undefined) {
    const v = obj.borderSizeEighthPt;
    if (typeof v !== "number" || !Number.isSafeInteger(v) || v < 2 || v > 24) {
      throw new Error(`${context}.borderSizeEighthPt 必须是 2..24 之间的整数`);
    }
    out.borderSizeEighthPt = v;
  }
  if (obj.cellPaddingVerticalPt !== undefined) {
    out.cellPaddingVerticalPt = assertFiniteRange(obj.cellPaddingVerticalPt, 0, 24, `${context}.cellPaddingVerticalPt`);
  }
  if (obj.cellPaddingHorizontalPt !== undefined) {
    out.cellPaddingHorizontalPt = assertFiniteRange(obj.cellPaddingHorizontalPt, 0, 36, `${context}.cellPaddingHorizontalPt`);
  }
  if (Object.keys(out).length === 0) {
    throw new Error(`${context} 至少需要配置一项排版属性`);
  }
  return out;
}

function validateImageSpec(raw: unknown, context: string): TypographyImageSpec {
  const obj = assertObject(raw, context);
  assertAllowedKeys(obj, IMAGE_KEYS, context);
  const out: TypographyImageSpec = {};
  if (obj.defaultAlignment !== undefined) {
    if (typeof obj.defaultAlignment !== "string" || !IMAGE_ALIGNMENTS.has(obj.defaultAlignment as ImageAlignment)) {
      throw new Error(`${context}.defaultAlignment 必须是 left、center 或 right`);
    }
    out.defaultAlignment = obj.defaultAlignment as ImageAlignment;
  }
  if (Object.keys(out).length === 0) {
    throw new Error(`${context} 至少需要配置一项排版属性`);
  }
  return out;
}

/** Validate and normalize a user-supplied or persisted typography specification. */
export function validateTypographySpec(raw: unknown): TypographySpec {
  const obj = assertObject(raw, "排版规范");
  assertAllowedKeys(obj, TOP_LEVEL_KEYS, "排版规范");

  if (obj.format !== undefined && obj.format !== TYPOGRAPHY_FORMAT) {
    throw new Error(`排版规范 format 必须为 "${TYPOGRAPHY_FORMAT}"`);
  }

  const spec: TypographySpec = { format: TYPOGRAPHY_FORMAT };

  if (obj.sourceNote !== undefined) {
    spec.sourceNote = assertTrimmedText(obj.sourceNote, 1, 500, "排版规范.sourceNote", false);
  }
  if (obj.body !== undefined) {
    spec.body = validateParagraphSpec(obj.body, "排版规范.body");
  }
  if (obj.headings !== undefined) {
    const rawHeadings = assertObject(obj.headings, "排版规范.headings");
    const allowedHeadingKeys = new Set<string>(HEADING_LEVELS);
    assertAllowedKeys(rawHeadings, allowedHeadingKeys, "排版规范.headings");
    const headings: Partial<Record<TypographyHeadingLevel, TypographyParagraphSpec>> = {};
    for (const level of HEADING_LEVELS) {
      if (rawHeadings[level] !== undefined) {
        headings[level] = validateParagraphSpec(rawHeadings[level], `排版规范.headings.${level}`);
      }
    }
    if (Object.keys(headings).length === 0) {
      throw new Error("排版规范.headings 若提供则至少需要配置一个标题级别（1..6）");
    }
    spec.headings = headings;
  }
  if (obj.list !== undefined) {
    spec.list = validateParagraphSpec(obj.list, "排版规范.list");
  }
  if (obj.table !== undefined) {
    spec.table = validateTableSpec(obj.table, "排版规范.table");
  }
  if (obj.image !== undefined) {
    spec.image = validateImageSpec(obj.image, "排版规范.image");
  }

  if (!spec.body && !spec.headings && !spec.list && !spec.table && !spec.image) {
    throw new Error("排版规范至少需要配置 body、headings、list、table 或 image 之一");
  }
  return spec;
}

/** Parse and validate raw typography.json contents into a discriminated state. */
export function parseTypographySpec(rawJson: string): TypographyState {
  try {
    const parsed: unknown = JSON.parse(rawJson);
    const spec = validateTypographySpec(parsed);
    const digest = sha256Hex(JSON.stringify(spec));
    return { kind: "value", spec, digest };
  } catch (error) {
    return { kind: "error", reason: error instanceof Error ? error.message : String(error) };
  }
}

/** Build an OOXML `<w:rPr>` element following ECMA-376 child element order. */
export function buildRunPrXml(
  spec?: TypographyRunSpec,
  inline?: { bold?: boolean; italic?: boolean },
): string {
  const parts: string[] = [];

  if (spec?.eastAsiaFont !== undefined || spec?.asciiFont !== undefined) {
    const eastAsia = spec.eastAsiaFont;
    const ascii = spec.asciiFont ?? eastAsia!;
    const asciiEsc = escapeXml(ascii);
    const eastAsiaAttr = eastAsia !== undefined ? ` w:eastAsia="${escapeXml(eastAsia)}"` : "";
    parts.push(`<w:rFonts w:ascii="${asciiEsc}" w:hAnsi="${asciiEsc}"${eastAsiaAttr} w:cs="${asciiEsc}"/>`);
  }

  const bold = inline?.bold !== undefined ? inline.bold : spec?.bold;
  if (bold === true) {
    parts.push("<w:b/><w:bCs/>");
  } else if (bold === false) {
    parts.push('<w:b w:val="0"/><w:bCs w:val="0"/>');
  }

  const italic = inline?.italic !== undefined ? inline.italic : spec?.italic;
  if (italic === true) {
    parts.push("<w:i/><w:iCs/>");
  } else if (italic === false) {
    parts.push('<w:i w:val="0"/><w:iCs w:val="0"/>');
  }

  if (spec?.color !== undefined) {
    parts.push(`<w:color w:val="${escapeXml(spec.color)}"/>`);
  }

  if (spec?.fontSizePt !== undefined) {
    const halfPt = Math.round(spec.fontSizePt * 2);
    parts.push(`<w:sz w:val="${halfPt}"/><w:szCs w:val="${halfPt}"/>`);
  }

  return parts.length > 0 ? `<w:rPr>${parts.join("")}</w:rPr>` : "";
}

/** Build an OOXML `<w:pPr>` element following ECMA-376 child element order. */
export function buildParagraphPrXml(
  spec?: TypographyParagraphSpec,
  extra?: {
    pStyle?: string;
    outlineLvl?: number;
    defaultKeepNext?: boolean;
    alignmentOverride?: TypographyAlignment;
    includeRunPr?: boolean;
  },
): string {
  const parts: string[] = [];

  if (extra?.pStyle) {
    parts.push(`<w:pStyle w:val="${escapeXml(extra.pStyle)}"/>`);
  }

  if (spec?.keepNext === true || (spec?.keepNext === undefined && extra?.defaultKeepNext)) {
    parts.push("<w:keepNext/>");
  } else if (spec?.keepNext === false) {
    parts.push('<w:keepNext w:val="0"/>');
  }

  if (spec?.pageBreakBefore === true) {
    parts.push("<w:pageBreakBefore/>");
  } else if (spec?.pageBreakBefore === false) {
    parts.push('<w:pageBreakBefore w:val="0"/>');
  }

  if (spec?.lineSpacing !== undefined) {
    parts.push('<w:snapToGrid w:val="0"/>');
  }

  if (
    spec?.spaceBeforePt !== undefined ||
    spec?.spaceAfterPt !== undefined ||
    spec?.lineSpacing !== undefined
  ) {
    const attrs: string[] = [];
    if (spec.spaceBeforePt !== undefined) {
      attrs.push(`w:before="${Math.round(spec.spaceBeforePt * 20)}"`);
    }
    if (spec.spaceAfterPt !== undefined) {
      attrs.push(`w:after="${Math.round(spec.spaceAfterPt * 20)}"`);
    }
    if (spec.lineSpacing !== undefined) {
      const rule = spec.lineRule ?? "auto";
      const lineValue = rule === "auto"
        ? Math.round(spec.lineSpacing * 240)
        : Math.round(spec.lineSpacing * 20);
      attrs.push(`w:line="${lineValue}"`, `w:lineRule="${rule}"`);
    }
    parts.push(`<w:spacing ${attrs.join(" ")}/>`);
  }

  if (spec?.firstLineIndentChars !== undefined) {
    const charsHundredths = Math.round(spec.firstLineIndentChars * 100);
    const twips = Math.round(spec.firstLineIndentChars * (spec.fontSizePt ?? 12) * 20);
    parts.push(`<w:ind w:firstLineChars="${charsHundredths}" w:firstLine="${twips}"/>`);
  }

  const alignment = extra?.alignmentOverride ?? spec?.alignment;
  if (alignment !== undefined) {
    parts.push(`<w:jc w:val="${alignment}"/>`);
  }

  if (!extra?.pStyle && extra?.outlineLvl !== undefined) {
    const lvl = Math.max(0, Math.min(8, Math.floor(extra.outlineLvl)));
    parts.push(`<w:outlineLvl w:val="${lvl}"/>`);
  }

  if (extra?.includeRunPr !== false) {
    const rPr = buildRunPrXml(spec);
    if (rPr) {
      parts.push(rPr);
    }
  }

  return parts.length > 0 ? `<w:pPr>${parts.join("")}</w:pPr>` : "";
}

const PPR_CHILD_ORDER = new Map<string, number>([
  ["w:pStyle", 0],
  ["w:keepNext", 1],
  ["w:keepLines", 2],
  ["w:pageBreakBefore", 3],
  ["w:framePr", 4],
  ["w:widowControl", 5],
  ["w:numPr", 6],
  ["w:suppressLineNumbers", 7],
  ["w:pBdr", 8],
  ["w:shd", 9],
  ["w:tabs", 10],
  ["w:suppressAutoHyphens", 11],
  ["w:kinsoku", 12],
  ["w:wordWrap", 13],
  ["w:overflowPunct", 14],
  ["w:topLinePunct", 15],
  ["w:autoSpaceDE", 16],
  ["w:autoSpaceDN", 17],
  ["w:bidi", 18],
  ["w:adjustRightInd", 19],
  ["w:snapToGrid", 20],
  ["w:spacing", 21],
  ["w:ind", 22],
  ["w:contextualSpacing", 23],
  ["w:mirrorIndents", 24],
  ["w:suppressOverlap", 25],
  ["w:jc", 26],
  ["w:textDirection", 27],
  ["w:textAlignment", 28],
  ["w:textboxTightWrap", 29],
  ["w:outlineLvl", 30],
  ["w:divId", 31],
  ["w:cnfStyle", 32],
  ["w:rPr", 33],
  ["w:sectPr", 34],
  ["w:pPrChange", 35],
]);

const RPR_CHILD_ORDER = new Map<string, number>([
  ["w:rStyle", 0],
  ["w:rFonts", 1],
  ["w:b", 2],
  ["w:bCs", 3],
  ["w:i", 4],
  ["w:iCs", 5],
  ["w:caps", 6],
  ["w:smallCaps", 7],
  ["w:strike", 8],
  ["w:dstrike", 9],
  ["w:outline", 10],
  ["w:shadow", 11],
  ["w:emboss", 12],
  ["w:imprint", 13],
  ["w:noProof", 14],
  ["w:snapToGrid", 15],
  ["w:vanish", 16],
  ["w:webHidden", 17],
  ["w:color", 18],
  ["w:spacing", 19],
  ["w:w", 20],
  ["w:kern", 21],
  ["w:position", 22],
  ["w:sz", 23],
  ["w:szCs", 24],
  ["w:highlight", 25],
  ["w:u", 26],
  ["w:effect", 27],
  ["w:bdr", 28],
  ["w:shd", 29],
  ["w:fitText", 30],
  ["w:vertAlign", 31],
  ["w:rtl", 32],
  ["w:cs", 33],
  ["w:em", 34],
  ["w:lang", 35],
  ["w:eastAsianLayout", 36],
  ["w:specVanish", 37],
  ["w:oMath", 38],
  ["w:rPrChange", 39],
]);

function insertOrderedXmlNodes(
  nodes: Array<{ name: string; xml: string }>,
  additions: ReadonlyArray<{ name: string; xml: string }>,
  orderMap: ReadonlyMap<string, number>,
): Array<{ name: string; xml: string }> {
  const result = [...nodes];
  for (const item of additions) {
    const rank = orderMap.get(item.name);
    if (rank === undefined) {
      result.push(item);
      continue;
    }
    let insertAt = -1;
    for (let i = 0; i < result.length; i++) {
      const existingRank = orderMap.get(result[i].name);
      if (existingRank !== undefined && existingRank < rank) {
        insertAt = i + 1;
      }
    }
    if (insertAt < 0) {
      let firstHigher = result.length;
      for (let i = 0; i < result.length; i++) {
        const existingRank = orderMap.get(result[i].name);
        if (existingRank !== undefined && existingRank > rank) {
          firstHigher = i;
          break;
        }
      }
      result.splice(firstHigher, 0, item);
    } else {
      result.splice(insertAt, 0, item);
    }
  }
  return result;
}

function serializeSelfClosingElement(tagName: string, attrs: ReadonlyMap<string, string>): string {
  const rendered = [...attrs.entries()].map(([key, value]) => `${key}="${escapeXml(value)}"`);
  return rendered.length > 0 ? `<${tagName} ${rendered.join(" ")}/>` : `<${tagName}/>`;
}

function mergeRunPrXml(baseRunPrXml: string, spec: TypographyRunSpec): string {
  const elements = xmlElements(baseRunPrXml);
  const root = elements.findIndex((el) => el.name === "w:rPr" && el.parent === null);
  if (root < 0) {
    return buildRunPrXml(spec);
  }
  const rootEl = elements[root];
  const openTag = rootEl.openEnd === rootEl.closeStart
    ? `${baseRunPrXml.slice(rootEl.start, rootEl.openEnd).replace(/\s*\/>$/, "")}>`
    : baseRunPrXml.slice(rootEl.start, rootEl.openEnd);

  const overridden = new Set<string>();
  const additions: Array<{ name: string; xml: string }> = [];

  if (spec.eastAsiaFont !== undefined || spec.asciiFont !== undefined) {
    overridden.add("w:rFonts");
    const eastAsia = spec.eastAsiaFont;
    const ascii = spec.asciiFont ?? eastAsia!;
    const asciiEsc = escapeXml(ascii);
    const eastAsiaAttr = eastAsia !== undefined ? ` w:eastAsia="${escapeXml(eastAsia)}"` : "";
    additions.push({
      name: "w:rFonts",
      xml: `<w:rFonts w:ascii="${asciiEsc}" w:hAnsi="${asciiEsc}"${eastAsiaAttr} w:cs="${asciiEsc}"/>`,
    });
  }
  if (spec.bold !== undefined) {
    overridden.add("w:b");
    overridden.add("w:bCs");
    additions.push(
      { name: "w:b", xml: spec.bold ? "<w:b/>" : '<w:b w:val="0"/>' },
      { name: "w:bCs", xml: spec.bold ? "<w:bCs/>" : '<w:bCs w:val="0"/>' },
    );
  }
  if (spec.italic !== undefined) {
    overridden.add("w:i");
    overridden.add("w:iCs");
    additions.push(
      { name: "w:i", xml: spec.italic ? "<w:i/>" : '<w:i w:val="0"/>' },
      { name: "w:iCs", xml: spec.italic ? "<w:iCs/>" : '<w:iCs w:val="0"/>' },
    );
  }
  if (spec.color !== undefined) {
    overridden.add("w:color");
    additions.push({ name: "w:color", xml: `<w:color w:val="${escapeXml(spec.color)}"/>` });
  }
  if (spec.fontSizePt !== undefined) {
    overridden.add("w:sz");
    overridden.add("w:szCs");
    const halfPt = Math.round(spec.fontSizePt * 2);
    additions.push(
      { name: "w:sz", xml: `<w:sz w:val="${halfPt}"/>` },
      { name: "w:szCs", xml: `<w:szCs w:val="${halfPt}"/>` },
    );
  }

  const kept = elements
    .filter((el) => el.parent === root && !overridden.has(el.name))
    .map((el) => ({ name: el.name, xml: baseRunPrXml.slice(el.start, el.end) }));

  const merged = insertOrderedXmlNodes(kept, additions, RPR_CHILD_ORDER);
  return merged.length > 0 ? `${openTag}${merged.map((node) => node.xml).join("")}</w:rPr>` : "";
}

/**
 * Overlay configured typography paragraph properties onto an existing `<w:pPr>`,
 * preserving unoverridden base styles, spacing, indentation, borders, and run properties.
 */
export function mergeParagraphPrXml(
  baseParagraphPr: string,
  spec?: TypographyParagraphSpec,
): string {
  if (!baseParagraphPr || !baseParagraphPr.trim()) {
    return buildParagraphPrXml(spec);
  }
  if (!spec) {
    return baseParagraphPr;
  }

  let elements: ReturnType<typeof xmlElements>;
  try {
    elements = xmlElements(baseParagraphPr);
  } catch {
    return buildParagraphPrXml(spec);
  }

  const root = elements.findIndex((el) => el.name === "w:pPr" && el.parent === null);
  if (root < 0) {
    return buildParagraphPrXml(spec);
  }

  const rootEl = elements[root];
  const openTag = rootEl.openEnd === rootEl.closeStart
    ? `${baseParagraphPr.slice(rootEl.start, rootEl.openEnd).replace(/\s*\/>$/, "")}>`
    : baseParagraphPr.slice(rootEl.start, rootEl.openEnd);

  const directChildren = elements.filter((el) => el.parent === root);
  const replacedTags = new Set<string>();
  const additions: Array<{ name: string; xml: string }> = [];

  if (spec.keepNext !== undefined) {
    replacedTags.add("w:keepNext");
    additions.push({
      name: "w:keepNext",
      xml: spec.keepNext ? "<w:keepNext/>" : '<w:keepNext w:val="0"/>',
    });
  }

  if (spec.pageBreakBefore !== undefined) {
    replacedTags.add("w:pageBreakBefore");
    additions.push({
      name: "w:pageBreakBefore",
      xml: spec.pageBreakBefore ? "<w:pageBreakBefore/>" : '<w:pageBreakBefore w:val="0"/>',
    });
  }

  if (spec.lineSpacing !== undefined) {
    replacedTags.add("w:snapToGrid");
    additions.push({
      name: "w:snapToGrid",
      xml: '<w:snapToGrid w:val="0"/>',
    });
  }

  if (
    spec.spaceBeforePt !== undefined ||
    spec.spaceAfterPt !== undefined ||
    spec.lineSpacing !== undefined
  ) {
    const existing = directChildren.find((el) => el.name === "w:spacing");
    const attrs = existing
      ? xmlAttributes(baseParagraphPr, existing)
      : new Map<string, string>();
    if (spec.spaceBeforePt !== undefined) {
      attrs.delete("w:before");
      attrs.delete("w:beforeLines");
      attrs.set("w:before", String(Math.round(spec.spaceBeforePt * 20)));
    }
    if (spec.spaceAfterPt !== undefined) {
      attrs.delete("w:after");
      attrs.delete("w:afterLines");
      attrs.set("w:after", String(Math.round(spec.spaceAfterPt * 20)));
    }
    if (spec.lineSpacing !== undefined) {
      const rule = spec.lineRule ?? "auto";
      const lineValue = rule === "auto"
        ? Math.round(spec.lineSpacing * 240)
        : Math.round(spec.lineSpacing * 20);
      attrs.delete("w:line");
      attrs.delete("w:lineRule");
      attrs.set("w:line", String(lineValue));
      attrs.set("w:lineRule", rule);
    }
    replacedTags.add("w:spacing");
    additions.push({
      name: "w:spacing",
      xml: serializeSelfClosingElement("w:spacing", attrs),
    });
  }

  if (spec.firstLineIndentChars !== undefined) {
    const existing = directChildren.find((el) => el.name === "w:ind");
    const attrs = existing
      ? xmlAttributes(baseParagraphPr, existing)
      : new Map<string, string>();
    for (const key of ["w:firstLine", "w:firstLineChars", "w:hanging", "w:hangingChars"]) {
      attrs.delete(key);
    }
    attrs.set("w:firstLineChars", String(Math.round(spec.firstLineIndentChars * 100)));
    attrs.set(
      "w:firstLine",
      String(Math.round(spec.firstLineIndentChars * (spec.fontSizePt ?? 12) * 20)),
    );
    replacedTags.add("w:ind");
    additions.push({
      name: "w:ind",
      xml: serializeSelfClosingElement("w:ind", attrs),
    });
  }

  if (spec.alignment !== undefined) {
    replacedTags.add("w:jc");
    additions.push({
      name: "w:jc",
      xml: `<w:jc w:val="${spec.alignment}"/>`,
    });
  }

  const specRunPr = buildRunPrXml(spec);
  if (specRunPr) {
    const existing = directChildren.find((el) => el.name === "w:rPr");
    const mergedRunPr = existing
      ? mergeRunPrXml(baseParagraphPr.slice(existing.start, existing.end), spec)
      : specRunPr;
    if (mergedRunPr) {
      replacedTags.add("w:rPr");
      additions.push({ name: "w:rPr", xml: mergedRunPr });
    }
  }

  const kept = directChildren
    .filter((el) => !replacedTags.has(el.name))
    .map((el) => ({ name: el.name, xml: baseParagraphPr.slice(el.start, el.end) }));

  const merged = insertOrderedXmlNodes(kept, additions, PPR_CHILD_ORDER);
  return merged.length > 0 ? `${openTag}${merged.map((node) => node.xml).join("")}</w:pPr>` : "";
}
