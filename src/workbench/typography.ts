import type {
  TypographyAlignment,
  TypographyHeadingLevel,
  TypographyParagraphSpec,
  TypographyRunSpec,
  TypographySpec,
  TypographyState,
  TypographyTableSpec,
} from "../core/docx/typography.js";

export interface TypographySummaryRow {
  key: string;
  label: string;
  value: string;
}

export interface TypographyViewSummary {
  status: "missing" | "error" | "configured";
  error?: string;
  sourceNote?: string;
  badges: string[];
  rows: TypographySummaryRow[];
}

const ZH_POINT_NAMES = new Map<number, string>([
  [42, "初号"],
  [36, "小初"],
  [26, "一号"],
  [24, "小一"],
  [22, "二号"],
  [18, "小二"],
  [16, "三号"],
  [15, "小三"],
  [14, "四号"],
  [12, "小四"],
  [10.5, "五号"],
  [9, "小五"],
  [7.5, "六号"],
  [6.5, "小六"],
  [5.5, "七号"],
  [5, "八号"],
]);

const HEADING_LEVELS: readonly TypographyHeadingLevel[] = ["1", "2", "3", "4", "5", "6"];

function formatNumber(n: number): string {
  return Number.isInteger(n) ? String(n) : String(Number(n.toFixed(2)));
}

/** Format a point size for human display, adding traditional Chinese size names in zh locale. */
export function formatPtSize(pt: number, locale: "zh" | "en"): string {
  const num = formatNumber(pt);
  if (locale === "zh") {
    const label = ZH_POINT_NAMES.get(pt);
    return label ? `${num}pt（${label}）` : `${num}pt`;
  }
  return `${num}pt`;
}

function formatAlignment(alignment: TypographyAlignment, locale: "zh" | "en"): string {
  if (locale === "zh") {
    switch (alignment) {
      case "left": return "左对齐";
      case "center": return "居中";
      case "right": return "右对齐";
      case "both": return "两端对齐";
    }
  }
  switch (alignment) {
    case "left": return "Left";
    case "center": return "Center";
    case "right": return "Right";
    case "both": return "Justified";
  }
}

function formatRunParts(spec: TypographyRunSpec, locale: "zh" | "en"): string[] {
  const parts: string[] = [];
  const fonts = [spec.eastAsiaFont, spec.asciiFont].filter((v): v is string => !!v);
  if (fonts.length > 0) parts.push(fonts.join(" / "));
  if (spec.fontSizePt !== undefined) parts.push(formatPtSize(spec.fontSizePt, locale));
  if (spec.bold === true) parts.push(locale === "zh" ? "加粗" : "Bold");
  else if (spec.bold === false) parts.push(locale === "zh" ? "不加粗" : "Regular");
  if (spec.italic === true) parts.push(locale === "zh" ? "斜体" : "Italic");
  else if (spec.italic === false) parts.push(locale === "zh" ? "正体" : "Roman");
  if (spec.color) parts.push(`#${spec.color}`);
  return parts;
}

function formatLineSpacing(
  lineSpacing: number,
  lineRule: TypographyParagraphSpec["lineRule"],
  locale: "zh" | "en",
): string {
  const value = formatNumber(lineSpacing);
  const rule = lineRule ?? "auto";
  if (locale === "zh") {
    if (rule === "auto") return `${value}倍行距`;
    if (rule === "exact") return `固定行距 ${value}pt`;
    return `最小行距 ${value}pt`;
  }
  if (rule === "auto") return `${value}x line`;
  if (rule === "exact") return `Exact ${value}pt`;
  return `At least ${value}pt`;
}

function formatParagraphSpec(spec: TypographyParagraphSpec, locale: "zh" | "en"): string {
  const parts = formatRunParts(spec, locale);
  if (spec.alignment) parts.push(formatAlignment(spec.alignment, locale));
  if (spec.lineSpacing !== undefined) {
    parts.push(formatLineSpacing(spec.lineSpacing, spec.lineRule, locale));
  }
  if (spec.spaceBeforePt !== undefined) {
    const val = formatNumber(spec.spaceBeforePt);
    parts.push(locale === "zh" ? `段前 ${val}pt` : `Before ${val}pt`);
  }
  if (spec.spaceAfterPt !== undefined) {
    const val = formatNumber(spec.spaceAfterPt);
    parts.push(locale === "zh" ? `段后 ${val}pt` : `After ${val}pt`);
  }
  if (spec.firstLineIndentChars !== undefined) {
    const val = formatNumber(spec.firstLineIndentChars);
    parts.push(locale === "zh" ? `首行缩进 ${val} 字符` : `Indent ${val} chars`);
  }
  if (spec.keepNext === true) {
    parts.push(locale === "zh" ? "与下段同页" : "Keep next");
  } else if (spec.keepNext === false) {
    parts.push(locale === "zh" ? "取消与下段同页" : "No keep-next");
  }
  return parts.join(" · ");
}

function formatTableSpec(table: TypographyTableSpec, locale: "zh" | "en"): string {
  const parts: string[] = [];
  if (table.body) {
    const bodyDesc = formatParagraphSpec(table.body, locale);
    if (bodyDesc) {
      parts.push(locale === "zh" ? `内容：${bodyDesc}` : `Cells: ${bodyDesc}`);
    }
  }
  if (table.header) {
    const hParts = formatRunParts(table.header, locale);
    if (table.header.alignment) hParts.push(formatAlignment(table.header.alignment, locale));
    if (table.header.fillColor) {
      hParts.push(locale === "zh" ? `底纹 #${table.header.fillColor}` : `Fill #${table.header.fillColor}`);
    }
    if (hParts.length > 0) {
      parts.push(locale === "zh" ? `表头：${hParts.join(" / ")}` : `Header: ${hParts.join(" / ")}`);
    }
  }
  if (table.borderColor !== undefined || table.borderSizeEighthPt !== undefined) {
    const size = table.borderSizeEighthPt ?? 4;
    const color = table.borderColor === "auto" || !table.borderColor
      ? (locale === "zh" ? "自动色" : "auto")
      : `#${table.borderColor}`;
    parts.push(locale === "zh" ? `边框 ${size}/8pt ${color}` : `Border ${size}/8pt ${color}`);
  }
  if (table.cellPaddingVerticalPt !== undefined || table.cellPaddingHorizontalPt !== undefined) {
    const v = formatNumber(table.cellPaddingVerticalPt ?? 0);
    const h = formatNumber(table.cellPaddingHorizontalPt ?? 6);
    parts.push(locale === "zh" ? `边距 上下${v}pt 左右${h}pt` : `Padding V${v}pt H${h}pt`);
  }
  return parts.join(" · ");
}

function buildBadges(spec: TypographySpec, locale: "zh" | "en"): string[] {
  const badges: string[] = [];
  if (spec.body) {
    const bParts: string[] = [];
    const primaryFont = spec.body.eastAsiaFont ?? spec.body.asciiFont;
    if (primaryFont) bParts.push(primaryFont);
    if (spec.body.fontSizePt !== undefined) bParts.push(formatPtSize(spec.body.fontSizePt, locale));
    if (spec.body.lineSpacing !== undefined) {
      const rule = spec.body.lineRule ?? "auto";
      const val = formatNumber(spec.body.lineSpacing);
      bParts.push(rule === "auto" ? (locale === "zh" ? `${val}倍` : `${val}x`) : `${val}pt`);
    }
    if (spec.body.firstLineIndentChars !== undefined) {
      const val = formatNumber(spec.body.firstLineIndentChars);
      bParts.push(locale === "zh" ? `缩进${val}字符` : `${val}ch`);
    }
    const label = bParts.length > 0 ? bParts.join(" ") : (locale === "zh" ? "已配置" : "configured");
    badges.push(locale === "zh" ? `正文 ${label}` : `Body ${label}`);
  }
  if (spec.headings) {
    const levels = HEADING_LEVELS.filter(level => spec.headings![level] !== undefined).map(l => `H${l}`);
    if (levels.length > 0) {
      badges.push(locale === "zh" ? `标题 ${levels.join("/")}` : `Headings ${levels.join("/")}`);
    }
  }
  if (spec.list) {
    badges.push(locale === "zh" ? "列表已配置" : "List");
  }
  if (spec.table) {
    const size = spec.table.body?.fontSizePt;
    badges.push(
      locale === "zh"
        ? `表格${size !== undefined ? ` ${formatPtSize(size, locale)}` : "已配置"}`
        : `Table${size !== undefined ? ` ${formatPtSize(size, locale)}` : ""}`,
    );
  }
  if (spec.image?.defaultAlignment) {
    const alignText = formatAlignment(spec.image.defaultAlignment, locale);
    badges.push(locale === "zh" ? `图片默认${alignText}` : `Images ${alignText}`);
  }
  return badges;
}

/** Build a localized structured summary view model for project typography state. */
export function buildTypographySummary(
  state: TypographyState,
  locale: "zh" | "en" = "zh",
): TypographyViewSummary {
  if (state.kind === "missing") {
    return { status: "missing", badges: [], rows: [] };
  }
  if (state.kind === "error") {
    return { status: "error", error: state.reason, badges: [], rows: [] };
  }
  const { spec } = state;
  const rows: TypographySummaryRow[] = [];
  if (spec.body) {
    rows.push({
      key: "body",
      label: locale === "zh" ? "正文" : "Body",
      value: formatParagraphSpec(spec.body, locale),
    });
  }
  if (spec.headings) {
    for (const level of HEADING_LEVELS) {
      const heading = spec.headings[level];
      if (!heading) continue;
      rows.push({
        key: `heading_${level}`,
        label: locale === "zh" ? `${level} 级标题` : `Heading ${level}`,
        value: formatParagraphSpec(heading, locale),
      });
    }
  }
  if (spec.list) {
    rows.push({
      key: "list",
      label: locale === "zh" ? "列表" : "List",
      value: formatParagraphSpec(spec.list, locale),
    });
  }
  if (spec.table) {
    rows.push({
      key: "table",
      label: locale === "zh" ? "表格" : "Table",
      value: formatTableSpec(spec.table, locale),
    });
  }
  if (spec.image?.defaultAlignment) {
    const alignText = formatAlignment(spec.image.defaultAlignment, locale);
    rows.push({
      key: "image",
      label: locale === "zh" ? "图片" : "Images",
      value: locale === "zh" ? `默认${alignText}` : `Default ${alignText}`,
    });
  }
  return {
    status: "configured",
    ...(spec.sourceNote !== undefined ? { sourceNote: spec.sourceNote } : {}),
    badges: buildBadges(spec, locale),
    rows,
  };
}
