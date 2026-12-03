import type { Token, Tokens, TokensList } from 'marked';
import { createCjkMarked } from './cjk-markdown.js';
import { assertXmlCharacters, escapeXml, injectHighlightYellow, xmlElements } from './xml.js';
import { captionedCellImage, startCellBlocks, terminateCellBlocks } from './image-insert.js';
import { layoutBox } from './layout.js';
import {
  buildParagraphPrXml,
  buildRunPrXml,
  mergeParagraphPrXml,
  type TypographyHeadingLevel,
  type TypographyParagraphSpec,
  type TypographyRunSpec,
  type TypographySpec,
} from './typography.js';

const docxMarked = createCjkMarked();

type InlineFlags = { bold?: boolean; italic?: boolean };

export interface MarkdownImageRef { href: string; placeholder: string; }

/** Parse images as Markdown tokens, so code blocks and literal punctuation are not mistaken for references. */
export function markdownImageTokens(markdown: string): { tokens: TokensList; images: MarkdownImageRef[] } {
  const tokens = docxMarked.lexer(markdown), images: MarkdownImageRef[] = [];
  docxMarked.walkTokens(tokens, token => {
    if (token.type !== 'image') return;
    const image = token as Tokens.Image;
    let placeholder = `SEAL_MD_IMAGE_${images.length}_END`;
    while (markdown.includes(placeholder)) placeholder += '_';
    images.push({ href: image.href, placeholder });
    Object.assign(token, { type: 'text', raw: placeholder, text: placeholder });
  });
  return { tokens, images };
}

export function layoutCaptionedImages(xml: string, images: ReadonlyMap<string, { paragraph: string; width: number; atomic?: boolean }>, insideCell = false): string {
  if (!images.size) return xml;
  const elements = xmlElements(xml);
  const children = new Map<number, number[]>();
  for (const [index, { parent }] of elements.entries()) {
    if (parent === null) continue;
    const siblings = children.get(parent) ?? [];
    siblings.push(index);
    children.set(parent, siblings);
  }
  const paragraphs: Array<{ start: number; end: number; value: string }> = [];
  for (const [index, element] of elements.entries()) {
    if (element.name !== 'w:p') continue;
    const inCell = insideCell || element.parent !== null && elements[element.parent].name === 'w:tc';
    const nodes = children.get(index) ?? [];
    const properties = nodes.map(item => elements[item]).find(child => child.name === 'w:pPr');
    const start = properties?.end ?? element.openEnd;
    let cursor = start, output = '';
    const textParagraph = (end: number): string => cursor < end
      ? xml.slice(element.start, start) + xml.slice(cursor, end) + xml.slice(element.closeStart, element.end)
      : '';
    for (const runIndex of nodes) {
      const run = elements[runIndex];
      if (run.name !== 'w:r') continue;
      const text = children.get(runIndex)?.map(item => elements[item]).find(child => child.name === 'w:t');
      const picture = text && images.get(xml.slice(text.openEnd, text.closeStart));
      if (picture === undefined) continue;
      output += textParagraph(run.start) + (inCell && picture.atomic !== false ? captionedCellImage(picture.paragraph, picture.width) : picture.paragraph);
      cursor = run.end;
    }
    if (cursor !== start) {
      output += textParagraph(element.closeStart);
      const parent = element.parent;
      if (parent !== null && elements[parent].name === 'w:tc') {
        const blocks = children.get(parent)?.filter(child => elements[child].name !== 'w:tcPr');
        if (blocks?.[0] === index) output = startCellBlocks(output);
        if (blocks?.at(-1) === index) output = terminateCellBlocks(output);
      }
      paragraphs.push({ start: element.start, end: element.end, value: output });
    }
  }
  return paragraphs.reverse().reduce((output, item) => output.slice(0, item.start) + item.value + output.slice(item.end), xml);
}

function runs(tokens: readonly Token[], flags: InlineFlags = {}, baseRunSpec?: TypographyRunSpec): string {
  return tokens.map(token => {
    if (token.type === 'strong') return runs((token as Tokens.Strong).tokens, { ...flags, bold: true }, baseRunSpec);
    if (token.type === 'em') return runs((token as Tokens.Em).tokens, { ...flags, italic: true }, baseRunSpec);
    if (token.type === 'link') return runs((token as Tokens.Link).tokens, flags, baseRunSpec);
    if (token.type === 'image') throw new Error('Markdown 图片必须通过图片插入能力处理');
    if (token.type === 'br') return '<w:r><w:br/></w:r>';
    if (token.type === 'html') {
      if (/^<br\s*\/?>$/i.test(token.raw.trim())) return '<w:r><w:br/></w:r>';
      throw new Error('Markdown 内不支持原始 HTML');
    }
    const text = 'text' in token && typeof token.text === 'string' ? token.text : token.raw;
    const properties = baseRunSpec
      ? buildRunPrXml(baseRunSpec, flags)
      : (flags.bold || flags.italic ? `<w:rPr>${flags.bold ? '<w:b/>' : ''}${flags.italic ? '<w:i/>' : ''}</w:rPr>` : '');
    return `<w:r>${properties}<w:t xml:space="preserve">${escapeXml(text)}</w:t></w:r>`;
  }).join('');
}

function paragraph(content: string, properties = ''): string { return `<w:p>${properties}${content}</w:p>`; }

export function markdownBlocks(markdown: string, options: { paragraphProperties?: string; headingStyles?: ReadonlyMap<number, string>; yellow?: boolean; tokens?: TokensList; widthTwips?: number; typography?: TypographySpec } = {}): { xml: string; missingHeadings: number[] } {
  assertXmlCharacters(markdown);
  const missing = new Set<number>(), normal = options.paragraphProperties ?? '';
  const typography = options.typography;
  const bodySpec = typography?.body;
  const bodyPPr = bodySpec ? mergeParagraphPrXml(normal, bodySpec) : normal;
  const bodyRunSpec: TypographyRunSpec | undefined = bodySpec;
  const listSpec: TypographyParagraphSpec | undefined = typography
    ? typography.list
      ? {
          ...typography.body,
          ...typography.list,
          ...(typography.list.lineSpacing !== undefined && typography.list.lineRule === undefined
            ? { lineRule: 'auto' as const }
            : {}),
        }
      : typography.body
    : undefined;
  const listPPr = listSpec ? mergeParagraphPrXml(normal, listSpec) : normal;
  const listPrefixRPr = listSpec ? buildRunPrXml(listSpec) : '';
  const tableSpec = typography?.table;
  const bodyFontFallback: TypographyRunSpec | undefined = typography?.body && (typography.body.eastAsiaFont !== undefined || typography.body.asciiFont !== undefined)
    ? {
        ...(typography.body.eastAsiaFont !== undefined ? { eastAsiaFont: typography.body.eastAsiaFont } : {}),
        ...(typography.body.asciiFont !== undefined ? { asciiFont: typography.body.asciiFont } : {}),
      }
    : undefined;
  const tableBodySpec = tableSpec?.body
    ? { ...bodyFontFallback, ...tableSpec.body }
    : bodyFontFallback;
  const tableHeaderSpec = tableSpec?.header
    ? { ...tableBodySpec, bold: true, ...tableSpec.header }
    : tableBodySpec
      ? { ...tableBodySpec, bold: true }
      : undefined;
  const borderColor = tableSpec?.borderColor ?? 'auto';
  const borderSize = tableSpec?.borderSizeEighthPt ?? 4;
  const headerFill = tableSpec?.header?.fillColor ?? 'F2F2F2';
  const vTwips = tableSpec?.cellPaddingVerticalPt !== undefined ? Math.round(tableSpec.cellPaddingVerticalPt * 20) : 0;
  const hTwips = tableSpec?.cellPaddingHorizontalPt !== undefined ? Math.round(tableSpec.cellPaddingHorizontalPt * 20) : 120;

  const render = (tokens: readonly Token[]): string => tokens.map(token => {
    if (token.type === 'space') return '';
    if (token.type === 'heading') {
      const heading = token as Tokens.Heading;
      const style = options.headingStyles?.get(heading.depth);
      if (!style) missing.add(heading.depth);
      const outlineLvl = Math.max(0, Math.min(8, heading.depth - 1));
      const headingSpec = typography?.headings?.[String(heading.depth) as TypographyHeadingLevel];
      if (headingSpec) {
        const properties = buildParagraphPrXml(headingSpec, {
          pStyle: style,
          outlineLvl: style ? undefined : outlineLvl,
          defaultKeepNext: true,
        });
        return paragraph(
          runs(heading.tokens, { bold: !style && headingSpec.bold === undefined ? true : undefined }, headingSpec),
          properties,
        );
      }
      if (style) {
        return paragraph(runs(heading.tokens, {}), `<w:pPr><w:pStyle w:val="${escapeXml(style)}"/><w:keepNext/></w:pPr>`);
      }
      const fallbackFontPt = heading.depth === 1 ? 16 : heading.depth === 2 ? 14 : heading.depth === 3 ? 13 : 12;
      const fallbackRunSpec: TypographyRunSpec = {
        ...(bodyFontFallback ?? {}),
        bold: true,
        fontSizePt: fallbackFontPt,
      };
      const properties = `<w:pPr><w:keepNext/><w:snapToGrid w:val="0"/><w:spacing w:before="160" w:after="80" w:line="280" w:lineRule="auto"/><w:jc w:val="left"/><w:outlineLvl w:val="${outlineLvl}"/></w:pPr>`;
      return paragraph(runs(heading.tokens, { bold: true }, fallbackRunSpec), properties);
    }
    if (token.type === 'paragraph' || token.type === 'text') {
      const inline = 'tokens' in token && Array.isArray(token.tokens) ? token.tokens : docxMarked.lexer(token.raw)[0]?.type === 'paragraph' ? (docxMarked.lexer(token.raw)[0] as Tokens.Paragraph).tokens : [];
      return paragraph(runs(inline, {}, bodyRunSpec), bodyPPr);
    }
    if (token.type === 'list') return (token as Tokens.List).items.map((item, index) => {
      const list = token as Tokens.List;
      const prefix = list.ordered ? `${Number(list.start) + index}. ` : '• ';
      const first = item.tokens[0];
      const inline = first && 'tokens' in first && Array.isArray(first.tokens) ? first.tokens : [];
      return paragraph(`<w:r>${listPrefixRPr}<w:t xml:space="preserve">${escapeXml(prefix)}</w:t></w:r>${runs(inline, {}, listSpec)}`, listPPr) + render(item.tokens.slice(1));
    }).join('');
    if (token.type === 'blockquote') return render((token as Tokens.Blockquote).tokens);
    if (token.type === 'table') {
      const table = token as Tokens.Table;
      const width = Math.max(1, Math.floor(options.widthTwips ?? layoutBox('<w:document><w:body/></w:document>', 0).width / 635));
      const colCount = Math.max(1, table.header.length);
      const widths = table.header.map((_, index) => Math.floor(width * (index + 1) / colCount) - Math.floor(width * index / colCount));
      const borders = ['top', 'left', 'bottom', 'right', 'insideH', 'insideV']
        .map(edge => `<w:${edge} w:val="single" w:sz="${borderSize}" w:space="0" w:color="${escapeXml(borderColor)}"/>`)
        .join('');
      const margins = `<w:top w:w="${vTwips}" w:type="dxa"/><w:left w:w="${hTwips}" w:type="dxa"/><w:bottom w:w="${vTwips}" w:type="dxa"/><w:right w:w="${hTwips}" w:type="dxa"/>`;
      const row = (cells: readonly Tokens.TableCell[], isHeader: boolean) => {
        const trPr = isHeader ? '<w:trPr><w:cantSplit/><w:tblHeader/></w:trPr>' : '<w:trPr><w:cantSplit/></w:trPr>';
        return `<w:tr>${trPr}${cells.map((cell, index) => {
          const colWidth = widths[index] ?? widths.at(-1) ?? width;
          const mdAlign = table.align?.[index];
          const align = mdAlign === 'left' || mdAlign === 'center' || mdAlign === 'right'
            ? mdAlign
            : (isHeader ? tableSpec?.header?.alignment : tableSpec?.body?.alignment);
          const cellParaSpec: TypographyParagraphSpec | undefined =
            align !== undefined || tableSpec?.body?.lineSpacing !== undefined
              ? {
                  ...(align !== undefined ? { alignment: align } : {}),
                  ...(tableSpec?.body?.lineRule !== undefined ? { lineRule: tableSpec.body.lineRule } : {}),
                  ...(tableSpec?.body?.lineSpacing !== undefined ? { lineSpacing: tableSpec.body.lineSpacing } : {}),
                }
              : undefined;
          const pPr = cellParaSpec ? buildParagraphPrXml(cellParaSpec, { includeRunPr: false }) : '';
          const cellRunSpec = isHeader ? tableHeaderSpec : tableBodySpec;
          const tcPr = isHeader
            ? `<w:tcPr><w:tcW w:w="${colWidth}" w:type="dxa"/><w:shd w:val="clear" w:color="auto" w:fill="${escapeXml(headerFill)}"/><w:vAlign w:val="center"/></w:tcPr>`
            : `<w:tcPr><w:tcW w:w="${colWidth}" w:type="dxa"/><w:vAlign w:val="center"/></w:tcPr>`;
          return `<w:tc>${tcPr}${paragraph(runs(cell.tokens, isHeader && !cellRunSpec ? { bold: true } : {}, cellRunSpec), pPr)}</w:tc>`;
        }).join('')}</w:tr>`;
      };
      return `<w:tbl><w:tblPr><w:tblW w:w="${width}" w:type="dxa"/><w:tblBorders>${borders}</w:tblBorders><w:tblLayout w:type="fixed"/><w:tblCellMar>${margins}</w:tblCellMar></w:tblPr><w:tblGrid>${widths.map(value => `<w:gridCol w:w="${value}"/>`).join('')}</w:tblGrid>${row(table.header, true)}${table.rows.map(item => row(item, false)).join('')}</w:tbl>`;
    }
    if (token.type === 'code') return paragraph(`<w:r>${buildRunPrXml(bodyRunSpec)}<w:t xml:space="preserve">${escapeXml(token.text)}</w:t></w:r>`, bodyPPr);
    if (token.type === 'html' && /^<!--\s*pagebreak\s*-->$/i.test(token.raw.trim())) return '<w:p><w:r><w:br w:type="page"/></w:r></w:p>';
    if (token.type === 'hr') return paragraph(`<w:r>${buildRunPrXml(bodyRunSpec)}<w:t>---</w:t></w:r>`, bodyPPr);
    throw new Error(`不支持的 Markdown 内容：${token.type}`);
  }).join('');
  let xml = render(options.tokens ?? docxMarked.lexer(markdown));
  if (options.yellow) {
    const elements = xmlElements(xml);
    const replacements = elements.flatMap((element, index) => {
      if (element.name !== 'w:r') return [];
      const properties = elements.find(candidate => candidate.parent === index && candidate.name === 'w:rPr');
      return properties
        ? [{ start: properties.start, end: properties.end, value: injectHighlightYellow(xml.slice(properties.start, properties.end)) }]
        : [{ start: element.openEnd, end: element.openEnd, value: injectHighlightYellow('') }];
    }).sort((a, b) => b.start - a.start);
    xml = replacements.reduce((result, item) => result.slice(0, item.start) + item.value + result.slice(item.end), xml);
  }
  return { xml, missingHeadings: [...missing].sort((a, b) => a - b) };
}
