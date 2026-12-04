import { test } from 'node:test';
import assert from 'node:assert/strict';
import fs from 'node:fs/promises';
import path from 'node:path';
import { randomUUID } from 'node:crypto';
import sharp from 'sharp';
import { SaxesParser } from 'saxes';
import { KnowledgeBase } from '../src/core/kb/index.js';
import { checkDraft } from '../src/core/bid/check.js';
import { editBidDraft } from '../src/core/bid/edit.js';
import { confirmPending } from '../src/core/bid/human-review.js';
import { finalizeDraftMarkers } from '../src/core/bid/finalize.js';
import { sealLedger } from '../src/core/bid/ledger-integrity.js';
import type { BidLedger, ProjectMetadata } from '../src/core/bid/project.js';
import {
  extractFirstParagraphPr,
  parseDocumentBody,
  readZip,
  sanitizeInsertedBodyParagraphPr,
  sha256Hex,
  writeZip,
} from '../src/core/docx/index.js';
import { auditImageLayout, layoutBox, shouldSuppressPageBreakAfterKeptHeading } from '../src/core/docx/layout.js';
import { markdownBlocks } from '../src/core/docx/markdown.js';
import { outline, usableHeadingStyles } from '../src/core/docx/outline.js';
import { auditSealPending } from '../src/core/docx/pending-audit.js';
import { buildRowCopies } from '../src/core/docx/row-copies.js';
import { sealRanges } from '../src/core/docx/seal-ranges.js';
import { applyTextBatch } from '../src/core/docx/text-batch.js';
import { editTextDocument } from '../src/core/docx/text-document.js';
import { applyInsertToc, findTopLevelTocFields } from '../src/core/docx/toc.js';
import { buildParagraphPrXml } from '../src/core/docx/typography.js';
import { validatePackageStructure } from '../src/core/docx/package-structure.js';
import { editableText, visibleRunProperties } from '../src/core/docx/visible-surgery.js';
import { resolveAddress } from '../src/core/docx/addresses.js';
import { xmlElements } from '../src/core/docx/xml.js';
import { parseMarkdownBlocks, type MarkdownInline } from '../src/workbench/markdown-view.js';
import { runProject } from '../src/shells/cli/project-v2.js';
import { findSofficeBinary, NodeHostPort } from '../src/shells/node-host.js';

const enc = (s: string) => new TextEncoder().encode(s);
const dec = (b: Uint8Array) => new TextDecoder('utf-8', { fatal: true }).decode(b);
const xmlOf = async (bytes: Uint8Array) => dec((await readZip(bytes)).get('word/document.xml')!);

const CONTENT_TYPES =
  '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="xml" ContentType="application/xml"/><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="png" ContentType="image/png"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/><Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/></Types>';

const ROOT_RELS =
  '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>';

async function makeDoc(bodyXml: string, stylesXml = '<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"/>', sectPr = '<w:sectPr><w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440"/></w:sectPr>'): Promise<Uint8Array> {
  return writeZip(
    new Map([
      ['[Content_Types].xml', enc(CONTENT_TYPES)],
      ['_rels/.rels', enc(ROOT_RELS)],
      ['word/styles.xml', enc(stylesXml)],
      [
        'word/document.xml',
        enc(`<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><w:body>${bodyXml}${sectPr}</w:body></w:document>`),
      ],
    ]),
  );
}

test('layout overhaul 1: CJK punctuation-flanked **bold** parses cleanly in both Word and Workbench without leaking **', () => {
  const md = [
    '**（一）响应声明：**本项目完全满足招标要求。',
    '',
    '**合成科技。**后续段落同时包含**条款甲：**第一项与**条款乙：**第二项，以及**(ISO9001)**认证。',
    '',
    '保留字面星号 `**codespan**` 与转义 \\*\\*escaped\\*\\*。',
  ].join('\n');

  const word = markdownBlocks(md);
  const plain = editableText(word.xml);
  assert.doesNotMatch(plain, /（一）响应声明：\*\*|\*\*合成科技|条款甲：\*\*|\*\*条款乙|ISO9001\)\*\*/);
  assert.match(plain, /（一）响应声明：本项目完全满足招标要求。/);
  assert.match(plain, /\*\*codespan\*\*/);
  assert.match(plain, /\*\*escaped\*\*/);
  const boldTexts = [...word.xml.matchAll(/<w:r><w:rPr><w:b\/>(?:<w:bCs\/>)?<\/w:rPr><w:t[^>]*>([^<]+)<\/w:t><\/w:r>/g)].map(m => m[1]);
  assert.ok(boldTexts.includes('（一）响应声明：'));
  assert.ok(boldTexts.includes('合成科技。'));
  assert.ok(boldTexts.includes('条款甲：'));
  assert.ok(boldTexts.includes('条款乙：'));
  assert.ok(boldTexts.includes('(ISO9001)'));
  assert.doesNotThrow(() => new SaxesParser({ xmlns: true }).write(`<root xmlns:w="word">${word.xml}</root>`).close());

  const wbBlocks = parseMarkdownBlocks(md);
  const strongs = wbBlocks
    .flatMap(b => (b.kind === 'paragraph' ? b.children : []))
    .filter((node): node is Extract<MarkdownInline, { kind: 'strong' }> => node.kind === 'strong')
    .map(node => node.children.map(child => ('text' in child ? child.text : '')).join(''));
  assert.ok(strongs.includes('（一）响应声明：'));
  assert.ok(strongs.includes('合成科技。'));
  assert.ok(strongs.includes('条款甲：'));
  assert.ok(strongs.includes('条款乙：'));
  assert.ok(strongs.includes('(ISO9001)'));
});

test('layout overhaul 2: snapToGrid=0 is emitted whenever spacing or lineSpacing is active on inserted body & typography paragraphs', () => {
  const sanitized = sanitizeInsertedBodyParagraphPr(
    '<w:pPr><w:pStyle w:val="Normal"/><w:snapToGrid w:val="1"/><w:spacing w:line="360" w:lineRule="auto"/><w:ind w:firstLine="420"/></w:pPr>',
  );
  assert.equal((sanitized.match(/<w:snapToGrid w:val="0"\/>/g) ?? []).length, 1);
  assert.doesNotMatch(sanitized, /w:val="1"/);

  const withoutSpacing = sanitizeInsertedBodyParagraphPr('<w:pPr><w:ind w:firstLine="420"/></w:pPr>');
  assert.doesNotMatch(withoutSpacing, /snapToGrid/);

  const docXml = '<w:document xmlns:w="word"><w:body><w:p><w:pPr><w:spacing w:line="360" w:lineRule="auto"/></w:pPr><w:r><w:t>锚点</w:t></w:r></w:p><w:sectPr/></w:body></w:document>';
  const batched = applyTextBatch(docXml, [{ op: 'insert', at: 'p:0', position: 'after', markdown: '新增正文' }]);
  const insertedPPr = extractFirstParagraphPr(parseDocumentBody(batched).blocks[1].xml);
  assert.match(insertedPPr, /<w:snapToGrid w:val="0"\/>/);

  const typoWithLineSpacing = buildParagraphPrXml({ lineSpacing: 1.5, lineRule: 'auto' }, {});
  assert.match(typoWithLineSpacing, /<w:snapToGrid w:val="0"\/>/);
  const typoNoLineSpacing = buildParagraphPrXml({ spaceBeforePt: 6 }, {});
  assert.doesNotMatch(typoNoLineSpacing, /snapToGrid/);
});

test('layout overhaul 3: insert_rows after a tblHeader row borrows clean sibling body row or strips header shading/bold/tblHeader', () => {
  const headerCell = (text: string) =>
    `<w:tc><w:tcPr><w:tcW w:w="3000" w:type="dxa"/><w:tcBorders><w:bottom w:val="single" w:sz="4"/></w:tcBorders><w:shd w:val="clear" w:color="auto" w:fill="F2F2F2"/></w:tcPr><w:p><w:r><w:rPr><w:b/><w:bCs/><w:color w:val="000000"/></w:rPr><w:t>${text}</w:t></w:r></w:p></w:tc>`;
  const bodyCell = (text: string) =>
    `<w:tc><w:tcPr><w:tcW w:w="3000" w:type="dxa"/><w:tcBorders><w:bottom w:val="single" w:sz="4"/></w:tcBorders></w:tcPr><w:p><w:pPr><w:jc w:val="center"/></w:pPr><w:r><w:rPr><w:sz w:val="21"/></w:rPr><w:t>${text}</w:t></w:r></w:p></w:tc>`;

  const wrapDoc = (tblXml: string) =>
    `<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body>${tblXml}<w:sectPr/></w:body></w:document>`;
  const identities = { drawing: 1, anchor: 1, usedDrawings: new Set<number>(), usedAnchors: new Set<number>() };

  // Case A: clean matching sibling body row exists -> borrows body row properties
  const tableWithBody = wrapDoc(
    `<w:tbl><w:tblGrid><w:gridCol w:w="3000"/><w:gridCol w:w="3000"/></w:tblGrid>` +
    `<w:tr><w:trPr><w:tblHeader/><w:cantSplit/></w:trPr>${headerCell('产品型号')}${headerCell('数量')}</w:tr>` +
    `<w:tr><w:trPr><w:cantSplit/></w:trPr>${bodyCell('EL-100')}${bodyCell('2台')}</w:tr>` +
    `</w:tbl>`,
  );
  const borrowed = buildRowCopies(tableWithBody, 't:0/r:0', [['EL-200', '4台']], false, structuredClone(identities), undefined, 'after');
  assert.doesNotMatch(borrowed, /<w:tblHeader\b/);
  assert.doesNotMatch(borrowed, /<w:shd\b/);
  assert.doesNotMatch(borrowed, /<w:b\/>/);
  assert.match(borrowed, /<w:jc w:val="center"\/>/);
  assert.equal(editableText(borrowed), 'EL-2004台');

  // Case B: only header row exists -> strips tblHeader, header shd, and active bold while preserving borders & color
  const headerOnlyTable = wrapDoc(
    `<w:tbl><w:tblGrid><w:gridCol w:w="3000"/><w:gridCol w:w="3000"/></w:tblGrid>` +
    `<w:tr><w:trPr><w:tblHeader/></w:trPr>${headerCell('名称')}${headerCell('参数')}</w:tr>` +
    `</w:tbl>`,
  );
  const stripped = buildRowCopies(headerOnlyTable, 't:0/r:0', [['传感器', '满足']], false, structuredClone(identities), undefined, 'after');
  assert.doesNotMatch(stripped, /<w:tblHeader\b/);
  assert.doesNotMatch(stripped, /<w:shd\b/);
  assert.doesNotMatch(stripped, /<w:b\b|<w:bCs\b/);
  assert.match(stripped, /<w:tcBorders>/);
  assert.match(stripped, /w:val="000000"/);

  // mode: 'replace' keeps original formatting untouched
  const replaced = buildRowCopies(headerOnlyTable, 't:0/r:0', [['新表头', '说明']], false, structuredClone(identities), undefined, 'replace');
  assert.match(replaced, /<w:tblHeader\/>/);
  assert.match(replaced, /w:fill="F2F2F2"/);

  // Case C: header-only fallback carrying cnfStyle + style-inherited bold (pStyle) strips cnfStyle & explicitly sets non-bold
  const styledHeaderTable = wrapDoc(
    `<w:tbl><w:tblGrid><w:gridCol w:w="3000"/><w:gridCol w:w="3000"/></w:tblGrid>` +
    `<w:tr><w:trPr><w:tblHeader/><w:cnfStyle w:firstRow="1"/></w:trPr>` +
    `<w:tc><w:tcPr><w:tcW w:w="3000" w:type="dxa"/></w:tcPr><w:p><w:pPr><w:pStyle w:val="TblHdr"/></w:pPr><w:r><w:t>列A</w:t></w:r></w:p></w:tc>` +
    `<w:tc><w:tcPr><w:tcW w:w="3000" w:type="dxa"/></w:tcPr><w:p><w:pPr><w:pStyle w:val="TblHdr"/></w:pPr><w:r><w:t>列B</w:t></w:r></w:p></w:tc>` +
    `</w:tr></w:tbl>`,
  );
  const tblHdrStyles =
    '<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">' +
    '<w:style w:type="paragraph" w:styleId="TblHdr"><w:rPr><w:b/></w:rPr></w:style>' +
    '</w:styles>';
  const strippedInherited = buildRowCopies(styledHeaderTable, 't:0/r:0', [['数据A', '数据B']], false, structuredClone(identities), undefined, 'after', tblHdrStyles);
  assert.doesNotMatch(strippedInherited, /<w:cnfStyle\b/);
  assert.match(strippedInherited, /<w:b w:val="0"\/><w:bCs w:val="0"\/>/);
});

test('layout overhaul 4: usableHeadingStyles rejects polluted template heading styles and uses descending left-aligned bold fallbacks', () => {
  const stylesXml =
    '<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">' +
    '<w:style w:type="paragraph" w:styleId="H1Good"><w:name w:val="heading 1"/><w:pPr><w:outlineLvl w:val="0"/></w:pPr><w:rPr><w:b/><w:sz w:val="32"/></w:rPr></w:style>' +
    // omitted w:type (defaults to paragraph) & szCs-only healthy H2
    '<w:style w:styleId="H2Good"><w:name w:val="heading 2"/><w:pPr><w:outlineLvl w:val="1"/></w:pPr><w:rPr><w:szCs w:val="28"/></w:rPr></w:style>' +
    // Polluted H3 (underlined)
    '<w:style w:type="paragraph" w:styleId="H3Underlined"><w:name w:val="heading 3"/><w:pPr><w:outlineLvl w:val="2"/></w:pPr><w:rPr><w:u w:val="single"/><w:sz w:val="26"/></w:rPr></w:style>' +
    // Polluted H4 (centered 10pt cover style)
    '<w:style w:type="paragraph" w:styleId="H4Cover"><w:name w:val="heading 4"/><w:pPr><w:jc w:val="center"/><w:outlineLvl w:val="3"/></w:pPr><w:rPr><w:sz w:val="20"/></w:rPr></w:style>' +
    // Polluted H5 (vanish)
    '<w:style w:type="paragraph" w:styleId="H5Hidden"><w:name w:val="heading 5"/><w:pPr><w:outlineLvl w:val="4"/></w:pPr><w:rPr><w:vanish/><w:sz w:val="22"/></w:rPr></w:style>' +
    '</w:styles>';

  const usable = usableHeadingStyles(stylesXml);
  assert.equal(usable.get(1), 'H1Good');
  assert.equal(usable.get(2), 'H2Good');
  assert.equal(usable.has(3), false);
  assert.equal(usable.has(4), false);
  assert.equal(usable.has(5), false);

  const rendered = markdownBlocks('# 第一章\n\n## 第一节\n\n### 条款一\n\n#### 附件封面', { headingStyles: usable });
  assert.deepEqual(rendered.missingHeadings, [3, 4]);
  assert.match(rendered.xml, /<w:pStyle w:val="H1Good"\/><w:keepNext\/>/);
  assert.match(rendered.xml, /<w:pStyle w:val="H2Good"\/><w:keepNext\/>/);
  assert.doesNotMatch(rendered.xml, /H3Underlined|H4Cover/);
  assert.match(rendered.xml, /<w:keepNext\/><w:snapToGrid w:val="0"\/><w:spacing w:before="160" w:after="80" w:line="280" w:lineRule="auto"\/><w:jc w:val="left"\/><w:outlineLvl w:val="2"\/>/);
  assert.match(rendered.xml, /<w:keepNext\/><w:snapToGrid w:val="0"\/><w:spacing w:before="160" w:after="80" w:line="280" w:lineRule="auto"\/><w:jc w:val="left"\/><w:outlineLvl w:val="3"\/>/);

  const missingSizes = markdownBlocks('# 一级\n\n## 二级\n\n### 三级\n\n#### 四级').xml
    .match(/<w:sz w:val="(\d+)"\/>/g)
    ?.map(m => Number(/\d+/.exec(m)![0]));
  assert.deepEqual(missingSizes, [32, 28, 26, 24]);
});

test('layout overhaul 5: pageBreakBefore works cleanly across insert (paragraph & table), copy_from_kb (markdown & docx), and TypographyParagraphSpec', async t => {
  const home = path.resolve('.tmp', `layout-pb-${randomUUID()}`);
  const prev = process.env.SEAL_HOME;
  process.env.SEAL_HOME = home;
  await fs.mkdir(home, { recursive: true });
  t.after(async () => {
    if (prev === undefined) delete process.env.SEAL_HOME;
    else process.env.SEAL_HOME = prev;
    await fs.rm(home, { recursive: true, force: true });
  });

  // TypographyParagraphSpec element ordering: keepNext -> pageBreakBefore -> snapToGrid per CT_PPrBase schema order
  const typoPPr = buildParagraphPrXml({ pageBreakBefore: true, lineSpacing: 1.5 }, { pStyle: 'Heading2', defaultKeepNext: true });
  assert.match(typoPPr, /^<w:pPr><w:pStyle w:val="Heading2"\/><w:keepNext\/><w:pageBreakBefore\/><w:snapToGrid w:val="0"\/>/);

  // table-first insert with pageBreakBefore puts pageBreakBefore on first cell paragraph
  const tableInsertDoc = await makeDoc('<w:p><w:r><w:t>前置段</w:t></w:r></w:p>');
  const withTblBreak = await editTextDocument(tableInsertDoc, [
    { op: 'insert', at: 'p:0', position: 'after', markdown: '| 甲 | 乙 |\n| --- | --- |\n| 1 | 2 |', pageBreakBefore: true },
  ]);
  const tblBlock = parseDocumentBody(await xmlOf(withTblBreak)).blocks[1];
  assert.equal(tblBlock.kind, 'table');
  assert.match(tblBlock.xml, /<w:tc>[\s\S]*?<w:pPr>[\s\S]*?<w:pageBreakBefore\/>/);

  // copy_from_kb in BOTH markdown and docx modes honors pageBreakBefore
  const host = new NodeHostPort();
  const kb = new KnowledgeBase(host, path.join(home, 'vaults'));
  const vault = await kb.createVault({ vaultId: 'pb-vault', name: '分页测试库' });
  const matMd = await kb.save(vault.vaultId, {
    action: 'create',
    kind: 'material',
    fields: { title: '独立材料A', category: '资质说明' },
    body: '### 资质A标题\n\n材料A正文。',
  });
  const sourceDocxPath = path.join(home, 'source.docx');
  await fs.writeFile(sourceDocxPath, await makeDoc('<w:p><w:pPr><w:outlineLvl w:val="0"/></w:pPr><w:r><w:t>源DOCX附件标题</w:t></w:r></w:p><w:p><w:r><w:t>源DOCX正文</w:t></w:r></w:p>'));
  const ingested = await kb.ingestMaterials(vault.vaultId, [{ kind: 'docx', sourcePath: sourceDocxPath, originalPath: sourceDocxPath }], path.join(home, 'stage'));
  const cand = await kb.getCandidate(vault.vaultId, ingested.candidates[0].id);
  const matDocx = await kb.save(vault.vaultId, {
    action: 'create',
    kind: 'material',
    fields: { title: '独立材料B', category: '资质说明', sourceDocx: cand.fields.sourceDocx, sourceRange: 'p:0..p:1' },
    body: '源DOCX附件标题\n\n源DOCX正文',
  });

  const tenderPath = path.join(home, 'tender.docx');
  await fs.writeFile(tenderPath, await makeDoc('<w:p><w:r><w:t>占位1</w:t></w:r></w:p><w:p><w:r><w:t>占位2</w:t></w:r></w:p><w:p><w:r><w:t>占位3</w:t></w:r></w:p>'));
  const projRoot = path.join(home, 'proj');
  await runProject(host, ['init', '--root', projRoot, '--name', '分页测试', '--deadline', '2028-12-31', '--vault', vault.vaultId, '--tender', tenderPath]);
  await runProject(host, ['extract', '--project', projRoot, '--tender', 'tender/1.docx', '--draft', 'bid', '--ranges', '[{"from":"p:0","to":"p:2"}]']);

  await runProject(host, [
    'edit',
    '--project', projRoot,
    '--draft', 'bid',
    '--ops',
    JSON.stringify([
      { op: 'insert', at: 'p:0', position: 'after', markdown: '### 自拟独立页\n\n内容。', pageBreakBefore: true },
      { op: 'copy_from_kb', at: 'p:1', position: 'after', kbId: matMd.id, mode: 'markdown', pageBreakBefore: true },
      { op: 'copy_from_kb', at: 'p:2', position: 'after', kbId: matDocx.id, mode: 'docx', pageBreakBefore: true },
    ]),
  ]);

  const draftXml = await xmlOf(await fs.readFile(path.join(projRoot, 'draft/bid.docx')));
  assert.equal((draftXml.match(/<w:pageBreakBefore\/>/g) ?? []).length, 3);
});

test('layout overhaul 6: layoutBox reserves preceding kept heading height so heading + portrait image stay on one page', async () => {
  const portrait = await sharp({ create: { width: 1200, height: 1800, channels: 3, background: '#1f6feb' } }).png().toBuffer();
  const base = await makeDoc(
    '<w:p><w:pPr><w:keepNext/><w:spacing w:before="160" w:after="80" w:line="280" w:lineRule="auto"/></w:pPr><w:r><w:rPr><w:b/><w:sz w:val="28"/></w:rPr><w:t>四、独立资质文件（紧跟整页竖图）</w:t></w:r></w:p>',
  );
  const edited = await editTextDocument(base, [{ op: 'insert_image', at: 'p:0', image: portrait, alignment: 'center' }]);
  const xml = await xmlOf(edited);
  const stylesXml = dec((await readZip(edited)).get('word/styles.xml')!);

  assert.deepEqual(auditImageLayout(xml, stylesXml), []);
  const imgIdx = xml.indexOf('<w:drawing');
  const boxWithHeading = layoutBox(xml, imgIdx, { stylesXml });
  const standaloneXml = xml.replace(/<w:keepNext\/>/g, '');
  const boxStandalone = layoutBox(standaloneXml, standaloneXml.indexOf('<w:drawing'), { stylesXml });
  assert.ok(boxWithHeading.height < boxStandalone.height, 'Preceding kept heading must reduce available image height');

  if (findSofficeBinary()) {
    const pages = await new NodeHostPort().extractDocxPageTexts(edited);
    assert.equal(pages.length, 1, `Kept heading + portrait image must fit on 1 page, got ${pages.length}`);
  }
});

test('layout overhaul 7: insert_toc supports maxLevel 1..6 and defaults minLevel=2 tenders to include H4 independent materials', async () => {
  const doc = await makeDoc(
    [
      '<w:p><w:r><w:t>目录</w:t></w:r></w:p>',
      '<w:p><w:pPr><w:outlineLvl w:val="1"/></w:pPr><w:r><w:t>二、资格审查资料</w:t></w:r></w:p>',
      '<w:p><w:pPr><w:outlineLvl w:val="2"/></w:pPr><w:r><w:t>（一）企业证照</w:t></w:r></w:p>',
      '<w:p><w:pPr><w:outlineLvl w:val="3"/></w:pPr><w:r><w:t>1. 营业执照</w:t></w:r></w:p>',
      '<w:p><w:pPr><w:outlineLvl w:val="5"/></w:pPr><w:r><w:t>a. 最深六级子项</w:t></w:r></w:p>',
    ].join(''),
  );

  // Auto maxLevel on H2-rooted tender -> min(6, 2 + 2) = 4 (captures H2, H3, H4!)
  const autoToc = applyInsertToc(await xmlOf(doc), { op: 'insert_toc', at: 'p:0', position: 'after' }, '');
  assert.deepEqual(autoToc.entries.map(e => [e.title, e.level]), [
    ['二、资格审查资料', 2],
    ['（一）企业证照', 3],
    ['1. 营业执照', 4],
  ]);
  assert.match(autoToc.xml, /TOC \\o "1-4" \\h \\z \\u/);

  // Auto maxLevel on H1-rooted tender containing H4 independent materials -> 1-4 (captures H1..H4, keeps H6 opt-in)
  const h1WithH4Doc = await makeDoc(
    [
      '<w:p><w:r><w:t>目录</w:t></w:r></w:p>',
      '<w:p><w:pPr><w:outlineLvl w:val="0"/></w:pPr><w:r><w:t>一、投标函</w:t></w:r></w:p>',
      '<w:p><w:pPr><w:outlineLvl w:val="1"/></w:pPr><w:r><w:t>3.1 核心资质</w:t></w:r></w:p>',
      '<w:p><w:pPr><w:outlineLvl w:val="2"/></w:pPr><w:r><w:t>3.1.1 生产许可</w:t></w:r></w:p>',
      '<w:p><w:pPr><w:outlineLvl w:val="3"/></w:pPr><w:r><w:t>3.1.1.1 制造许可证</w:t></w:r></w:p>',
      '<w:p><w:pPr><w:outlineLvl w:val="5"/></w:pPr><w:r><w:t>a. 六级细项</w:t></w:r></w:p>',
    ].join(''),
  );
  const autoH1WithH4 = applyInsertToc(await xmlOf(h1WithH4Doc), { op: 'insert_toc', at: 'p:0', position: 'after' }, '');
  assert.match(autoH1WithH4.xml, /TOC \\o "1-4" \\h \\z \\u/);
  assert.ok(autoH1WithH4.entries.some(e => e.level === 4 && e.title === '3.1.1.1 制造许可证'));
  assert.ok(!autoH1WithH4.entries.some(e => e.level === 6));

  // Auto maxLevel on H1-rooted tender with only H1..H3 still stays 1-3
  const h1Max3Doc = await makeDoc(
    [
      '<w:p><w:r><w:t>目录</w:t></w:r></w:p>',
      '<w:p><w:pPr><w:outlineLvl w:val="0"/></w:pPr><w:r><w:t>一、投标函</w:t></w:r></w:p>',
      '<w:p><w:pPr><w:outlineLvl w:val="1"/></w:pPr><w:r><w:t>1.1 响应</w:t></w:r></w:p>',
      '<w:p><w:pPr><w:outlineLvl w:val="2"/></w:pPr><w:r><w:t>1.1.1 承诺</w:t></w:r></w:p>',
    ].join(''),
  );
  const autoH1Max3 = applyInsertToc(await xmlOf(h1Max3Doc), { op: 'insert_toc', at: 'p:0', position: 'after' }, '');
  assert.match(autoH1Max3.xml, /TOC \\o "1-3" \\h \\z \\u/);

  // Explicit maxLevel: 6 includes level 6
  const fullBytes = await editTextDocument(doc, [{ op: 'insert_toc', at: 'p:0', position: 'after', maxLevel: 6 }]);
  const fullXml = await xmlOf(fullBytes);
  assert.match(fullXml, /TOC \\o "1-6" \\h \\z \\u/);
  assert.ok(fullXml.includes('a. 最深六级子项'));
  assert.equal(findTopLevelTocFields(fullXml).length, 1);

  await assert.rejects(() => editTextDocument(doc, [{ op: 'insert_toc', at: 'p:0', position: 'after', maxLevel: 7 as any }]), /1 至 6/);
});

test('layout overhaul 8: Option A clean unverified images keep clean Word layout while preserving C04/C05/C10 and tamper-proof media confirm/finalize', async t => {
  const home = path.resolve('.tmp', `layout-opt-a-${randomUUID()}`);
  const prev = process.env.SEAL_HOME;
  process.env.SEAL_HOME = home;
  await fs.mkdir(home, { recursive: true });
  t.after(async () => {
    if (prev === undefined) delete process.env.SEAL_HOME;
    else process.env.SEAL_HOME = prev;
    await fs.rm(home, { recursive: true, force: true });
  });

  const host = new NodeHostPort();
  const imgA = await sharp({ create: { width: 600, height: 400, channels: 3, background: '#0969da' } }).png().toBuffer();
  const imgB = await sharp({ create: { width: 600, height: 400, channels: 3, background: '#cf222e' } }).png().toBuffer();
  const kb = new KnowledgeBase(host, path.join(home, 'vaults'));
  const vault = await kb.createVault({ vaultId: 'opt-a-vault', name: '洁净图片库' });
  await kb.save(vault.vaultId, { action: 'update', kind: 'subject', fields: { legalName: '合成建设集团', thirdPartyHolders: ['协办合作公司'] } });
  await kb.verify(vault.vaultId, 'subject', 'subject', ['legalName', 'thirdPartyHolders']);

  const unvOwn = await kb.save(vault.vaultId, { action: 'create', kind: 'record', fields: { type: '其他', title: '未核实执照', holder: '合成建设集团', validUntil: '长期' }, body: '' });
  await kb.save(vault.vaultId, { action: 'attach_file', kind: 'record', id: unvOwn.id!, file: { fileName: 'own.png', bytes: new Uint8Array(imgA) } });
  const unvOwnRef = `kb:${unvOwn.id}/${((await kb.get(vault.vaultId, 'record', unvOwn.id!)).fields.files as string[])[0]}`;

  const unvThird = await kb.save(vault.vaultId, { action: 'create', kind: 'record', fields: { type: '其他', title: '未核实第三方图', holder: '协办合作公司', validUntil: '长期' }, body: '' });
  await kb.save(vault.vaultId, { action: 'attach_file', kind: 'record', id: unvThird.id!, file: { fileName: 'third.png', bytes: new Uint8Array(imgB) } });
  const unvThirdRef = `kb:${unvThird.id}/${((await kb.get(vault.vaultId, 'record', unvThird.id!)).fields.files as string[])[0]}`;

  const root = path.join(home, 'proj');
  const tenderPath = path.join(home, 'tender.docx');
  await fs.writeFile(tenderPath, await makeDoc('<w:p><w:r><w:t>证照章A</w:t></w:r></w:p><w:p><w:r><w:t>证照章B</w:t></w:r></w:p>'));
  await runProject(host, ['init', '--root', root, '--name', 'OptionA', '--deadline', '2028-12-31', '--vault', vault.vaultId, '--tender', tenderPath]);
  await runProject(host, ['extract', '--project', root, '--tender', 'tender/1.docx', '--draft', 'bid', '--ranges', '[{"from":"p:0","to":"p:1"}]']);

  await runProject(host, [
    'edit',
    '--project', root,
    '--draft', 'bid',
    '--ops',
    JSON.stringify([
      { op: 'insert', at: 'p:0', position: 'after', markdown: `![己方待核](<${unvOwnRef}>)` },
      { op: 'insert', at: 'p:1', position: 'after', markdown: `![他方待核](<${unvThirdRef}>)`, thirdPartyHolder: '协办合作公司' },
    ]),
  ]);

  const draftPath = path.join(root, 'draft/bid.docx');
  const baseBytes = new Uint8Array(await fs.readFile(path.join(root, 'draft/bid.base.docx')));
  let draftBytes = new Uint8Array(await fs.readFile(draftPath));
  let draftXml = await xmlOf(draftBytes);
  assert.doesNotMatch(draftXml, /（图片待核对/);
  assert.match(draftXml, /持证方：协办合作公司/);
  const pScopes = sealRanges(draftXml).filter(r => r.name.startsWith('_Seal_P_'));
  assert.equal(pScopes.length, 2);
  assert.ok(pScopes.some(scope => scope.text === ''));
  assert.ok(pScopes.some(scope => /^持证方：协办合作公司/.test(scope.text)));

  // C04 shows descriptive label, C05 flags unverified, C10 is clean
  const initialCheck = (await runProject(host, ['check', '--project', root, '--draft', 'bid'])) as {
    results: { C04: Array<{ id: string; value?: string }>; C05: Array<{ id: string }>; C10: unknown[] };
  };
  assert.equal(initialCheck.results.C04.length, 2);
  assert.ok(initialCheck.results.C04.some(item => /^图片证据（/.test(item.value ?? '')));
  assert.equal(new Set(initialCheck.results.C05.map(i => i.id)).size, 2);
  assert.deepEqual(initialCheck.results.C10, []);

  // Confirm both pending items (must require complete parts package to bind media bytes)
  const ledger = JSON.parse(await fs.readFile(path.join(root, 'ledger.json'), 'utf8')) as BidLedger;
  const project = JSON.parse(await fs.readFile(path.join(root, 'seal-project.json'), 'utf8')) as ProjectMetadata;
  const secret = new Uint8Array(await fs.readFile(path.join(home, 'keys/authorization.key')));
  const context = { root, vaultId: project.vaultId, deadline: project.deadline };
  await assert.rejects(
    () => confirmPending(ledger, 'bid', ledger.pending[0].id, draftXml, context, secret),
    /完整文档包/,
  );
  const zipParts = await readZip(draftBytes);
  for (const item of ledger.pending) {
    await confirmPending(ledger, 'bid', item.id, draftXml, context, secret, undefined, zipParts);
  }
  await sealLedger(ledger, root, secret);

  const afterConfirm = await checkDraft(host, { name: 'bid', root, base: baseBytes, draft: draftBytes, ledger, project, secret, anchor: ledger.integrity });
  assert.deepEqual(afterConfirm.results.C04, []);
  assert.deepEqual(afterConfirm.results.C05, []);
  assert.deepEqual(afterConfirm.results.C10, []);

  // Tampering check A: swapping r:embed inside confirmed image (including third-party captioned range!) MUST invalidate confirmation
  const tamperedXml = draftXml.replace(/<a:blip r:embed="(rId\d+)"\/>/g, '<a:blip r:embed="rId999"/>');
  const tamperedParts = new Map(zipParts);
  tamperedParts.set('word/document.xml', enc(tamperedXml));
  const tamperedCheck = await checkDraft(host, {
    name: 'bid',
    root,
    base: baseBytes,
    draft: await writeZip(tamperedParts),
    ledger: structuredClone(ledger),
    project,
    secret,
    anchor: ledger.integrity,
  });
  assert.equal((tamperedCheck.results.C04 as unknown[]).length, 2, 'Swapping r:embed must invalidate both clean and captioned image confirmations');

  // Tampering check C: keeping document.xml & document.xml.rels identical while replacing word/media/* bytes MUST invalidate confirmation
  const swappedMediaParts = new Map(zipParts);
  const mediaKeys = [...swappedMediaParts.keys()].filter(k => k.startsWith('word/media/'));
  assert.equal(mediaKeys.length, 2);
  for (const mediaKey of mediaKeys) {
    swappedMediaParts.set(mediaKey, new Uint8Array(imgA.toString('hex') === Buffer.from(swappedMediaParts.get(mediaKey)!).toString('hex') ? imgB : imgA));
  }
  const swappedMediaCheck = await checkDraft(host, {
    name: 'bid',
    root,
    base: baseBytes,
    draft: await writeZip(swappedMediaParts),
    ledger: structuredClone(ledger),
    project,
    secret,
    anchor: ledger.integrity,
  });
  assert.equal((swappedMediaCheck.results.C04 as unknown[]).length, 2, 'Swapping media part payload with unchanged document.xml & rels must invalidate confirmation');

  // Tampering check B: removing <w:drawing> completely triggers C10 on both clean and captioned images AND invalidates C04 + flags C05 missing-object on both
  const noDrawingXml = draftXml.replace(/<w:r>(?:<w:br\/>)?<w:drawing\b[\s\S]*?<\/w:drawing><\/w:r>/g, '');
  assert.notEqual(noDrawingXml, draftXml);
  assert.equal(auditSealPending(noDrawingXml, ledger.pending.map(p => `_Seal_P_${p.id}`), new Set(ledger.pending.map(p => `_Seal_P_${p.id}`))).length, 2);
  const noDrawingParts = new Map(zipParts);
  noDrawingParts.set('word/document.xml', enc(noDrawingXml));
  const noDrawingCheck = await checkDraft(host, {
    name: 'bid',
    root,
    base: baseBytes,
    draft: await writeZip(noDrawingParts),
    ledger: structuredClone(ledger),
    project,
    secret,
    anchor: ledger.integrity,
  });
  assert.equal((noDrawingCheck.results.C04 as unknown[]).length, 2);
  assert.equal((noDrawingCheck.results.C10 as unknown[]).length, 2);
  assert.equal(
    (noDrawingCheck.results.C05 as Array<{ reason?: string }>).filter(item => item.reason === '图片证据对象缺失').length,
    2,
  );

  // Clean finalization strips _Seal_P_ and keeps both drawings
  const finalized = await finalizeDraftMarkers(host, { name: 'bid', root, draft: draftBytes, base: baseBytes, ledger, anchor: ledger.integrity, project, secret });
  const finalXml = await xmlOf(finalized);
  assert.equal(sealRanges(finalXml).length, 0);
  assert.doesNotMatch(finalXml, /w:highlight w:val="yellow"/);
  assert.equal((finalXml.match(/<w:drawing\b/g) ?? []).length, 2);
});

test('layout overhaul 9: verified historical record.*.amount stays white in 合同金额 cell while unverified/literal/extra-digit/quote contexts stay yellow', async t => {
  const home = path.resolve('.tmp', `layout-amount-${randomUUID()}`);
  const prev = process.env.SEAL_HOME;
  process.env.SEAL_HOME = home;
  await fs.mkdir(home, { recursive: true });
  t.after(async () => {
    if (prev === undefined) delete process.env.SEAL_HOME;
    else process.env.SEAL_HOME = prev;
    await fs.rm(home, { recursive: true, force: true });
  });

  const host = new NodeHostPort();
  const kb = new KnowledgeBase(host, path.join(home, 'vaults'));
  const vault = await kb.createVault({ vaultId: 'amt-vault', name: '金额策略库' });
  await kb.save(vault.vaultId, { action: 'update', kind: 'subject', fields: { legalName: '本企业' } });
  await kb.verify(vault.vaultId, 'subject', 'subject', ['legalName']);
  const verRec = await kb.save(vault.vaultId, {
    action: 'create',
    kind: 'record',
    fields: { type: '业绩合同', title: '已核实合同', number: 'HT-01', buyer: '采购方A', amount: '128.5万元', holder: '本企业', validUntil: '长期' },
    body: '',
  });
  await kb.verify(vault.vaultId, 'record', verRec.id!);
  const unvRec = await kb.save(vault.vaultId, {
    action: 'create',
    kind: 'record',
    fields: { type: '业绩合同', title: '未核实合同', number: 'HT-02', buyer: '采购方B', amount: '80万元', holder: '本企业', validUntil: '长期' },
    body: '',
  });

  const row = (label: string, val = '____') =>
    `<w:tr><w:tc><w:tcPr><w:tcW w:w="2500" w:type="dxa"/></w:tcPr><w:p><w:r><w:t>${label}</w:t></w:r></w:p></w:tc><w:tc><w:tcPr><w:tcW w:w="5000" w:type="dxa"/></w:tcPr><w:p><w:r><w:t>${val}</w:t></w:r></w:p></w:tc></w:tr>`;
  const tableDoc = await makeDoc(
    `<w:tbl><w:tblGrid><w:gridCol w:w="2500"/><w:gridCol w:w="5000"/></w:tblGrid>` +
      `<w:tr><w:tc><w:tcPr><w:tcW w:w="2500" w:type="dxa"/></w:tcPr><w:p><w:r><w:t>合同名称</w:t></w:r></w:p></w:tc><w:tc><w:tcPr><w:tcW w:w="5000" w:type="dxa"/></w:tcPr><w:p><w:r><w:t>合同金额</w:t></w:r></w:p></w:tc></w:tr>` +
      row('合同金额') + // r:1 clean verified record amount -> WHITE
      row('合同金额') + // r:2 unverified record amount -> YELLOW
      row('合同金额') + // r:3 raw literal amount -> YELLOW
      row('合同金额') + // r:4 mixed literal Arabic digit -> YELLOW
      row('投标报价') + // r:5 explicit quote keyword with verified record amount -> YELLOW
      row('合同金额') + // r:6 Chinese numeral negative: 二万元 -> YELLOW
      row('合同金额') + // r:7 Chinese numeral negative: 两千 -> YELLOW
      row('合同金额') + // r:8 Chinese numeral negative: 〇点五 -> YELLOW
      row('合同金额') + // r:9 unit suffix 万元 without extra numerals -> WHITE
      `</w:tbl>`,
  );

  const tenderPath = path.join(home, 'tender.docx');
  await fs.writeFile(tenderPath, tableDoc);
  const root = path.join(home, 'proj');
  await runProject(host, ['init', '--root', root, '--name', '金额白底测试', '--deadline', '2028-12-31', '--vault', vault.vaultId, '--tender', tenderPath]);
  await runProject(host, ['extract', '--project', root, '--tender', 'tender/1.docx', '--draft', 'bid', '--ranges', '[{"from":"t:0","to":"t:0"}]']);

  await runProject(host, [
    'edit',
    '--project', root,
    '--draft', 'bid',
    '--ops',
    JSON.stringify([
      { op: 'replace', at: 't:0/r:1/c:1', find: '____', value: `{{record:${verRec.id}.amount}}` },
      { op: 'replace', at: 't:0/r:2/c:1', find: '____', value: `{{record:${unvRec.id}.amount}}` },
      { op: 'replace', at: 't:0/r:3/c:1', find: '____', value: '128.5万元' },
      { op: 'replace', at: 't:0/r:4/c:1', find: '____', value: `{{record:${verRec.id}.amount}} 另加 5` },
      { op: 'replace', at: 't:0/r:5/c:1', find: '____', value: `{{record:${verRec.id}.amount}}` },
      { op: 'replace', at: 't:0/r:6/c:1', find: '____', value: `{{record:${verRec.id}.amount}}另加二万元` },
      { op: 'replace', at: 't:0/r:7/c:1', find: '____', value: `{{record:${verRec.id}.amount}}加两千` },
      { op: 'replace', at: 't:0/r:8/c:1', find: '____', value: `{{record:${verRec.id}.amount}}约〇点五万元` },
      { op: 'replace', at: 't:0/r:9/c:1', find: '____', value: `{{record:${verRec.id}.amount}}万元` },
    ]),
  ]);
  await runProject(host, [
    'edit',
    '--project', root,
    '--draft', 'bid',
    '--ops',
    JSON.stringify([
      { op: 'insert_rows', at: 't:0/r:1', mode: 'after', rows: [['追加已核实合同', `{{record:${verRec.id}.amount}}`]] },
    ]),
  ]);

  const draftXml = await xmlOf(await fs.readFile(path.join(root, 'draft/bid.docx')));
  const check = (await runProject(host, ['check', '--project', root, '--draft', 'bid'])) as {
    results: { C04: Array<{ address?: string; value?: string }> };
  };
  const pendingAddrs = check.results.C04.map(item => item.address);
  assert.ok(!pendingAddrs.some(addr => addr?.startsWith('t:0/r:1/c:1')), 'r:1 verified historical amount must stay white');
  assert.ok(!pendingAddrs.some(addr => addr?.startsWith('t:0/r:2/c:1')), 'insert_rows r:2 verified historical amount must stay white');
  assert.ok(!pendingAddrs.some(addr => addr?.startsWith('t:0/r:10/c:1')), 'r:10 unit suffix without numerals must stay white');
  assert.equal(check.results.C04.length, 7, '7 negative controls (r:3..r:9) must all remain yellow');
  for (const rowIdx of [3, 4, 5, 6, 7, 8, 9]) {
    assert.ok(pendingAddrs.some(addr => addr?.startsWith(`t:0/r:${rowIdx}/c:1`)), `expected r:${rowIdx} to remain yellow`);
  }

  const whiteReplaceCell = resolveAddress(draftXml, 't:0/r:1/c:1').xml;
  assert.doesNotMatch(whiteReplaceCell, /w:val="yellow"/);
  assert.match(whiteReplaceCell, /128\.5万元/);
  const whiteInsertedRowCell = resolveAddress(draftXml, 't:0/r:2/c:1').xml;
  assert.doesNotMatch(whiteInsertedRowCell, /w:val="yellow"/);
  assert.match(whiteInsertedRowCell, /128\.5万元/);
});

test('layout overhaul 10: shouldSuppressPageBreakAfterKeptHeading prevents stranding bare kept headings across insert and copy_from_kb', async t => {
  const sampleXml = `<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body>
    <w:p><w:pPr><w:keepNext/><w:outlineLvl w:val="2"/></w:pPr><w:r><w:t>3.1.1 分类标题</w:t></w:r></w:p>
    <w:p><w:r><w:t>普通正文</w:t></w:r></w:p>
    <w:tbl><w:tblGrid><w:gridCol w:w="4000"/></w:tblGrid><w:tr><w:tc><w:p><w:r><w:t>表格</w:t></w:r></w:p></w:tc></w:tr></w:tbl>
    <w:p><w:pPr><w:keepNext/><w:outlineLvl w:val="2"/></w:pPr><w:r><w:drawing/></w:r><w:r><w:t>带图</w:t></w:r></w:p>
    <w:p><w:pPr><w:keepNext/><w:outlineLvl w:val="9"/></w:pPr><w:r><w:t>非大纲段</w:t></w:r></w:p>
  </w:body></w:document>`;
  assert.equal(shouldSuppressPageBreakAfterKeptHeading(sampleXml, '', 'p:0', 'after'), true);
  assert.equal(shouldSuppressPageBreakAfterKeptHeading(sampleXml, '', 'p:1', 'before'), true);
  assert.equal(shouldSuppressPageBreakAfterKeptHeading(sampleXml, '', 'p:1', 'after'), false);
  assert.equal(shouldSuppressPageBreakAfterKeptHeading(sampleXml, '', 't:0', 'after'), false);
  assert.equal(shouldSuppressPageBreakAfterKeptHeading(sampleXml, '', 'p:3', 'after'), false);
  assert.equal(shouldSuppressPageBreakAfterKeptHeading(sampleXml, '', 'p:4', 'after'), false);

  const home = path.resolve('.tmp', `layout-suppress-pb-${randomUUID()}`);
  const prev = process.env.SEAL_HOME;
  process.env.SEAL_HOME = home;
  await fs.mkdir(home, { recursive: true });
  t.after(async () => {
    if (prev === undefined) delete process.env.SEAL_HOME;
    else process.env.SEAL_HOME = prev;
    await fs.rm(home, { recursive: true, force: true });
  });

  const host = new NodeHostPort();
  const kb = new KnowledgeBase(host, path.join(home, 'vaults'));
  const vault = await kb.createVault({ vaultId: 'pb-keep-vault', name: '防孤立分页库' });
  await kb.save(vault.vaultId, { action: 'update', kind: 'subject', fields: { legalName: '测试企业' } });
  await kb.verify(vault.vaultId, 'subject', 'subject', ['legalName']);
  const portraitA = await sharp({ create: { width: 900, height: 1400, channels: 3, background: '#0f766e' } }).png().toBuffer();
  const portraitB = await sharp({ create: { width: 900, height: 1400, channels: 3, background: '#1d4ed8' } }).png().toBuffer();

  const recA = await kb.save(vault.vaultId, {
    action: 'create',
    kind: 'record',
    fields: { type: '许可证', title: '特种设备制造许可证', holder: '测试企业', validUntil: '2029-12-31' },
    body: '',
  });
  await kb.save(vault.vaultId, { action: 'attach_file', kind: 'record', id: recA.id!, file: { fileName: 'a.png', bytes: new Uint8Array(portraitA) } });
  await kb.verify(vault.vaultId, 'record', recA.id!);
  const recB = await kb.save(vault.vaultId, {
    action: 'create',
    kind: 'record',
    fields: { type: '人员证书', title: '项目经理职称证', employer: '测试企业', validUntil: '2029-12-31' },
    body: '',
  });
  await kb.save(vault.vaultId, { action: 'attach_file', kind: 'record', id: recB.id!, file: { fileName: 'b.png', bytes: new Uint8Array(portraitB) } });
  await kb.verify(vault.vaultId, 'record', recB.id!);
  const recAFile = ((await kb.get(vault.vaultId, 'record', recA.id!)).fields.files as string[])[0]!;
  const recBFile = ((await kb.get(vault.vaultId, 'record', recB.id!)).fields.files as string[])[0]!;

  const srcDocx = path.join(home, 'verbatim-after-sales.docx');
  await fs.writeFile(
    srcDocx,
    await makeDoc(
      '<w:p><w:pPr><w:keepNext/><w:outlineLvl w:val="3"/></w:pPr><w:r><w:t>2.2.1 售后服务及应急承诺</w:t></w:r></w:p>' +
      '<w:p><w:r><w:t>7x24小时现场响应保障正文。</w:t></w:r></w:p>',
    ),
  );
  const ingested = await kb.ingestMaterials(vault.vaultId, [{ kind: 'docx', sourcePath: srcDocx, originalPath: srcDocx }], path.join(home, 'stage'));
  const cand = await kb.getCandidate(vault.vaultId, ingested.candidates[0].id);
  const matDocx = await kb.save(vault.vaultId, {
    action: 'create',
    kind: 'material',
    fields: { title: '售后服务承诺', sourceDocx: cand.fields.sourceDocx, sourceRange: cand.fields.sourceRange },
    body: cand.body,
  });

  const tenderPath = path.join(home, 'tender.docx');
  await fs.writeFile(
    tenderPath,
    await makeDoc(
      '<w:p><w:pPr><w:outlineLvl w:val="0"/></w:pPr><w:r><w:t>一、投标函</w:t></w:r></w:p>' +
      '<w:p><w:r><w:t>致采购方：我方确认全部商业及技术条款，满足本项目交付需求。</w:t></w:r></w:p>' +
      '<w:p><w:pPr><w:outlineLvl w:val="0"/></w:pPr><w:r><w:t>三、资格及服务方案</w:t></w:r></w:p>' +
      '<w:p><w:r><w:t>以下为企业核心资质及售后服务响应。</w:t></w:r></w:p>',
    ),
  );
  const root = path.join(home, 'proj');
  await runProject(host, ['init', '--root', root, '--name', '防孤立测试', '--deadline', '2028-12-31', '--vault', vault.vaultId, '--tender', tenderPath]);
  await runProject(host, ['extract', '--project', root, '--tender', 'tender/1.docx', '--draft', 'bid', '--ranges', '[{"from":"p:0","to":"p:3"}]']);

  const tail = async () => {
    const read = (await runProject(host, ['read', '--project', root, '--file', 'bid', '--mode', 'blocks', '--limit', '200'])) as {
      items: Array<{ address?: string }>;
    };
    return read.items.filter(i => i.address && !i.address.includes('/')).at(-1)!.address!;
  };

  await runProject(host, [
    'edit',
    '--project', root,
    '--draft', 'bid',
    '--ops',
    JSON.stringify([{ op: 'insert', at: await tail(), position: 'after', markdown: '## 3.1 资质证明\n\n### 3.1.1 生产许可' }]),
  ]);
  await runProject(host, [
    'edit',
    '--project', root,
    '--draft', 'bid',
    '--ops',
    JSON.stringify([{
      op: 'insert',
      at: await tail(),
      position: 'after',
      pageBreakBefore: true,
      markdown: `#### 3.1.1.1 特种设备许可证\n\n![证A](kb:${recA.id}/${recAFile})`,
    }]),
  ]);
  await runProject(host, [
    'edit',
    '--project', root,
    '--draft', 'bid',
    '--ops',
    JSON.stringify([{
      op: 'insert',
      at: await tail(),
      position: 'after',
      pageBreakBefore: true,
      markdown: `#### 3.1.1.2 人员证书\n\n![证B](kb:${recB.id}/${recBFile})`,
    }]),
  ]);
  await runProject(host, [
    'edit',
    '--project', root,
    '--draft', 'bid',
    '--ops',
    JSON.stringify([{ op: 'insert', at: await tail(), position: 'after', markdown: '### 3.2 售后服务方案' }]),
  ]);
  await runProject(host, [
    'edit',
    '--project', root,
    '--draft', 'bid',
    '--ops',
    JSON.stringify([{ op: 'copy_from_kb', at: await tail(), position: 'after', kbId: matDocx.id, mode: 'docx', pageBreakBefore: true }]),
  ]);

  const draftBytes = new Uint8Array(await fs.readFile(path.join(root, 'draft/bid.docx')));
  const draftXml = await xmlOf(draftBytes);
  const blocks = parseDocumentBody(draftXml).blocks.filter(b => b.kind === 'paragraph');
  const h3111 = blocks.find(b => editableText(b.xml).includes('3.1.1.1'))!;
  const h3112 = blocks.find(b => editableText(b.xml).includes('3.1.1.2'))!;
  const h221 = blocks.find(b => editableText(b.xml).includes('2.2.1'))!;
  assert.doesNotMatch(h3111.xml, /<w:pageBreakBefore\/>/, 'First child immediately after kept ### 3.1.1 must suppress pageBreakBefore');
  assert.match(h3112.xml, /<w:pageBreakBefore\/>/, 'Sibling material after image must retain pageBreakBefore');
  assert.doesNotMatch(h221.xml, /<w:pageBreakBefore\/>/, 'copy_from_kb immediately after kept ### 3.2 must suppress pageBreakBefore');

  if (findSofficeBinary()) {
    const pages = await host.extractDocxPageTexts(draftBytes);
    assert.ok(
      pages.some(
        page =>
          page.includes('3.1 资质证明') &&
          page.includes('3.1.1 生产许可') &&
          page.includes('3.1.1.1 特种设备许可证'),
      ),
      'Kept 3.1 / 3.1.1 headings must stay on same page as child 3.1.1.1',
    );
    assert.ok(pages.some(page => page.includes('3.2 售后服务方案') && page.includes('2.2.1')), 'Kept 3.2 heading must stay on same page as child 2.2.1');
  }
});
