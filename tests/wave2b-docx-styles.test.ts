import { test } from 'node:test';
import assert from 'node:assert/strict';
import { auditSealPending } from '../src/core/docx/pending-audit.js';
import {
  parseWordStyleIndex,
  resolveStyleChain,
  resolveStylesPartXml,
  styleResolvedHeadingLevel,
} from '../src/core/docx/styles.js';
import { visibleRunProperties } from '../src/core/docx/visible-surgery.js';

const encoder = new TextEncoder();

test('parseWordStyleIndex and resolveStyleChain isolate types, preserve ancestry order, and handle cycles', () => {
  const stylesXml = `<w:styles>
    <w:docDefaults><w:pPrDefault><w:pPr><w:outlineLvl w:val="8"/></w:pPr></w:pPrDefault></w:docDefaults>
    <w:style w:type="paragraph" w:styleId="Shared"><w:name w:val="Base Para"/><w:pPr><w:outlineLvl w:val="0"/></w:pPr></w:style>
    <w:style w:type="character" w:styleId="Shared"><w:name w:val="Char Only"/><w:rPr><w:b/></w:rPr></w:style>
    <w:style w:type="paragraph" w:styleId="Derived"><w:basedOn w:val="Shared"/></w:style>
    <w:style w:type="paragraph" w:styleId="CrossType"><w:basedOn w:val="CharOnly"/></w:style>
    <w:style w:type="character" w:styleId="CharOnly"><w:name w:val="Char Target"/></w:style>
    <w:style w:type="paragraph" w:styleId="LoopA"><w:basedOn w:val="LoopB"/></w:style>
    <w:style w:type="paragraph" w:styleId="LoopB"><w:basedOn w:val="LoopA"/></w:style>
  </w:styles>`;

  const index = parseWordStyleIndex(stylesXml);
  assert.deepEqual(
    resolveStyleChain(index, 'Derived', 'paragraph').map((s) => `${s.type}:${s.id}`),
    ['paragraph:Shared', 'paragraph:Derived'],
  );
  assert.deepEqual(
    resolveStyleChain(index, 'Shared', 'character').map((s) => `${s.type}:${s.id}`),
    ['character:Shared'],
  );
  // Paragraph style cannot inherit from a character style with basedOn="CharOnly".
  assert.deepEqual(
    resolveStyleChain(index, 'CrossType', 'paragraph').map((s) => s.id),
    ['CrossType'],
  );
  assert.throws(
    () => resolveStyleChain(index, 'LoopA', 'paragraph', { onCycle: 'throw' }),
    /样式继承循环/,
  );
  assert.deepEqual(
    resolveStyleChain(index, 'LoopA', 'paragraph', { onCycle: 'break' }).map((s) => s.id),
    ['LoopB', 'LoopA'],
  );
});

test('resolveStylesPartXml follows document rels, falls back to word/styles.xml, and honors strictMissingRel', () => {
  const relsCustom = `<?xml version="1.0" encoding="UTF-8"?>
    <Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
      <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="custom/styles-alt.xml"/>
    </Relationships>`;
  const partsWithCustom = new Map<string, Uint8Array>([
    ['word/_rels/document.xml.rels', encoder.encode(relsCustom)],
    ['word/custom/styles-alt.xml', encoder.encode('<w:styles><w:style w:styleId="Custom"/></w:styles>')],
    ['word/styles.xml', encoder.encode('<w:styles><w:style w:styleId="Fallback"/></w:styles>')],
  ]);
  assert.match(resolveStylesPartXml(partsWithCustom), /Custom/);

  const partsMissingCustom = new Map<string, Uint8Array>([
    ['word/_rels/document.xml.rels', encoder.encode(relsCustom)],
    ['word/styles.xml', encoder.encode('<w:styles><w:style w:styleId="Fallback"/></w:styles>')],
  ]);
  assert.equal(resolveStylesPartXml(partsMissingCustom), '');
  assert.throws(
    () => resolveStylesPartXml(partsMissingCustom, { strictMissingRel: true }),
    /缺失样式部件/,
  );

  const partsFallbackOnly = new Map<string, Uint8Array>([
    ['word/styles.xml', encoder.encode('<w:styles><w:style w:styleId="Fallback"/></w:styles>')],
  ]);
  assert.match(resolveStylesPartXml(partsFallbackOnly), /Fallback/);
  assert.equal(resolveStylesPartXml(new Map()), '');
});

test('styleResolvedHeadingLevel resolves explicit outlineLvl, body override, named headings, and defaults', () => {
  const stylesXml = `<w:styles>
    <w:docDefaults><w:pPrDefault><w:pPr><w:outlineLvl w:val="3"/></w:pPr></w:pPrDefault></w:docDefaults>
    <w:style w:type="paragraph" w:styleId="H1"><w:pPr><w:outlineLvl w:val="0"/></w:pPr></w:style>
    <w:style w:type="paragraph" w:styleId="BodyChild"><w:basedOn w:val="H1"/><w:pPr><w:outlineLvl w:val="9"/></w:pPr></w:style>
    <w:style w:type="paragraph" w:styleId="ZhHeading"><w:name w:val="标题 2"/></w:style>
  </w:styles>`;

  const index = parseWordStyleIndex(stylesXml);
  assert.equal(
    styleResolvedHeadingLevel(resolveStyleChain(index, 'H1', 'paragraph'), index.defaultOutline),
    1,
  );
  assert.equal(
    styleResolvedHeadingLevel(resolveStyleChain(index, 'BodyChild', 'paragraph'), index.defaultOutline),
    0,
  );
  assert.equal(
    styleResolvedHeadingLevel(resolveStyleChain(index, 'ZhHeading', 'paragraph'), index.defaultOutline),
    2,
  );
  assert.equal(styleResolvedHeadingLevel([], index.defaultOutline), 4);
  assert.equal(styleResolvedHeadingLevel([], 9), 0);
});

test('auditSealPending validates visibleRunProperties while ignoring hidden runs and historical rPrChange yellow', () => {
  const wrapBookmark = (id: string, body: string) =>
    `<w:bookmarkStart w:id="1" w:name="_Seal_P_${id}"/>${body}<w:bookmarkEnd w:id="1"/>`;

  const directYellowDoc = `<w:document><w:body><w:p>${wrapBookmark(
    'p1',
    '<w:r><w:rPr><w:highlight w:val="yellow"/></w:rPr><w:t>待核对</w:t></w:r>',
  )}</w:p></w:body></w:document>`;
  assert.deepEqual(auditSealPending(directYellowDoc, ['_Seal_P_p1']), []);
  assert.equal(visibleRunProperties(directYellowDoc).length, 3);

  const historyYellowOnlyDoc = `<w:document><w:body><w:p>${wrapBookmark(
    'p2',
    '<w:r><w:rPr><w:rPrChange w:id="9"><w:rPr><w:highlight w:val="yellow"/></w:rPr></w:rPrChange></w:rPr><w:t>已去掉高亮</w:t></w:r>',
  )}</w:p></w:body></w:document>`;
  assert.deepEqual(auditSealPending(historyYellowOnlyDoc, ['_Seal_P_p2']), [
    { id: '_Seal_P_p2', reason: '待定范围内文字缺少黄色高亮' },
  ]);

  const hiddenAndVisibleDoc = `<w:document><w:body><w:p>${wrapBookmark(
    'p3',
    '<w:r><w:rPr><w:vanish w:val="1"/></w:rPr><w:t>隐藏提示</w:t></w:r><w:r><w:rPr><w:vanish w:val="0"/><w:highlight w:val="yellow"/></w:rPr><w:t>可见待定</w:t></w:r>',
  )}</w:p></w:body></w:document>`;
  assert.deepEqual(auditSealPending(hiddenAndVisibleDoc, ['_Seal_P_p3']), []);
  assert.equal(visibleRunProperties(hiddenAndVisibleDoc).length, 4);
});
