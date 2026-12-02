import { test, type TestContext } from 'node:test';
import assert from 'node:assert/strict';
import fs from 'node:fs/promises';
import path from 'node:path';
import { randomUUID } from 'node:crypto';
import sharp from 'sharp';
import { importDocxBlocks, parseDocxBlockRange, previewDocxBlockKinds } from '../src/core/docx/block-import.js';
import { compareDocuments } from '../src/core/docx/package-compare.js';
import { finalizeDocument } from '../src/core/docx/finalize-document.js';
import { auditImageLayout } from '../src/core/docx/layout.js';
import { outline } from '../src/core/docx/outline.js';
import { validatePackageStructure } from '../src/core/docx/package-structure.js';
import { readDocument } from '../src/core/docx/read-document.js';
import { sealCopyRanges, sealRanges } from '../src/core/docx/seal-ranges.js';
import { editTextDocumentWithMeta } from '../src/core/docx/text-document.js';
import { xmlElements } from '../src/core/docx/xml.js';
import { sha256Hex, writeZip } from '../src/core/docx/zip.js';
import {
  isValidSourceDocxPath,
  isValidSourceRange,
  KnowledgeBase,
  parseSourceRange,
} from '../src/core/kb/index.js';
import { confirmOutline, type OutlineDocument } from '../src/core/bid/outline.js';
import { sealLedger } from '../src/core/bid/ledger-integrity.js';
import { readProjectSnapshot, runProject } from '../src/shells/cli/project-v2.js';
import { WorkbenchHost } from '../src/shells/dsh/workbench-host.js';
import { knowledgeBasesRoot } from '../src/shells/knowledge-base-service.js';
import { NodeHostPort } from '../src/shells/node-host.js';
import { formatHealthIssueMessage, kbFieldLabel } from '../src/workbench/knowledge.js';

const enc = new TextEncoder();
const dec = new TextDecoder('utf-8', { fatal: true });

async function setupSandbox(t: TestContext, prefix: string) {
  await fs.mkdir('.tmp', { recursive: true });
  const sandbox = await fs.mkdtemp(path.resolve('.tmp', `${prefix}-${randomUUID()}-`));
  const prev = process.env.SEAL_HOME;
  process.env.SEAL_HOME = path.join(sandbox, 'seal-home');
  t.after(async () => {
    if (prev === undefined) delete process.env.SEAL_HOME;
    else process.env.SEAL_HOME = prev;
    await fs.rm(sandbox, { recursive: true, force: true });
  });
  return { sandbox, home: process.env.SEAL_HOME, host: new NodeHostPort() };
}

async function buildMinimalTargetDocx(bodyXml: string, stylesXml?: string): Promise<Uint8Array> {
  const parts = new Map<string, Uint8Array>([
    [
      '[Content_Types].xml',
      enc.encode(
        '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">' +
          '<Default Extension="xml" ContentType="application/xml"/>' +
          '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>' +
          '<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>' +
          (stylesXml
            ? '<Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/>'
            : '') +
          '</Types>',
      ),
    ],
    [
      '_rels/.rels',
      enc.encode(
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
          '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>' +
          '</Relationships>',
      ),
    ],
    [
      'word/document.xml',
      enc.encode(
        '<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">' +
          `<w:body>${bodyXml}<w:sectPr><w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1440" w:right="1800" w:bottom="1440" w:left="1800"/></w:sectPr></w:body>` +
          '</w:document>',
      ),
    ],
  ]);
  if (stylesXml) {
    parts.set(
      'word/_rels/document.xml.rels',
      enc.encode(
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
          '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>' +
          '</Relationships>',
      ),
    );
    parts.set('word/styles.xml', enc.encode(stylesXml));
  }
  return writeZip(parts);
}

async function buildRichSourceDocx(options: {
  bodyXml: string;
  stylesXml?: string;
  numberingXml?: string;
  relsXml?: string;
  media?: Record<string, { ext: string; mime: string; bytes: Uint8Array }>;
  docNamespaces?: string;
}): Promise<Uint8Array> {
  const ns =
    options.docNamespaces ??
    'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" ' +
      'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" ' +
      'xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" ' +
      'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" ' +
      'xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture" ' +
      'xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml" ' +
      'xmlns:wp14="http://schemas.microsoft.com/office/word/2010/wordprocessingDrawing" ' +
      'xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"';
  const mediaDefaults = new Set<string>();
  const parts = new Map<string, Uint8Array>();
  for (const [partName, media] of Object.entries(options.media ?? {})) {
    parts.set(partName, media.bytes);
    mediaDefaults.add(`<Default Extension="${media.ext}" ContentType="${media.mime}"/>`);
  }
  const relEntries: string[] = [];
  let nextRel = 100;
  if (options.stylesXml) {
    parts.set('word/styles.xml', enc.encode(options.stylesXml));
    relEntries.push(
      `<Relationship Id="rId${nextRel++}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>`,
    );
  }
  if (options.numberingXml) {
    parts.set('word/numbering.xml', enc.encode(options.numberingXml));
    relEntries.push(
      `<Relationship Id="rId${nextRel++}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/numbering" Target="numbering.xml"/>`,
    );
  }
  const extraRels = options.relsXml ?? '';
  parts.set(
    'word/_rels/document.xml.rels',
    enc.encode(
      '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
        relEntries.join('') +
        extraRels +
        '</Relationships>',
    ),
  );
  parts.set(
    '[Content_Types].xml',
    enc.encode(
      '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">' +
        '<Default Extension="xml" ContentType="application/xml"/>' +
        '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>' +
        [...mediaDefaults].join('') +
        '<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>' +
        (options.stylesXml
          ? '<Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/>'
          : '') +
        (options.numberingXml
          ? '<Override PartName="/word/numbering.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.numbering+xml"/>'
          : '') +
        '</Types>',
    ),
  );
  parts.set(
    '_rels/.rels',
    enc.encode(
      '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
        '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>' +
        '</Relationships>',
    ),
  );
  parts.set('word/document.xml', enc.encode(`<w:document ${ns}><w:body>${options.bodyXml}</w:body></w:document>`));
  return writeZip(parts);
}

function makeInlineDrawingXml(opts: {
  relId: string;
  cx: number;
  cy: number;
  docPrId: number;
  docPrName: string;
}): string {
  return (
    `<w:drawing><wp:inline distT="0" distB="0" distL="0" distR="0">` +
    `<wp:extent cx="${opts.cx}" cy="${opts.cy}"/>` +
    `<wp:docPr id="${opts.docPrId}" name="${opts.docPrName}"/>` +
    `<a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture">` +
    `<pic:pic><pic:nvPicPr><pic:cNvPr id="0" name="${opts.docPrName}"/><pic:cNvPicPr/></pic:nvPicPr>` +
    `<pic:blipFill><a:blip r:embed="${opts.relId}"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill>` +
    `<pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="${opts.cx}" cy="${opts.cy}"/></a:xfrm>` +
    `<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr>` +
    `</pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing>`
  );
}

test('slice3 KB archival, schema validation, health diagnostics, and deleteBatch sourceDocx retention', async (t) => {
  const { sandbox, home, host } = await setupSandbox(t, 'slice3-kb');
  const kb = new KnowledgeBase(host, path.join(home, 'vaults'));
  const vault = await kb.createVault({ vaultId: 'kb-docx', name: 'Word母本资料柜' });

  const pngBytes = new Uint8Array(await fs.readFile('tests/fixtures/evidence-2x1.png'));
  const sourceDocxBytes = await buildRichSourceDocx({
    bodyXml:
      '<w:p><w:r><w:t>前置导言段（无标题）</w:t></w:r></w:p>' +
      '<w:p><w:pPr><w:outlineLvl w:val="0"/></w:pPr><w:r><w:t>一、企业技术模板</w:t></w:r></w:p>' +
      '<w:p><w:r><w:t>静态承诺条款，联系人：【联系人】</w:t></w:r></w:p>' +
      `<w:tbl><w:tr><w:tc><w:p><w:r>${makeInlineDrawingXml({ relId: 'rId1', cx: 952500, cy: 476250, docPrId: 1, docPrName: 'TemplatePic' })}</w:r></w:p></w:tc></w:tr></w:tbl>`,
    relsXml:
      '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media/linked.png"/>' +
      '<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media/unlinked.png"/>',
    media: {
      'word/media/linked.png': { ext: 'png', mime: 'image/png', bytes: pngBytes },
      'word/media/unlinked.png': { ext: 'png', mime: 'image/png', bytes: pngBytes },
    },
  });

  const srcPath = path.join(sandbox, 'master-template.docx');
  await fs.writeFile(srcPath, sourceDocxBytes);

  const report = await kb.ingestMaterials(
    vault.vaultId,
    [{ kind: 'docx', sourcePath: srcPath, originalPath: srcPath }],
    path.join(sandbox, 'stage'),
  );
  assert.equal(report.candidateCount, 3); // intro + headed section + unlinked image

  const candidates = await Promise.all(
    report.candidates.map((c) => kb.getCandidate(vault.vaultId, c.id)),
  );
  const introCand = candidates.find((c) => c.fields.title === '未分段内容 1')!;
  const sectionCand = candidates.find((c) => c.fields.title === '一、企业技术模板')!;
  const unlinkedCand = candidates.find((c) => c.fields.title === '未关联章节图片 1')!;

  assert.equal(introCand.fields.sourceDocx, `files/${report.batchId}/source-1/source.docx`);
  assert.equal(introCand.fields.sourceRange, 'p:0..p:0');
  assert.equal(sectionCand.fields.sourceDocx, `files/${report.batchId}/source-1/source.docx`);
  assert.equal(sectionCand.fields.sourceRange, 'p:1..t:0');
  assert.equal(unlinkedCand.fields.sourceDocx, undefined);
  assert.equal(unlinkedCand.fields.sourceRange, undefined);

  const archivedDisk = await fs.readFile(
    path.join(kb.vaultRoot(vault.vaultId), `files/${report.batchId}/source-1/source.docx`),
  );
  assert.deepEqual(archivedDisk, Buffer.from(sourceDocxBytes));

  // Schema & security helpers + validation guards
  assert.equal(isValidSourceDocxPath('files/batch-1/source-1/source.docx'), true);
  assert.equal(isValidSourceDocxPath('../evil.docx'), false);
  assert.equal(isValidSourceDocxPath('files/batch-1/source-1/not-docx.pdf'), false);
  assert.equal(isValidSourceRange('p:1..t:0'), true);
  assert.equal(isValidSourceRange('p:01..p:2'), false);
  assert.deepEqual(parseSourceRange('p:1..t:0'), { from: 'p:1', to: 't:0' });

  await assert.rejects(
    kb.save(vault.vaultId, {
      action: 'create',
      kind: 'record',
      fields: { type: '其他', title: '不允许给record', sourceDocx: sectionCand.fields.sourceDocx, sourceRange: 'p:1..t:0' },
    }),
    /仅支持写作素材/,
  );
  await assert.rejects(
    kb.save(vault.vaultId, {
      action: 'create',
      kind: 'material',
      fields: { title: '缺range', sourceDocx: sectionCand.fields.sourceDocx },
    }),
    /必须成对/,
  );
  await assert.rejects(
    kb.save(vault.vaultId, {
      action: 'create',
      kind: 'material',
      fields: { title: '越界', sourceDocx: 'files/../secret.docx', sourceRange: 'p:0..p:0' },
    }),
    /sourceDocx/,
  );
  await assert.rejects(
    kb.save(vault.vaultId, {
      action: 'create',
      kind: 'material',
      fields: { title: '非法区间', sourceDocx: sectionCand.fields.sourceDocx, sourceRange: 'bad-range' },
    }),
    /sourceRange/,
  );

  // Save valid material keeping sourceDocx & sourceRange (empty files/body to verify deleteBatch keeps source.docx via sourceDocx alone!)
  const mat = await kb.save(vault.vaultId, {
    action: 'create',
    kind: 'material',
    fields: {
      title: '企业技术模板',
      sourceDocx: sectionCand.fields.sourceDocx,
      sourceRange: sectionCand.fields.sourceRange,
    },
    body: '',
    dismissCandidateIds: [introCand.id, sectionCand.id, unlinkedCand.id],
  });

  // Partial range update works
  const updatedMat = await kb.save(vault.vaultId, {
    action: 'update',
    kind: 'material',
    id: mat.id,
    fields: { sourceRange: 'p:1..t:0' },
  });
  assert.equal(updatedMat.fields.sourceDocx, sectionCand.fields.sourceDocx);
  assert.equal(updatedMat.fields.sourceRange, 'p:1..t:0');

  // deleteBatch preserves source.docx while mat references it, and removes unlinked media files
  const del1 = await kb.deleteBatch(vault.vaultId, report.batchId);
  assert.equal(del1.preservedFiles, 1);
  assert.equal(del1.removedFiles, 2);
  await assert.doesNotReject(() =>
    fs.stat(path.join(kb.vaultRoot(vault.vaultId), `files/${report.batchId}/source-1/source.docx`)),
  );

  // Second batch whose source.docx is unreferenced gets deleted cleanly
  const report2 = await kb.ingestMaterials(
    vault.vaultId,
    [{ kind: 'docx', sourcePath: srcPath, originalPath: srcPath }],
    path.join(sandbox, 'stage2'),
  );
  const del2 = await kb.deleteBatch(vault.vaultId, report2.batchId);
  assert.equal(del2.preservedFiles, 0);
  assert.equal(del2.removedFiles, 3);

  // kb.health flags missing source.docx & corrupted disk metadata + localized labels
  assert.equal(kbFieldLabel('sourceDocx', 'zh'), '原 Word 源文件');
  assert.equal(kbFieldLabel('sourceRange', 'en'), 'Source DOCX block range');
  assert.match(
    formatHealthIssueMessage({ code: 'source_docx_invalid', field: 'sourceRange', message: '' }, 'en'),
    /Source DOCX/,
  );

  await fs.rm(path.join(kb.vaultRoot(vault.vaultId), mat.fields.sourceDocx as string));
  const missingHealth = await kb.health(vault.vaultId, '2027-01-01');
  assert.ok(
    missingHealth.issues.some(
      (i) => i.id === mat.id && i.code === 'file_missing' && i.field === 'sourceDocx',
    ),
  );

  // Corrupt metadata on disk -> source_docx_invalid reported
  const matMdPath = path.join(kb.vaultRoot(vault.vaultId), 'materials', `${mat.id}.md`);
  await fs.writeFile(
    matMdPath,
    (await fs.readFile(matMdPath, 'utf8')).replace('p:1..t:0', 'bad..range'),
  );
  const corruptHealth = await kb.health(vault.vaultId, '2027-01-01');
  assert.ok(
    corruptHealth.issues.some(
      (i) => i.id === mat.id && i.code === 'source_docx_invalid' && i.field === 'sourceRange',
    ),
  );

  // Clearing both sourceDocx & sourceRange via "" works cleanly
  await fs.writeFile(
    matMdPath,
    (await fs.readFile(matMdPath, 'utf8')).replace('bad..range', 'p:1..t:0'),
  );
  await assert.rejects(
    kb.save(vault.vaultId, {
      action: 'update',
      kind: 'material',
      id: mat.id,
      fields: { sourceDocx: '' },
    }),
    /必须成对/,
  );
  const cleared = await kb.save(vault.vaultId, {
    action: 'update',
    kind: 'material',
    id: mat.id,
    fields: { sourceDocx: '', sourceRange: '' },
  });
  assert.equal(cleared.fields.sourceDocx, undefined);
  assert.equal(cleared.fields.sourceRange, undefined);
});

test('slice3 importDocxBlocks preserves styles, numbering order, merged tables, PNG/JPEG C16 layout, hyperlinks & namespaces, and strips unsafe markers', async () => {
  // Oversized 2400x1200 PNG so C16 fitImageLayout MUST scale it down to fit target page width (~8306 dxa * 635 = 5,274,310 EMU)
  const bigPng = await sharp({
    create: { width: 2400, height: 1200, channels: 3, background: { r: 30, g: 100, b: 180 } },
  })
    .png()
    .toBuffer();
  const smallJpg = new Uint8Array(await fs.readFile('tests/fixtures/evidence-2x1.jpeg'));

  const sourceDocx = await buildRichSourceDocx({
    stylesXml:
      '<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml">' +
      '<w:style w:type="paragraph" w:default="1" w:styleId="BaseStyle"><w:name w:val="Normal"/><w:pPr><w:pPrChange w:id="1" w:author="old"><w:pPr/></w:pPrChange></w:pPr><w:rPr><w:sz w:val="22"/></w:rPr></w:style>' +
      '<w:style w:type="paragraph" w:styleId="SrcH1"><w:name w:val="Heading 1"/><w:basedOn w:val="BaseStyle"/><w:rPr><w:b/></w:rPr></w:style>' +
      '<w:style w:type="table" w:styleId="CustomTbl"><w:name w:val="Custom Table"/><w:tblPr><w:tblBorders><w:top w:val="single" w:sz="4" w:space="0" w:color="auto"/></w:tblBorders></w:tblPr></w:style>' +
      '<w:style w:type="paragraph" w:styleId="UnusedStyle"><w:name w:val="Unused"/></w:style>' +
      '</w:styles>',
    numberingXml:
      '<w:numbering xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:w15="http://schemas.microsoft.com/office/word/2012/wordml">' +
      '<w:abstractNum w:abstractNumId="5" w15:restartNumberingAfterBreak="0"><w:lvl w:ilvl="0"><w:numFmt w:val="decimal"/><w:lvlText w:val="%1."/><w:pStyle w:val="BaseStyle"/></w:lvl></w:abstractNum>' +
      '<w:num w:numId="5"><w:abstractNumId w:val="5"/></w:num>' +
      '<w:abstractNum w:abstractNumId="99"><w:lvl w:ilvl="0"><w:numFmt w:val="bullet"/></w:lvl></w:abstractNum>' +
      '<w:num w:numId="99"><w:abstractNumId w:val="99"/></w:num>' +
      '</w:numbering>',
    relsXml:
      '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media/big.png"/>' +
      '<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media/small.jpg"/>' +
      '<Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink" Target="https://example.com/spec?a=1&amp;b=2" TargetMode="External"/>' +
      '<Relationship Id="rId4" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink" Target="mailto:bids@example.com" TargetMode="External"/>',
    media: {
      'word/media/big.png': { ext: 'png', mime: 'image/png', bytes: new Uint8Array(bigPng) },
      'word/media/small.jpg': { ext: 'jpg', mime: 'image/jpeg', bytes: smallJpg },
    },
    bodyXml:
      // p:0 outside slice, starts a cross-boundary bookmark 77 that becomes orphaned in slice p:1..t:0
      '<w:p><w:bookmarkStart w:id="77" w:name="CrossCut"/><w:r><w:t>Outside</w:t></w:r></w:p>' +
      // p:1 heading with _Seal_ bookmark, paragraph-level sectPr (must be stripped!), w14:paraId collision, external link & BaseStyle
      '<w:p w14:paraId="00000001"><w:pPr><w:pStyle w:val="SrcH1"/><w:sectPr><w:pgSz w:w="15840" w:h="12240"/></w:sectPr></w:pPr>' +
      '<w:bookmarkStart w:id="1" w:name="_Seal_F_old"/>' +
      '<w:r><w:t>技术方案章节</w:t></w:r>' +
      '<w:bookmarkEnd w:id="1"/><w:bookmarkEnd w:id="77"/>' +
      '<w:hyperlink r:id="rId3"><w:r><w:t>规范链接</w:t></w:r></w:hyperlink>' +
      '<w:hyperlink r:id="rId4"><w:r><w:t>邮箱</w:t></w:r></w:hyperlink></w:p>' +
      // p:2 numbered item referencing numId=5
      '<w:p><w:pPr><w:pStyle w:val="BaseStyle"/><w:numPr><w:ilvl w:val="0"/><w:numId w:val="5"/></w:numPr></w:pPr><w:r><w:t>第一条内容</w:t></w:r></w:p>' +
      // t:0 merged table (gridSpan=2 + vMerge + CustomTbl style + oversized PNG + JPG + colliding docPr id=1)
      '<w:tbl>' +
      '<w:tblPr><w:tblStyle w:val="CustomTbl"/><w:tblW w:w="9000" w:type="dxa"/></w:tblPr>' +
      '<w:tblGrid><w:gridCol w:w="4500"/><w:gridCol w:w="4500"/></w:tblGrid>' +
      '<w:tr><w:trPr><w:tblHeader/></w:trPr><w:tc><w:tcPr><w:gridSpan w:val="2"/><w:shd w:val="clear" w:fill="D9E2F3"/></w:tcPr>' +
      '<w:p><w:r><w:t>跨列合并表头</w:t></w:r></w:p></w:tc></w:tr>' +
      '<w:tr>' +
      `<w:tc><w:tcPr><w:vMerge w:val="restart"/></w:tcPr><w:p><w:r>${makeInlineDrawingXml({ relId: 'rId1', cx: 2400 * 9525, cy: 1200 * 9525, docPrId: 1, docPrName: 'BigPic' })}</w:r></w:p></w:tc>` +
      `<w:tc><w:p><w:r>${makeInlineDrawingXml({ relId: 'rId2', cx: 200000, cy: 100000, docPrId: 2, docPrName: 'SmallPic' })}</w:r></w:p></w:tc>` +
      '</w:tr>' +
      '<w:tr><w:tc><w:tcPr><w:vMerge/></w:tcPr><w:p/></w:tc><w:tc><w:p><w:r><w:t>第二行右格</w:t></w:r></w:p></w:tc></w:tr>' +
      '</w:tbl>',
  });

  // Target has NO word/numbering.xml initially, NO w14/w15/wp/a/pic on <w:document>, and colliding bookmark id=1 + docPr id=1
  const targetDocx = await buildMinimalTargetDocx(
    '<w:p><w:bookmarkStart w:id="1" w:name="TargetBm"/><w:r><w:t>目标锚点</w:t></w:r><w:bookmarkEnd w:id="1"/></w:p>' +
      '<w:p><w:r><w:t>占位后续</w:t></w:r></w:p>',
    '<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style></w:styles>',
  );

  // Test two back-to-back imports from same source in ONE editTextDocumentWithMeta batch (verifies idempotency + identity pools!)
  const edited = await editTextDocumentWithMeta(targetDocx, [
    {
      op: 'import_docx_blocks',
      at: 'p:0',
      position: 'after',
      sourceDocx,
      sourceRange: { from: 'p:1', to: 't:0' },
      copySeal: { name: '_Seal_C_copy1', id: 10 },
    },
    {
      op: 'import_docx_blocks',
      at: 'p:1',
      position: 'after',
      sourceDocx,
      sourceRange: { from: 'p:1', to: 'p:2' },
      copySeal: { name: '_Seal_C_copy2', id: 11 },
    },
  ]);

  assert.equal(edited.importedMediaHashes.get(0)?.length, 2);
  assert.deepEqual(edited.importedMediaHashes.get(0), [
    sha256Hex(new Uint8Array(bigPng)),
    sha256Hex(smallJpg),
  ]);
  assert.deepEqual(edited.importedMediaHashes.get(1), []);

  const outParts = await validatePackageStructure(edited.bytes);
  const outDocXml = dec.decode(outParts.get('word/document.xml')!);
  const outStylesXml = dec.decode(outParts.get('word/styles.xml')!);
  const outNumXml = dec.decode(outParts.get('word/numbering.xml')!);

  // Orphan bookmark 77 was stripped; _Seal_F_old was renamed to Original_*; Seal copy bookmarks intact
  assert.doesNotMatch(outDocXml, /\bw:name="CrossCut"/);
  assert.doesNotMatch(outDocXml, /_Seal_F_old/);
  assert.match(outDocXml, /\bw:name="Original_/);
  assert.equal(sealCopyRanges(outDocXml).length, 2);

  // Mid-document section break inside p:1 was stripped; only target final w:sectPr remains
  assert.equal(xmlElements(outDocXml).filter((e) => e.name === 'w:sectPr').length, 1);

  // Cloned styles exist once (idempotent!), stripped w:default, preserved outlineLvl=0 on SrcH1
  const copyHash = sha256Hex(sourceDocx).slice(0, 8);
  const stylePrefix = `SealCopy_${copyHash}_`;
  assert.equal(outStylesXml.split(`w:styleId="${stylePrefix}SrcH1"`).length - 1, 1);
  assert.doesNotMatch(outStylesXml, new RegExp(`w:styleId="${stylePrefix}BaseStyle"[^>]*w:default`));
  assert.doesNotMatch(outStylesXml, /pPrChange/);
  assert.doesNotMatch(outStylesXml, new RegExp(`w:styleId="${stylePrefix}UnusedStyle"`));
  assert.ok(outNumXml.indexOf('<w:abstractNum ') < outNumXml.indexOf('<w:num '));
  assert.doesNotMatch(outNumXml, /w:numId="99"/);

  // Heading outline still recognizes imported SrcH1 even though its style name was prefixed
  const outOutline = outline(outDocXml, outStylesXml);
  assert.ok(outOutline.some((sec) => sec.title.startsWith('技术方案章节') && sec.level === 1));

  // Merged cells & shading survived cleanly
  assert.match(outDocXml, /<w:gridSpan w:val="2"\/>/);
  assert.match(outDocXml, /<w:shd w:val="clear" w:fill="D9E2F3"\/>/);
  assert.match(outDocXml, /<w:vMerge w:val="restart"\/>/);
  assert.match(outDocXml, /<w:tblStyle w:val="SealCopy_[0-9a-f]{8}_CustomTbl"\/>/);

  // C16 layout fitted oversized PNG to page/cell bounds AND auditImageLayout passes with 0 issues
  assert.match(outDocXml, /name="Seal image \d+"/);
  assert.deepEqual(auditImageLayout(outDocXml, outStylesXml), []);

  // External https + mailto rels survived cleanly
  const outRelsXml = dec.decode(outParts.get('word/_rels/document.xml.rels')!);
  assert.match(outRelsXml, /https:\/\/example\.com\/spec\?a=1&amp;b=2/);
  assert.match(outRelsXml, /mailto:bids@example\.com/);
});

test('slice3 fail-closed rejections on unsupported structures, bad rels, non-PNG/JPEG media, and safe markdown fallback', async (t) => {
  const { sandbox, home, host } = await setupSandbox(t, 'slice3-reject');
  const pngBytes = new Uint8Array(await fs.readFile('tests/fixtures/evidence-2x1.png'));
  const gifBytes = await sharp({
    create: { width: 4, height: 4, channels: 3, background: { r: 20, g: 200, b: 80 } },
  })
    .gif()
    .toBuffer();

  const targetParts = await validatePackageStructure(
    await buildMinimalTargetDocx('<w:p><w:r><w:t>锚点</w:t></w:r></w:p>'),
  );
  const targetDocXml = dec.decode(targetParts.get('word/document.xml')!);

  const invalidCases: Array<{ label: string; docOpts: Parameters<typeof buildRichSourceDocx>[0]; expected: RegExp }> = [
    {
      label: 'tracked ins',
      docOpts: { bodyXml: '<w:p><w:ins w:id="1" w:author="a"><w:r><w:t>x</w:t></w:r></w:ins></w:p>' },
      expected: /w:ins/,
    },
    {
      label: 'tracked del',
      docOpts: { bodyXml: '<w:p><w:del w:id="1" w:author="a"><w:r><w:delText>x</w:delText></w:r></w:del></w:p>' },
      expected: /w:del/,
    },
    {
      label: 'comment',
      docOpts: { bodyXml: '<w:p><w:commentRangeStart w:id="1"/><w:r><w:t>c</w:t></w:r></w:p>' },
      expected: /commentRangeStart/,
    },
    {
      label: 'footnote',
      docOpts: { bodyXml: '<w:p><w:r><w:footnoteReference w:id="1"/></w:r></w:p>' },
      expected: /footnoteReference/,
    },
    {
      label: 'OLE object',
      docOpts: { bodyXml: '<w:p><w:r><w:object/></w:r></w:p>' },
      expected: /w:object/,
    },
    {
      label: 'VML pict',
      docOpts: {
        docNamespaces: 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:v="urn:schemas-microsoft-com:vml"',
        bodyXml: '<w:p><w:r><w:pict><v:shape id="s1"/></w:pict></w:r></w:p>',
      },
      expected: /w:pict/,
    },
    {
      label: 'mc:AlternateContent',
      docOpts: { bodyXml: '<w:p><w:r><mc:AlternateContent><mc:Choice Requires="wps"><w:t>a</w:t></mc:Choice></mc:AlternateContent></w:r></w:p>' },
      expected: /AlternateContent/,
    },
    {
      label: 'floating wp:anchor',
      docOpts: { bodyXml: '<w:p><w:r><w:drawing><wp:anchor><wp:extent cx="100" cy="100"/></wp:anchor></w:drawing></w:r></w:p>' },
      expected: /wp:anchor/,
    },
    {
      label: 'non-picture graphicData chart',
      docOpts: {
        docNamespaces: 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart"',
        bodyXml: '<w:p><w:r><w:drawing><wp:inline><wp:extent cx="100" cy="100"/><wp:docPr id="1" name="Chart"/><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/chart"><c:chart/></a:graphicData></a:graphic></wp:inline></w:drawing></w:r></w:p>',
      },
      expected: /非图片|c:chart/,
    },
    {
      label: 'file:// hyperlink',
      docOpts: {
        bodyXml: '<w:p><w:hyperlink r:id="rId1"><w:r><w:t>local</w:t></w:r></w:hyperlink></w:p>',
        relsXml: '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink" Target="file:///etc/passwd" TargetMode="External"/>',
      },
      expected: /不支持的外部或复杂关系/,
    },
    {
      label: 'linked external image r:link',
      docOpts: {
        bodyXml: '<w:p><w:r><w:drawing><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture"><a:blip r:link="rId1"/></a:graphicData></a:graphic></w:drawing></w:r></w:p>',
        relsXml: '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="https://example.com/a.png" TargetMode="External"/>',
      },
      expected: /不支持的外部或复杂关系/,
    },
    {
      label: 'non-PNG/JPEG embedded image (.gif)',
      docOpts: {
        bodyXml: `<w:p><w:r>${makeInlineDrawingXml({ relId: 'rId1', cx: 10000, cy: 10000, docPrId: 1, docPrName: 'GifPic' })}</w:r></w:p>`,
        relsXml: '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media/anim.gif"/>',
        media: { 'word/media/anim.gif': { ext: 'gif', mime: 'image/gif', bytes: new Uint8Array(gifBytes) } },
      },
      expected: /仅支持原生 PNG\/JPEG/,
    },
    {
      label: 'numbering picBullet',
      docOpts: {
        numberingXml:
          '<w:numbering xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">' +
          '<w:abstractNum w:abstractNumId="1"><w:lvl w:ilvl="0"><w:lvlPicBulletId w:val="0"/></w:lvl></w:abstractNum>' +
          '<w:num w:numId="1"><w:abstractNumId w:val="1"/></w:num>' +
          '</w:numbering>',
        bodyXml: '<w:p><w:pPr><w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr></w:pPr><w:r><w:t>Bullet</w:t></w:r></w:p>',
      },
      expected: /w:lvlPicBulletId/,
    },
    {
      label: 'style rel attribute',
      docOpts: {
        stylesXml:
          '<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">' +
          '<w:style w:type="paragraph" w:styleId="BadStyle"><w:name w:val="Bad"/><w:pPr><w:pBdr w:id="1" r:id="rId9"/></w:pPr></w:style>' +
          '</w:styles>',
        bodyXml: '<w:p><w:pPr><w:pStyle w:val="BadStyle"/></w:pPr><w:r><w:t>Styled</w:t></w:r></w:p>',
      },
      expected: /样式定义包含外部关系引用/,
    },
  ];

  for (const tc of invalidCases) {
    const src = await buildRichSourceDocx(tc.docOpts);
    await assert.rejects(
      importDocxBlocks({
        targetParts: new Map(targetParts),
        targetDocumentXml: targetDocXml,
        at: 'p:0',
        position: 'after',
        sourceDocx: src,
        sourceRange: parseDocxBlockRange('p:0..p:0'),
      }),
      tc.expected,
      `Expected fail-closed rejection for: ${tc.label}`,
    );
  }

  // Symlinked sourceDocx outside vault fails closed AND mode: 'markdown' fallback succeeds when sourceDocx contains unsupported VML
  const kb = new KnowledgeBase(host, path.join(home, 'vaults'));
  const vault = await kb.createVault({ vaultId: 'kb-fallback', name: '回退与安全柜' });
  const srcWithVml = await buildRichSourceDocx({
    docNamespaces: 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:v="urn:schemas-microsoft-com:vml" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"',
    bodyXml: '<w:p><w:r><w:t>方案正文与VML占位</w:t><w:pict><v:shape id="s1"/></w:pict></w:r></w:p>',
  });
  const filesDir = path.join(kb.vaultRoot(vault.vaultId), 'files', 'batch-manual', 'source-1');
  await fs.mkdir(filesDir, { recursive: true });
  await fs.writeFile(path.join(filesDir, 'source.docx'), srcWithVml);

  const outsideDoc = path.join(sandbox, 'outside.docx');
  await fs.writeFile(outsideDoc, await buildMinimalTargetDocx('<w:p><w:r><w:t>外</w:t></w:r></w:p>'));

  const matVml = await kb.save(vault.vaultId, {
    action: 'create',
    kind: 'material',
    fields: {
      title: '含VML素材',
      sourceDocx: 'files/batch-manual/source-1/source.docx',
      sourceRange: 'p:0..p:0',
    },
    body: '结构化降级后的标准 Markdown 正文。',
  });

  const tenderPath = path.join(sandbox, 'tender.docx');
  await fs.writeFile(tenderPath, await buildMinimalTargetDocx('<w:p><w:r><w:t>一、方案</w:t></w:r></w:p>'));
  const projRoot = path.join(home, 'projects', 'p-fallback');
  await runProject(host, [
    'init',
    '--root', projRoot,
    '--name', '回退测试',
    '--deadline', '2028-05-01',
    '--vault', vault.vaultId,
    '--workflow-mode', 'direct',
    '--tender', tenderPath,
  ]);
  await runProject(host, [
    'extract',
    '--project', projRoot,
    '--tender', 'tender/1.docx',
    '--draft', 'main',
    '--ranges', JSON.stringify([{ from: 'p:0', to: 'p:0' }]),
  ]);

  // Auto mode rejects VML fail-closed without mutating draft
  await assert.rejects(
    runProject(host, [
      'edit',
      '--project', projRoot,
      '--draft', 'main',
      '--ops', JSON.stringify([{ op: 'copy_from_kb', at: 'p:0', position: 'after', kbId: matVml.id }]),
    ]),
    /w:pict/,
  );
  // Explicit mode: 'markdown' succeeds cleanly on matVml
  await runProject(host, [
    'edit',
    '--project', projRoot,
    '--draft', 'main',
    '--ops', JSON.stringify([{ op: 'copy_from_kb', at: 'p:0', position: 'after', kbId: matVml.id, mode: 'markdown' }]),
  ]);
  const docText = await readDocument(await fs.readFile(path.join(projRoot, 'draft/main.docx')), { mode: 'blocks', from: 'p:0', limit: 10 });
  assert.match(docText.items.map((b) => b.text).join('\n'), /结构化降级后的标准 Markdown 正文/);

  // Creating a symlinked sourceDocx inside vault fails closed on vault load / sourceDocx read
  const matSymlink = await kb.save(vault.vaultId, {
    action: 'create',
    kind: 'material',
    fields: {
      title: '越界符号链接',
      sourceDocx: 'files/batch-manual/source-1/symlink.docx',
      sourceRange: 'p:0..p:0',
    },
    body: '不应读取',
  });
  await fs.symlink(outsideDoc, path.join(filesDir, 'symlink.docx'));
  await assert.rejects(
    runProject(host, [
      'edit',
      '--project', projRoot,
      '--draft', 'main',
      '--ops', JSON.stringify([{ op: 'copy_from_kb', at: 'p:0', position: 'after', kbId: matSymlink.id }]),
    ]),
    /无效或不可读|符号链接/,
  );
  void pngBytes;
});

test('slice3 E2E C01-C17 + finalize: verbatim DOCX material with merged table + image, blank fill, adapt media & C17 failure modes', async (t) => {
  const { sandbox, home, host } = await setupSandbox(t, 'slice3-e2e');
  const kb = new KnowledgeBase(host, path.join(home, 'vaults'));
  const vault = await kb.createVault({ vaultId: 'kb-e2e', name: '全链路资料柜' });

  await kb.save(vault.vaultId, { action: 'update', kind: 'subject', fields: { legalName: '示例工程有限公司' } });
  await kb.verify(vault.vaultId, 'subject', 'subject', ['legalName']);

  const pngBytes = new Uint8Array(await fs.readFile('tests/fixtures/evidence-2x1.png'));
  const srcDocx = await buildRichSourceDocx({
    stylesXml:
      '<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">' +
      '<w:style w:type="paragraph" w:styleId="TechLead"><w:name w:val="TechLead"/><w:rPr><w:b/></w:rPr></w:style>' +
      '</w:styles>',
    relsXml:
      '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media/diagram.png"/>',
    media: { 'word/media/diagram.png': { ext: 'png', mime: 'image/png', bytes: pngBytes } },
    bodyXml:
      // Section 1 (p:0..t:0): verbatim table + image
      '<w:p><w:pPr><w:outlineLvl w:val="0"/></w:pPr><w:r><w:t>一、固定响应规格表</w:t></w:r></w:p>' +
      '<w:p><w:pPr><w:pStyle w:val="TechLead"/></w:pPr><w:r><w:t>固定承诺条款，项目负责人：【负责人】。</w:t></w:r></w:p>' +
      '<w:tbl>' +
      '<w:tblPr><w:tblW w:w="8000" w:type="dxa"/></w:tblPr>' +
      '<w:tblGrid><w:gridCol w:w="4000"/><w:gridCol w:w="4000"/></w:tblGrid>' +
      '<w:tr><w:tc><w:tcPr><w:gridSpan w:val="2"/></w:tcPr><w:p><w:r><w:t>设备参数与附图</w:t></w:r></w:p></w:tc></w:tr>' +
      `<w:tr><w:tc><w:p><w:r><w:t>响应品牌：________</w:t></w:r></w:p></w:tc><w:tc><w:p><w:r>${makeInlineDrawingXml({ relId: 'rId1', cx: 300000, cy: 150000, docPrId: 1, docPrName: 'SpecPic' })}</w:r></w:p></w:tc></w:tr>` +
      '</w:tbl>' +
      // Section 2 (p:2..p:3): adapt material with embedded image
      '<w:p><w:pPr><w:outlineLvl w:val="0"/></w:pPr><w:r><w:t>二、实施流程附图</w:t></w:r></w:p>' +
      `<w:p><w:r><w:t>标准流程说明</w:t>${makeInlineDrawingXml({ relId: 'rId1', cx: 300000, cy: 150000, docPrId: 2, docPrName: 'FlowPic' })}</w:r></w:p>`,
  });
  const srcPath = path.join(sandbox, 'source-templates.docx');
  await fs.writeFile(srcPath, srcDocx);

  const ingested = await kb.ingestMaterials(
    vault.vaultId,
    [{ kind: 'docx', sourcePath: srcPath, originalPath: srcPath }],
    path.join(sandbox, 'stage'),
  );
  const cands = await Promise.all(ingested.candidates.map((c) => kb.getCandidate(vault.vaultId, c.id)));
  const c1 = cands.find((c) => c.fields.title === '一、固定响应规格表')!;
  const c2 = cands.find((c) => c.fields.title === '二、实施流程附图')!;

  const matVerbatim = await kb.save(vault.vaultId, {
    action: 'create',
    kind: 'material',
    fields: {
      title: '固定响应规格表',
      files: c1.fields.files,
      sourceDocx: c1.fields.sourceDocx,
      sourceRange: c1.fields.sourceRange,
    },
    body: c1.body,
    dismissCandidateIds: [c1.id],
  });
  await kb.setPolicy(vault.vaultId, 'material', matVerbatim.id, {
    inclusion: 'always',
    reuseMode: 'verbatim',
    applyWhen: '技术标固定表格原样放入',
  });

  const matAdapt = await kb.save(vault.vaultId, {
    action: 'create',
    kind: 'material',
    fields: {
      title: '实施流程附图',
      files: c2.fields.files,
      sourceDocx: c2.fields.sourceDocx,
      sourceRange: c2.fields.sourceRange,
    },
    body: c2.body,
    dismissCandidateIds: [c2.id],
  });
  await kb.setPolicy(vault.vaultId, 'material', matAdapt.id, {
    inclusion: 'always',
    reuseMode: 'adapt',
  });

  const tenderBytes = await buildMinimalTargetDocx(
    '<w:p><w:r><w:t>一、规格响应</w:t></w:r></w:p>' +
      '<w:p><w:r><w:t>二、实施流程</w:t></w:r></w:p>',
  );
  const tenderPath = path.join(sandbox, 'tender.docx');
  await fs.writeFile(tenderPath, tenderBytes);

  const projRoot = path.join(home, 'projects', 'p-e2e');
  await runProject(host, [
    'init',
    '--root', projRoot,
    '--name', '跨DOCX闭环项目',
    '--deadline', '2028-09-01',
    '--vault', vault.vaultId,
    '--workflow-mode', 'outline_first',
    '--tender', tenderPath,
  ]);

  const outlineDoc: OutlineDocument = {
    format: 'seal-outline-1',
    volumes: [{ name: 'main', tender: 'tender/1.docx', ranges: [{ from: 'p:0', to: 'p:1' }] }],
    nodes: [
      {
        id: 'n-spec',
        volume: 'main',
        parentId: null,
        level: 1,
        title: '一、规格响应',
        kind: 'authored',
        included: true,
        evidence: [{ source: 'kb', ref: matVerbatim.id }],
      },
      {
        id: 'n-flow',
        volume: 'main',
        parentId: null,
        level: 1,
        title: '二、实施流程',
        kind: 'authored',
        included: true,
        evidence: [{ source: 'kb', ref: matAdapt.id }],
      },
    ],
  };
  await runProject(host, [
    'outline',
    '--project', projRoot,
    '--action', 'save',
    '--volumes', JSON.stringify(outlineDoc.volumes),
    '--nodes', JSON.stringify(outlineDoc.nodes),
  ]);

  let snap = await readProjectSnapshot(host, projRoot);
  const key = await host.authorizationKey!(true);
  const ledgerToConfirm = structuredClone(snap.ledger);
  await confirmOutline(
    ledgerToConfirm,
    outlineDoc,
    {
      root: projRoot,
      vaultId: snap.project.vaultId,
      deadline: snap.project.deadline,
      mandatoryKbDigest: snap.mandatoryKbDigest,
    },
    key!,
    new Date().toISOString(),
  );
  await sealLedger(ledgerToConfirm, projRoot, key!);
  await fs.writeFile(path.join(projRoot, 'ledger.json'), JSON.stringify(ledgerToConfirm, null, 2));
  await fs.writeFile(snap.anchor.path, JSON.stringify(ledgerToConfirm.integrity));

  await runProject(host, [
    'extract',
    '--project', projRoot,
    '--tender', 'tender/1.docx',
    '--draft', 'main',
    '--ranges', JSON.stringify([{ from: 'p:0', to: 'p:1' }]),
  ]);

  // Copy both DOCX materials via copy_from_kb (default auto -> mode: "docx")
  await runProject(host, [
    'edit',
    '--project', projRoot,
    '--draft', 'main',
    '--ops', JSON.stringify([
      { op: 'copy_from_kb', at: 'p:0', position: 'after', kbId: matVerbatim.id },
      { op: 'copy_from_kb', at: 'p:1', position: 'after', kbId: matAdapt.id },
    ]),
  ]);

  // Verify ledger recorded mode: 'docx' + mediaHashes and draft has zero C06 template mutations
  snap = await readProjectSnapshot(host, projRoot);
  assert.equal(snap.ledger.kbCopies?.length, 2);
  assert.equal(snap.ledger.kbCopies?.[0].mode, 'docx');
  assert.deepEqual(snap.ledger.kbCopies?.[0].mediaHashes, [sha256Hex(pngBytes)]);

  const cmpBeforeFill = await compareDocuments(
    await fs.readFile(path.join(projRoot, 'draft/main.base.docx')),
    await fs.readFile(path.join(projRoot, 'draft/main.docx')),
  );
  assert.equal(cmpBeforeFill.some((d) => d.kind === 'modified' || d.kind === 'deleted'), false);

  // Fill placeholders inside the imported verbatim paragraph + merged table cell -> C01-C17 must ALL pass (0 blocking)!
  const draftRead = await readDocument(await fs.readFile(path.join(projRoot, 'draft/main.docx')), {
    mode: 'blocks',
    from: 'p:0',
    limit: 30,
  });
  const paraLeader = draftRead.items.find((b) => b.address && b.text.includes('固定承诺条款'))!;
  const cellBrandPara = draftRead.items.find((b) => b.address && b.kind === 'paragraph' && b.text.includes('响应品牌：'))!;
  assert.ok(paraLeader?.address && cellBrandPara?.address);
  const tblBrandAddress = cellBrandPara.address.replace(/\/r:\d+\/c:\d+\/p:\d+$/, '');

  await runProject(host, [
    'edit',
    '--project', projRoot,
    '--draft', 'main',
    '--ops', JSON.stringify([
      { op: 'replace', at: paraLeader.address, find: '【负责人】', value: '张三' },
      { op: 'replace', at: cellBrandPara.address, find: '________', value: '合成旗舰型号' },
    ]),
  ]);

  const checkClean = (await runProject(host, ['check', '--project', projRoot, '--json'])) as {
    blockingCounts: Record<string, number>;
    ready: boolean;
  };
  assert.equal(checkClean.ready, true, JSON.stringify(checkClean.blockingCounts));
  assert.equal(checkClean.blockingCounts.C06, 0);
  assert.equal(checkClean.blockingCounts.C16, 0);
  assert.equal(checkClean.blockingCounts.C17, 0);

  // Finalize strips _Seal_C_ bookmarks while preserving merged table, custom styles, and images!
  const snapReady = await readProjectSnapshot(host, projRoot);
  const finalized = await finalizeDocument(
    await fs.readFile(path.join(projRoot, 'draft/main.docx')),
    await fs.readFile(path.join(projRoot, 'draft/main.base.docx')),
    {
      draftSha256: sha256Hex(await fs.readFile(path.join(projRoot, 'draft/main.docx'))),
      baseSha256: sha256Hex(await fs.readFile(path.join(projRoot, 'draft/main.base.docx'))),
      marks: [],
    },
    host,
  );
  const finalParts = await validatePackageStructure(finalized);
  const finalXml = dec.decode(finalParts.get('word/document.xml')!);
  assert.equal(sealCopyRanges(finalXml).length, 0);
  assert.match(finalXml, /<w:gridSpan w:val="2"\/>/);
  assert.match(finalXml, /合成旗舰型号/);
  assert.deepEqual(auditImageLayout(finalXml, dec.decode(finalParts.get('word/styles.xml')!)), []);
  void snapReady;

  // Negative 1: deleting imported image paragraph of adapt+always material fails C17 missing_evidence
  const adaptFlowPara = draftRead.items.find((b) => b.address && b.text.includes('标准流程说明'))!;
  assert.ok(adaptFlowPara?.address);
  const draftBackup = await fs.readFile(path.join(projRoot, 'draft/main.docx'));
  const ledgerBackup = await fs.readFile(path.join(projRoot, 'ledger.json'));
  const snapBeforeNeg = await readProjectSnapshot(host, projRoot);
  const anchorBackup = await fs.readFile(snapBeforeNeg.anchor.path);

  await runProject(host, [
    'edit',
    '--project', projRoot,
    '--draft', 'main',
    '--ops', JSON.stringify([{ op: 'delete', at: adaptFlowPara.address }]),
  ]);
  const checkAfterDeleteAdapt = (await runProject(host, ['check', '--project', projRoot, '--group', 'C17'])) as {
    volumes: Array<{ results: { C17: Array<{ kind: string; ref?: string }> } }>;
  };
  assert.ok(
    checkAfterDeleteAdapt.volumes[0].results.C17.some(
      (i) => i.kind === 'missing_evidence' && i.ref === matAdapt.id,
    ),
  );

  // Restore snapshot before Negative 2: editing static clause inside verbatim paragraph triggers verbatim_mismatch
  await fs.writeFile(path.join(projRoot, 'draft/main.docx'), draftBackup);
  await fs.writeFile(path.join(projRoot, 'ledger.json'), ledgerBackup);
  await fs.writeFile(snapBeforeNeg.anchor.path, anchorBackup);

  await runProject(host, [
    'edit',
    '--project', projRoot,
    '--draft', 'main',
    '--ops', JSON.stringify([{ op: 'replace', at: paraLeader.address, find: '固定承诺条款', value: '改写后条款' }]),
  ]);
  const checkAfterStaticRewrite = (await runProject(host, ['check', '--project', projRoot, '--group', 'C17'])) as {
    volumes: Array<{ results: { C17: Array<{ kind: string; ref?: string }> } }>;
  };
  assert.ok(
    checkAfterStaticRewrite.volumes[0].results.C17.some(
      (i) => i.kind === 'verbatim_mismatch' && i.ref === matVerbatim.id,
    ),
  );

  // Negative 3: restore clean snapshot first, verify C17 passes, then deleting imported table triggers verbatim_mismatch
  await fs.writeFile(path.join(projRoot, 'draft/main.docx'), draftBackup);
  await fs.writeFile(path.join(projRoot, 'ledger.json'), ledgerBackup);
  await fs.writeFile(snapBeforeNeg.anchor.path, anchorBackup);
  const checkBeforeDeleteTbl = (await runProject(host, ['check', '--project', projRoot, '--group', 'C17'])) as {
    volumes: Array<{ results: { C17: Array<{ kind: string; ref?: string }> } }>;
  };
  assert.deepEqual(checkBeforeDeleteTbl.volumes[0].results.C17, []);

  await runProject(host, [
    'edit',
    '--project', projRoot,
    '--draft', 'main',
    '--ops', JSON.stringify([{ op: 'delete', at: tblBrandAddress }]),
  ]);
  const checkAfterDeleteTbl = (await runProject(host, ['check', '--project', projRoot, '--group', 'C17'])) as {
    volumes: Array<{ results: { C17: Array<{ kind: string; ref?: string }> } }>;
  };
  assert.ok(
    checkAfterDeleteTbl.volumes[0].results.C17.some(
      (i) => i.kind === 'verbatim_mismatch' && i.ref === matVerbatim.id,
    ),
  );
});

test('slice3 copy_from_kb mode:docx with explicit pending preserves bookmark integrity, C10 highlights, confirmation & finalize', async (t) => {
  const { sandbox, home, host } = await setupSandbox(t, 'slice3-pending');
  const kb = new KnowledgeBase(host, path.join(home, 'vaults'));
  const vault = await kb.createVault({ vaultId: 'kb-pend', name: '待定复制柜' });
  const pngBytes = new Uint8Array(await fs.readFile('tests/fixtures/evidence-2x1.png'));
  const srcDocx = await buildRichSourceDocx({
    relsXml:
      '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media/cert.png"/>',
    media: { 'word/media/cert.png': { ext: 'png', mime: 'image/png', bytes: pngBytes } },
    bodyXml:
      '<w:p><w:pPr><w:outlineLvl w:val="0"/></w:pPr><w:r><w:t>一、待审技术承诺</w:t></w:r></w:p>' +
      `<w:p><w:r><w:t>关键承诺正文需企业拍板</w:t>${makeInlineDrawingXml({ relId: 'rId1', cx: 200000, cy: 100000, docPrId: 1, docPrName: 'Pic' })}</w:r></w:p>`,
  });
  const srcPath = path.join(sandbox, 'pend-src.docx');
  await fs.writeFile(srcPath, srcDocx);
  const ingested = await kb.ingestMaterials(
    vault.vaultId,
    [{ kind: 'docx', sourcePath: srcPath, originalPath: srcPath }],
    path.join(sandbox, 'stage'),
  );
  const cand = await kb.getCandidate(vault.vaultId, ingested.candidates[0].id);
  const mat = await kb.save(vault.vaultId, {
    action: 'create',
    kind: 'material',
    fields: {
      title: '待审技术承诺',
      files: cand.fields.files,
      sourceDocx: cand.fields.sourceDocx,
      sourceRange: cand.fields.sourceRange,
    },
    body: cand.body,
    dismissCandidateIds: [cand.id],
  });

  const wb = new WorkbenchHost(host);
  const tenderPath = path.join(sandbox, 'tender.docx');
  await fs.writeFile(tenderPath, await buildMinimalTargetDocx('<w:p><w:r><w:t>一、承诺章节</w:t></w:r></w:p>'));
  const created = (await wb.create({
    name: '待定复制项目',
    deadline: '2028-10-01',
    vaultId: vault.vaultId,
    workflowMode: 'direct',
    files: [tenderPath],
  })) as { id: string; root: string };

  await runProject(host, [
    'extract',
    '--project', created.root,
    '--tender', 'tender/1.docx',
    '--draft', 'main',
    '--ranges', JSON.stringify([{ from: 'p:0', to: 'p:0' }]),
  ]);

  await runProject(host, [
    'edit',
    '--project', created.root,
    '--draft', 'main',
    '--ops', JSON.stringify([
      {
        op: 'copy_from_kb',
        at: 'p:0',
        position: 'after',
        kbId: mat.id,
        pending: { category: '承诺', note: '请企业决策层核定该技术承诺' },
      },
    ]),
  ]);

  const draftXml = dec.decode((await validatePackageStructure(await fs.readFile(path.join(created.root, 'draft/main.docx')))).get('word/document.xml')!);
  assert.equal(sealCopyRanges(draftXml).length, 1);
  assert.ok(sealRanges(draftXml).length >= 1);

  const checkPending = (await runProject(host, ['check', '--project', created.root, '--json'])) as {
    blockingCounts: Record<string, number>;
  };
  assert.equal(checkPending.blockingCounts.C10, 0);
  assert.ok(checkPending.blockingCounts.C04 >= 1);

  const rev = await wb.review({ projectId: created.id });
  if (rev.kind !== 'project') {
    throw new Error('expected project review');
  }
  const keys = Object.values(rev.groups)
    .flatMap((g) => g.items)
    .filter((i) => i.actions.includes('confirm'))
    .map((i) => i.key);
  assert.ok(keys.length >= 1);
  await wb.act({
    projectId: created.id,
    revision: rev.revision,
    action: 'confirm',
    keys,
  });
  const afterConfirm = await wb.review({ projectId: created.id });
  if (afterConfirm.kind !== 'project') {
    throw new Error('expected project review after confirm');
  }
  assert.equal(afterConfirm.ready, true);

  await wb.finalize({ projectId: created.id, revision: afterConfirm.revision });
  const finalBytes = await fs.readFile(path.join(created.root, 'final/main.docx'));
  const finalParts = await validatePackageStructure(finalBytes);
  const finalXml = dec.decode(finalParts.get('word/document.xml')!);
  assert.equal(sealCopyRanges(finalXml).length, 0);
  assert.equal(sealRanges(finalXml).length, 0);
  assert.match(finalXml, /关键承诺正文需企业拍板/);
});

test('slice3 regression P1 #1: image-only DOCX copy with explicit pending creates pending label/item/confirmation and textless empty block fails closed', async (t) => {
  const { sandbox, home, host } = await setupSandbox(t, 'slice3-p1-img-pending');
  const kb = new KnowledgeBase(host, path.join(home, 'vaults'));
  const vault = await kb.createVault({ vaultId: 'kb-img-pend', name: '纯图待定测试柜' });
  const pngBytes = new Uint8Array(await fs.readFile('tests/fixtures/evidence-2x1.png'));
  const imgOnlyDocx = await buildRichSourceDocx({
    relsXml:
      '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media/cert.png"/>',
    media: { 'word/media/cert.png': { ext: 'png', mime: 'image/png', bytes: pngBytes } },
    bodyXml:
      '<w:p><w:pPr><w:outlineLvl w:val="0"/></w:pPr><w:r><w:t>一、纯图资质节点</w:t></w:r></w:p>' +
      `<w:p><w:pPr><w:jc w:val="center"/></w:pPr><w:r>${makeInlineDrawingXml({ relId: 'rId1', cx: 300000, cy: 150000, docPrId: 1, docPrName: 'OnlyPic' })}</w:r></w:p>` +
      '<w:p><w:pPr><w:outlineLvl w:val="0"/></w:pPr><w:r><w:t>二、空白正文节点</w:t></w:r></w:p>' +
      '<w:p/>',
  });
  const srcPath = path.join(sandbox, 'img-only.docx');
  await fs.writeFile(srcPath, imgOnlyDocx);
  const ingested = await kb.ingestMaterials(
    vault.vaultId,
    [{ kind: 'docx', sourcePath: srcPath, originalPath: srcPath }],
    path.join(sandbox, 'stage'),
  );
  const cands = await Promise.all(ingested.candidates.map((c) => kb.getCandidate(vault.vaultId, c.id)));
  const imgCand = cands.find((c) => c.fields.title === '一、纯图资质节点')!;
  const matImg = await kb.save(vault.vaultId, {
    action: 'create',
    kind: 'material',
    fields: {
      title: '纯图待定资质',
      sourceDocx: imgCand.fields.sourceDocx,
      sourceRange: 'p:1..p:1',
    },
    body: imgCand.body,
  });
  await kb.setPolicy(vault.vaultId, 'material', matImg.id, {
    inclusion: 'on_demand',
    reuseMode: 'verbatim',
  });
  const matEmpty = await kb.save(vault.vaultId, {
    action: 'create',
    kind: 'material',
    fields: {
      title: '空白无图段落',
      sourceDocx: imgCand.fields.sourceDocx,
      sourceRange: 'p:3..p:3',
    },
    body: imgCand.body,
  });
  await kb.setPolicy(vault.vaultId, 'material', matEmpty.id, {
    inclusion: 'on_demand',
    reuseMode: 'adapt',
  });

  const tenderBytes = await buildMinimalTargetDocx(
    '<w:p><w:pPr><w:outlineLvl w:val="0"/></w:pPr><w:r><w:t>一、资质证明</w:t></w:r></w:p>' +
      '<w:p><w:r><w:t>以下挂载企业资质：</w:t></w:r></w:p>',
    '<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:style w:type="paragraph" w:styleId="Heading1"><w:name w:val="Heading 1"/><w:pPr><w:outlineLvl w:val="0"/></w:pPr></w:style></w:styles>',
  );
  const tenderPath = path.join(sandbox, 'tender.docx');
  await fs.writeFile(tenderPath, tenderBytes);

  const wb = new WorkbenchHost(host);
  const created = (await wb.create({
    name: '纯图待定标书',
    deadline: '2028-10-01',
    vaultId: vault.vaultId,
    workflowMode: 'direct',
    files: [tenderPath],
  })) as { id: string; root: string };
  await runProject(host, [
    'extract',
    '--project', created.root,
    '--tender', 'tender/1.docx',
    '--draft', 'main',
    '--ranges', JSON.stringify([{ from: 'p:0', to: 'p:1' }]),
  ]);

  await runProject(host, [
    'edit',
    '--project', created.root,
    '--draft', 'main',
    '--ops', JSON.stringify([
      {
        op: 'copy_from_kb',
        at: 'p:1',
        position: 'after',
        kbId: matImg.id,
        mode: 'docx',
        pending: { category: '承诺', note: '纯图资质需人拍板确认' },
      },
    ]),
  ]);

  const draftBytes = await fs.readFile(path.join(created.root, 'draft/main.docx'));
  const draftParts = await validatePackageStructure(draftBytes);
  const draftXml = dec.decode(draftParts.get('word/document.xml')!);
  assert.match(draftXml, /（图片待核对1）/);
  assert.match(draftXml, /<w:highlight w:val="yellow"\/>/);
  assert.equal(sealCopyRanges(draftXml).length, 1);
  assert.equal(sealRanges(draftXml).filter((r) => r.name.startsWith('_Seal_P_')).length, 1);

  const checkPending = (await runProject(host, ['check', '--project', created.root, '--json'])) as {
    blockingCounts: Record<string, number>;
  };
  assert.ok(checkPending.blockingCounts.C04 >= 1);
  assert.equal(checkPending.blockingCounts.C10, 0);
  assert.equal(checkPending.blockingCounts.C17, 0);

  const rev = await wb.review({ projectId: created.id });
  if (rev.kind !== 'project') throw new Error('expected project review');
  const keys = Object.values(rev.groups)
    .flatMap((g) => g.items)
    .filter((i) => i.actions.includes('confirm'))
    .map((i) => i.key);
  assert.ok(keys.length >= 1);
  await wb.act({ projectId: created.id, revision: rev.revision, action: 'confirm', keys });
  const afterConfirm = await wb.review({ projectId: created.id });
  if (afterConfirm.kind !== 'project') throw new Error('expected project review after confirm');
  assert.equal(afterConfirm.ready, true);

  await wb.finalize({ projectId: created.id, revision: afterConfirm.revision });
  const finalParts = await validatePackageStructure(await fs.readFile(path.join(created.root, 'final/main.docx')));
  const finalXml = dec.decode(finalParts.get('word/document.xml')!);
  assert.equal(sealCopyRanges(finalXml).length, 0);
  assert.equal(sealRanges(finalXml).length, 0);
  assert.match(finalXml, /（图片待核对1）/);
  assert.doesNotMatch(finalXml, /<w:highlight w:val="yellow"\/>/);
  assert.match(finalXml, /<w:drawing>/);
  assert.deepEqual(auditImageLayout(finalXml, dec.decode(finalParts.get('word/styles.xml')!)), []);

  // Empty whitespace-only DOCX block with explicit pending must fail closed instead of dropping pending
  await assert.rejects(
    () =>
      runProject(host, [
        'edit',
        '--project', created.root,
        '--draft', 'main',
        '--ops', JSON.stringify([
          {
            op: 'copy_from_kb',
            at: 'p:1',
            position: 'after',
            kbId: matEmpty.id,
            mode: 'docx',
            pending: { category: '承诺', note: '空段落无法待定' },
          },
        ]),
      ]),
    /不含可见文本或图片|无法生成待定确认项/,
  );
});

test('slice3 regression P1 #2 & P2 #3: top-level unknown containers, aliased namespaces, and local rels fail closed while body bookmarks stay safe', async () => {
  const targetDoc = await buildMinimalTargetDocx('<w:p><w:r><w:t>Target</w:t></w:r></w:p>');
  const targetParts = await validatePackageStructure(targetDoc);
  const targetDocXml = dec.decode(targetParts.get('word/document.xml')!);

  // P1 #2: w:sdt between p:0 and p:1 must reject on both preview and import (never silently drop CRITICAL_CLAUSE)
  const sdtSource = await buildRichSourceDocx({
    bodyXml:
      '<w:p><w:r><w:t>Before</w:t></w:r></w:p>' +
      '<w:sdt><w:sdtContent><w:p><w:r><w:t>CRITICAL_CLAUSE</w:t></w:r></w:p></w:sdtContent></w:sdt>' +
      '<w:p><w:r><w:t>After</w:t></w:r></w:p>',
  });
  await assert.rejects(
    () => previewDocxBlockKinds(sdtSource, { from: 'p:0', to: 'p:1' }),
    /w:sdt|不支持的顶层容器/,
  );
  await assert.rejects(
    () =>
      importDocxBlocks({
        targetParts: new Map(targetParts),
        targetDocumentXml: targetDocXml,
        at: 'p:0',
        position: 'after',
        sourceDocx: sdtSource,
        sourceRange: { from: 'p:0', to: 'p:1' },
      }),
    /w:sdt|不支持的顶层容器/,
  );

  // Top-level sectPr between p:0 and p:1 also fails closed
  const midSectSource = await buildRichSourceDocx({
    bodyXml:
      '<w:p><w:r><w:t>Part1</w:t></w:r></w:p>' +
      '<w:sectPr><w:pgSz w:w="11906" w:h="16838"/></w:sectPr>' +
      '<w:p><w:r><w:t>Part2</w:t></w:r></w:p>',
  });
  await assert.rejects(
    () =>
      importDocxBlocks({
        targetParts: new Map(targetParts),
        targetDocumentXml: targetDocXml,
        at: 'p:0',
        position: 'after',
        sourceDocx: midSectSource,
        sourceRange: { from: 'p:0', to: 'p:1' },
      }),
    /w:sectPr|不支持的顶层容器/,
  );

  // Body-level canonical bookmarkStart/bookmarkEnd around/between paragraphs succeed and stay paired
  const bodyBookmarkSource = await buildRichSourceDocx({
    bodyXml:
      '<w:p><w:r><w:t>StartPara</w:t></w:r></w:p>' +
      '<w:bookmarkStart w:id="9" w:name="BodyBm"/>' +
      '<w:p><w:r><w:t>InsideBodyBm</w:t></w:r></w:p>' +
      '<w:bookmarkEnd w:id="9"/>',
  });
  const okBmParts = new Map(targetParts);
  const okBmRes = await importDocxBlocks({
    targetParts: okBmParts,
    targetDocumentXml: targetDocXml,
    at: 'p:0',
    position: 'after',
    sourceDocx: bodyBookmarkSource,
    sourceRange: { from: 'p:0', to: 'p:1' },
  });
  assert.match(okBmRes.compiledXml, /BodyBm/);
  assert.equal(okBmRes.importedBlockCount, 2);

  // P2 #3a: Equivalent WordprocessingML prefix xmlns:x cannot bypass forbidden element checks
  const aliasedFootnoteSource = await buildRichSourceDocx({
    docNamespaces:
      'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" ' +
      'xmlns:x="http://schemas.openxmlformats.org/wordprocessingml/2006/main"',
    bodyXml: '<w:p><w:r><w:t>Clause</w:t><x:footnoteReference w:id="1"/></w:r></w:p>',
  });
  await assert.rejects(
    () =>
      importDocxBlocks({
        targetParts: new Map(targetParts),
        targetDocumentXml: targetDocXml,
        at: 'p:0',
        position: 'after',
        sourceDocx: aliasedFootnoteSource,
        sourceRange: { from: 'p:0', to: 'p:0' },
      }),
    /非规范|不支持的元素/,
  );

  // P2 #3b: Default xmlns unprefixed WordprocessingML inside a paragraph fails canonical prefix check
  const defaultNsSource = await buildRichSourceDocx({
    bodyXml: '<w:p><r xmlns="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><t>Unprefixed</t></r></w:p>',
  });
  await assert.rejects(
    () =>
      importDocxBlocks({
        targetParts: new Map(targetParts),
        targetDocumentXml: targetDocXml,
        at: 'p:0',
        position: 'after',
        sourceDocx: defaultNsSource,
        sourceRange: { from: 'p:0', to: 'p:0' },
      }),
    /非规范/,
  );

  // P2 #3c: Equivalent VML namespace prefix xmlns:vml cannot bypass VML rejection
  const aliasedVmlSource = await buildRichSourceDocx({
    docNamespaces:
      'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" ' +
      'xmlns:vml="urn:schemas-microsoft-com:vml"',
    bodyXml: '<w:p><w:r><vml:shape id="s1"/></w:r></w:p>',
  });
  await assert.rejects(
    () =>
      importDocxBlocks({
        targetParts: new Map(targetParts),
        targetDocumentXml: targetDocXml,
        at: 'p:0',
        position: 'after',
        sourceDocx: aliasedVmlSource,
        sourceRange: { from: 'p:0', to: 'p:0' },
      }),
    /不支持的元素|vml:shape/,
  );

  // P2 #3d: Local xmlns:rel declaration inside a style fragment triggers relationship rejection
  const localRelStyleSource = await buildRichSourceDocx({
    stylesXml:
      '<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">' +
      '<w:style w:type="paragraph" w:styleId="BadStyle">' +
      '<w:rPr xmlns:rel="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><w:color rel:id="rId9" w:val="000000"/></w:rPr>' +
      '</w:style></w:styles>',
    bodyXml: '<w:p><w:pPr><w:pStyle w:val="BadStyle"/></w:pPr><w:r><w:t>Text</w:t></w:r></w:p>',
  });
  await assert.rejects(
    () =>
      importDocxBlocks({
        targetParts: new Map(targetParts),
        targetDocumentXml: targetDocXml,
        at: 'p:0',
        position: 'after',
        sourceDocx: localRelStyleSource,
        sourceRange: { from: 'p:0', to: 'p:0' },
      }),
    /外部关系引用/,
  );
});

test('slice3 regression P2 #4, #5, #6: docDefaults isolation, numStyleLink/styleLink closure, and field bookmark rewriting', async () => {
  const targetDoc = await buildMinimalTargetDocx(
    '<w:p><w:bookmarkStart w:id="5" w:name="B"/><w:r><w:t>Native Target</w:t></w:r><w:bookmarkEnd w:id="5"/></w:p>',
    '<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">' +
      '<w:docDefaults><w:rPrDefault><w:rPr><w:sz w:val="20"/></w:rPr></w:rPrDefault></w:docDefaults>' +
      '</w:styles>',
  );

  // Combined valid test: P2 #4 (docDefaults 36 + default char color + default pStyle + default tblStyle),
  // P2 #5 (numStyleLink -> numbering style -> num -> abstractNum w/ styleLink),
  // P2 #6 (fldSimple REF B, split complex PAGEREF b, HYPERLINK \l B, safe PAGE)
  const sourceDocx = await buildRichSourceDocx({
    stylesXml:
      '<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">' +
      '<w:docDefaults>' +
      '<w:pPrDefault><w:pPr><w:spacing w:after="160"/></w:pPr></w:pPrDefault>' +
      '<w:rPrDefault><w:rPr><w:sz w:val="36"/><w:rFonts w:ascii="SimSun"/></w:rPr></w:rPrDefault>' +
      '</w:docDefaults>' +
      '<w:style w:type="character" w:default="1" w:styleId="DefChar"><w:rPr><w:color w:val="112233"/></w:rPr></w:style>' +
      '<w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style>' +
      '<w:style w:type="table" w:default="1" w:styleId="DefTbl"><w:name w:val="DefTbl"/><w:tblPr><w:tblCellMar><w:left w:w="220" w:type="dxa"/></w:tblCellMar></w:tblPr></w:style>' +
      '<w:style w:type="numbering" w:styleId="LinkedList"><w:name w:val="LinkedList"/><w:pPr><w:numPr><w:numId w:val="20"/></w:numPr></w:pPr></w:style>' +
      '</w:styles>',
    numberingXml:
      '<w:numbering xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">' +
      '<w:abstractNum w:abstractNumId="10"><w:numStyleLink w:val="LinkedList"/></w:abstractNum>' +
      '<w:abstractNum w:abstractNumId="21"><w:styleLink w:val="LinkedList"/><w:lvl w:ilvl="0"><w:numFmt w:val="decimal"/><w:lvlText w:val="%1."/></w:lvl></w:abstractNum>' +
      '<w:num w:numId="1"><w:abstractNumId w:val="10"/></w:num>' +
      '<w:num w:numId="20"><w:abstractNumId w:val="21"/></w:num>' +
      '</w:numbering>',
    bodyXml:
      '<w:p><w:pPr><w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr></w:pPr>' +
      '<w:bookmarkStart w:id="1" w:name="B"/>' +
      '<w:r><w:t>UnstyledClause</w:t></w:r>' +
      '<w:bookmarkEnd w:id="1"/>' +
      '<w:fldSimple w:instr=" REF B \\h "><w:r><w:t>UnstyledClause</w:t></w:r></w:fldSimple>' +
      '</w:p>' +
      '<w:p>' +
      '<w:r><w:fldChar w:fldCharType="begin"/></w:r>' +
      '<w:r><w:instrText xml:space="preserve"> PAGEREF </w:instrText></w:r>' +
      '<w:r><w:instrText>b</w:instrText></w:r>' +
      '<w:r><w:fldChar w:fldCharType="separate"/></w:r>' +
      '<w:r><w:t>1</w:t></w:r>' +
      '<w:r><w:fldChar w:fldCharType="end"/></w:r>' +
      '<w:fldSimple w:instr=" HYPERLINK &quot;https://example.com&quot; \\l &quot;B&quot; "><w:r><w:t>Remote</w:t></w:r></w:fldSimple>' +
      '<w:fldSimple w:instr=" HYPERLINK \\l &quot;B&quot; "><w:r><w:t>Jump</w:t></w:r></w:fldSimple>' +
      '<w:fldSimple w:instr=" PAGE "><w:r><w:t>1</w:t></w:r></w:fldSimple>' +
      '</w:p>' +
      '<w:tbl><w:tr><w:tc><w:p><w:r><w:t>UnstyledCell</w:t></w:r></w:p></w:tc></w:tr></w:tbl>',
  });

  const editedTarget = await editTextDocumentWithMeta(targetDoc, [
    {
      op: 'import_docx_blocks',
      at: 'p:0',
      position: 'after',
      sourceDocx,
      sourceRange: { from: 'p:0', to: 't:0' },
      copySeal: { name: '_Seal_C_regtest', id: 77 },
    },
  ]);
  const outParts = await validatePackageStructure(editedTarget.bytes);
  const outDocXml = dec.decode(outParts.get('word/document.xml')!);
  const outStylesXml = dec.decode(outParts.get('word/styles.xml')!);
  const outNumberingXml = dec.decode(outParts.get('word/numbering.xml')!);
  const prefix = `SealCopy_${sha256Hex(sourceDocx).slice(0, 8)}_`;

  // P2 #4 checks: isolated __DocDefaults style with w:sz=36 + merged char color=112233 + target docDefaults preserved at w:sz=20
  assert.match(outStylesXml, new RegExp(`w:styleId="${prefix}__DocDefaults"`));
  assert.match(outStylesXml, /<w:sz w:val="36"\/>/);
  assert.match(outStylesXml, /<w:color w:val="112233"\/>/);
  assert.match(outStylesXml, new RegExp(`w:styleId="${prefix}Normal"[\\s\\S]*?<w:basedOn w:val="${prefix}__DocDefaults"\\/>`));
  assert.match(outStylesXml, new RegExp(`w:styleId="${prefix}DefTbl"`));
  assert.match(outDocXml, new RegExp(`<w:pStyle w:val="${prefix}Normal"/>`));
  assert.match(outDocXml, new RegExp(`<w:tblStyle w:val="${prefix}DefTbl"/>`));
  assert.match(outStylesXml, /<w:docDefaults><w:rPrDefault><w:rPr><w:sz w:val="20"\/><\/w:rPr><\/w:rPrDefault><\/w:docDefaults>/);
  assert.match(outDocXml, /<w:p><w:bookmarkStart w:id="5" w:name="B"\/><w:r><w:t>Native Target<\/w:t>/);

  // P2 #5 checks: LinkedList style, backing num & styleLink all cloned & prefixed cleanly, no raw LinkedList ref left
  assert.match(outStylesXml, new RegExp(`w:styleId="${prefix}LinkedList"`));
  assert.match(outNumberingXml, new RegExp(`<w:numStyleLink w:val="${prefix}LinkedList"/>`));
  assert.match(outNumberingXml, new RegExp(`<w:styleLink w:val="${prefix}LinkedList"/>`));
  assert.match(outNumberingXml, /<w:lvlText w:val="%1\."\/>/);
  assert.doesNotMatch(outNumberingXml, /w:val="LinkedList"/);

  // P2 #6 + R3 P2 #3 checks: simple + split complex + pure internal HYPERLINK \l rewritten to B_Seal_1,
  // external URL remote fragment \l "B" preserved intact, PAGE left intact
  assert.match(outDocXml, /w:name="B_Seal_1"/);
  assert.match(outDocXml, /w:instr=" REF B_Seal_1 \\h "/);
  assert.match(outDocXml, /<w:instrText xml:space="preserve"> PAGEREF B_Seal_1<\/w:instrText>/);
  assert.match(outDocXml, /w:instr=" HYPERLINK &quot;https:\/\/example\.com&quot; \\l &quot;B&quot; "/);
  assert.match(outDocXml, /w:instr=" HYPERLINK \\l &quot;B_Seal_1&quot; "/);
  assert.match(outDocXml, /w:instr=" PAGE "/);

  // P2 #5 negative: broken numStyleLink fails closed
  const targetParts = await validatePackageStructure(targetDoc);
  const brokenNumLinkDocx = await buildRichSourceDocx({
    numberingXml:
      '<w:numbering xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">' +
      '<w:abstractNum w:abstractNumId="10"><w:numStyleLink w:val="MissingLinked"/></w:abstractNum>' +
      '<w:num w:numId="1"><w:abstractNumId w:val="10"/></w:num>' +
      '</w:numbering>',
    bodyXml: '<w:p><w:pPr><w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr></w:pPr><w:r><w:t>Item</w:t></w:r></w:p>',
  });
  await assert.rejects(
    () =>
      importDocxBlocks({
        targetParts: new Map(targetParts),
        targetDocumentXml: dec.decode(targetParts.get('word/document.xml')!),
        at: 'p:0',
        position: 'after',
        sourceDocx: brokenNumLinkDocx,
        sourceRange: { from: 'p:0', to: 'p:0' },
      }),
    /MissingLinked|编号样式/,
  );

  // P2 #6 negative: formula field, INCLUDETEXT, and unbalanced complex field fail closed
  for (const badBody of [
    '<w:p><w:fldSimple w:instr="= B + 1"><w:r><w:t>2</w:t></w:r></w:fldSimple></w:p>',
    '<w:p><w:fldSimple w:instr=" INCLUDETEXT &quot;secret.docx&quot; "><w:r><w:t>x</w:t></w:r></w:fldSimple></w:p>',
    '<w:p><w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText> PAGE </w:instrText></w:r></w:p>',
  ]) {
    const badFieldDocx = await buildRichSourceDocx({ bodyXml: badBody });
    await assert.rejects(
      () =>
        importDocxBlocks({
          targetParts: new Map(targetParts),
          targetDocumentXml: dec.decode(targetParts.get('word/document.xml')!),
          at: 'p:0',
          position: 'after',
          sourceDocx: badFieldDocx,
          sourceRange: { from: 'p:0', to: 'p:0' },
        }),
      /域|INCLUDETEXT|未闭合/,
    );
  }
});

test('slice3 regression R2 P1 #1: archived source.docx content modification invalidates copy receipt and C17 even with unchanged KB markdown', async (t) => {
  const { sandbox, home, host } = await setupSandbox(t, 'slice3-r2-p1');
  const kb = new KnowledgeBase(host, path.join(home, 'vaults'));
  const vault = await kb.createVault({ vaultId: 'kb-r2-p1', name: '源文档篡改检测柜' });

  const makeSource = async (clauseText: string) =>
    buildRichSourceDocx({
      bodyXml:
        '<w:p><w:pPr><w:outlineLvl w:val="0"/></w:pPr><w:r><w:t>一、固定服务条款</w:t></w:r></w:p>' +
        `<w:p><w:r><w:t>${clauseText}</w:t></w:r></w:p>`,
    });

  const v1Bytes = await makeSource('原文条款版本一：全天候现场响应');
  const srcPath = path.join(sandbox, 'clause.docx');
  await fs.writeFile(srcPath, v1Bytes);
  const ingested = await kb.ingestMaterials(
    vault.vaultId,
    [{ kind: 'docx', sourcePath: srcPath, originalPath: srcPath }],
    path.join(sandbox, 'stage'),
  );
  const cands = await Promise.all(ingested.candidates.map((c) => kb.getCandidate(vault.vaultId, c.id)));
  const cand = cands.find((c) => c.fields.title === '一、固定服务条款')!;
  const mat = await kb.save(vault.vaultId, {
    action: 'create',
    kind: 'material',
    fields: {
      title: '必放固定条款',
      sourceDocx: cand.fields.sourceDocx,
      sourceRange: cand.fields.sourceRange,
    },
    body: cand.body,
  });
  await kb.setPolicy(vault.vaultId, 'material', mat.id, {
    inclusion: 'always',
    reuseMode: 'verbatim',
  });

  const wb = new WorkbenchHost(host);
  const tenderPath = path.join(sandbox, 'tender.docx');
  await fs.writeFile(
    tenderPath,
    await buildMinimalTargetDocx('<w:p><w:r><w:t>一、商务响应</w:t></w:r></w:p>'),
  );
  const created = (await wb.create({
    name: '源文件摘要项目',
    deadline: '2028-10-01',
    vaultId: vault.vaultId,
    workflowMode: 'direct',
    files: [tenderPath],
  })) as { id: string; root: string };

  await runProject(host, [
    'extract',
    '--project', created.root,
    '--tender', 'tender/1.docx',
    '--draft', 'main',
    '--ranges', JSON.stringify([{ from: 'p:0', to: 'p:0' }]),
  ]);
  await runProject(host, [
    'edit',
    '--project', created.root,
    '--draft', 'main',
    '--ops', JSON.stringify([{ op: 'copy_from_kb', at: 'p:0', position: 'after', kbId: mat.id, mode: 'docx' }]),
  ]);

  const checkClean = (await runProject(host, ['check', '--project', created.root, '--group', 'C17'])) as {
    volumes: Array<{ results: { C17: Array<{ kind: string; ref?: string }> } }>;
  };
  assert.deepEqual(checkClean.volumes[0].results.C17, []);

  // Mutate ONLY archived source.docx bytes on disk while keeping entry .md fields/body unchanged
  const archivedPath = path.join(kb.vaultRoot(vault.vaultId), String(mat.fields.sourceDocx));
  const v2Bytes = await makeSource('原文条款版本二：已修改响应时限');
  await fs.writeFile(archivedPath, v2Bytes);

  const checkStale = (await runProject(host, ['check', '--project', created.root, '--group', 'C17'])) as {
    volumes: Array<{ results: { C17: Array<{ kind: string; ref?: string }> } }>;
  };
  assert.ok(
    checkStale.volumes[0].results.C17.some((issue) => issue.ref === mat.id),
  );

  // Restore original archived source.docx -> C17 passes again
  await fs.writeFile(archivedPath, v1Bytes);
  const checkRestored = (await runProject(host, ['check', '--project', created.root, '--group', 'C17'])) as {
    volumes: Array<{ results: { C17: Array<{ kind: string; ref?: string }> } }>;
  };
  assert.deepEqual(checkRestored.volumes[0].results.C17, []);
});

test('slice3 regression R2 P2 #2, #3, #4, #5: out-of-slice bookmarks, repeated list prefix isolation, shared batch identities, and missing numId', async () => {
  const targetDocWithBm = await buildMinimalTargetDocx(
    '<w:p><w:bookmarkStart w:id="9" w:name="B"/><w:r><w:t>Target B</w:t></w:r><w:bookmarkEnd w:id="9"/></w:p>',
  );
  const targetBmParts = await validatePackageStructure(targetDocWithBm);
  const targetBmXml = dec.decode(targetBmParts.get('word/document.xml')!);

  // R2 P2 #2: out-of-slice bookmark references in field/hyperlink reject; external URL fragment stays allowed
  for (const secondPara of [
    '<w:p><w:fldSimple w:instr=" REF B "><w:r><w:t>ref</w:t></w:r></w:fldSimple></w:p>',
    '<w:p><w:hyperlink w:anchor="B"><w:r><w:t>link</w:t></w:r></w:hyperlink></w:p>',
    '<w:p><w:fldSimple w:instr=" HYPERLINK \\l &quot;B&quot; "><w:r><w:t>link</w:t></w:r></w:fldSimple></w:p>',
  ]) {
    const outRefDocx = await buildRichSourceDocx({
      bodyXml:
        '<w:p><w:bookmarkStart w:id="1" w:name="B"/><w:r><w:t>Def</w:t></w:r><w:bookmarkEnd w:id="1"/></w:p>' +
        secondPara,
    });
    await assert.rejects(
      () =>
        importDocxBlocks({
          targetParts: new Map(targetBmParts),
          targetDocumentXml: targetBmXml,
          at: 'p:0',
          position: 'after',
          sourceDocx: outRefDocx,
          sourceRange: { from: 'p:1', to: 'p:1' },
        }),
      /切片外的书签/,
    );
  }
  const externalFragDocx = await buildRichSourceDocx({
    bodyXml:
      '<w:p><w:r><w:t>P0</w:t></w:r></w:p>' +
      '<w:p><w:fldSimple w:instr=" HYPERLINK &quot;https://example.com&quot; \\l &quot;top&quot; "><w:r><w:t>web</w:t></w:r></w:fldSimple></w:p>',
  });
  const extRes = await importDocxBlocks({
    targetParts: new Map(targetBmParts),
    targetDocumentXml: targetBmXml,
    at: 'p:0',
    position: 'after',
    sourceDocx: externalFragDocx,
    sourceRange: { from: 'p:1', to: 'p:1' },
  });
  assert.equal(extRes.importedBlockCount, 1);

  // R2 P2 #3: repeated import of numbered list keeps style + direct numId aligned per copy
  const listSourceDocx = await buildRichSourceDocx({
    stylesXml:
      '<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">' +
      '<w:style w:type="paragraph" w:styleId="ListPara"><w:name w:val="ListPara"/><w:pPr><w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr></w:pPr></w:style>' +
      '</w:styles>',
    numberingXml:
      '<w:numbering xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">' +
      '<w:abstractNum w:abstractNumId="10"><w:lvl w:ilvl="0"><w:numFmt w:val="decimal"/><w:lvlText w:val="%1."/></w:lvl></w:abstractNum>' +
      '<w:num w:numId="1"><w:abstractNumId w:val="10"/></w:num>' +
      '</w:numbering>',
    bodyXml:
      '<w:p><w:pPr><w:pStyle w:val="ListPara"/></w:pPr><w:r><w:t>StyledItem</w:t></w:r></w:p>' +
      '<w:p><w:pPr><w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr></w:pPr><w:r><w:t>DirectItem</w:t></w:r></w:p>',
  });
  const baseTarget = await buildMinimalTargetDocx('<w:p><w:r><w:t>Anchor</w:t></w:r></w:p>');
  const afterFirst = await editTextDocumentWithMeta(baseTarget, [
    {
      op: 'import_docx_blocks',
      at: 'p:0',
      position: 'after',
      sourceDocx: listSourceDocx,
      sourceRange: { from: 'p:0', to: 'p:1' },
      copySeal: { name: '_Seal_C_list1', id: 10 },
    },
  ]);
  const afterSecond = await editTextDocumentWithMeta(afterFirst.bytes, [
    {
      op: 'import_docx_blocks',
      at: 'p:0',
      position: 'after',
      sourceDocx: listSourceDocx,
      sourceRange: { from: 'p:0', to: 'p:1' },
      copySeal: { name: '_Seal_C_list2', id: 11 },
    },
  ]);
  const repeatedParts = await validatePackageStructure(afterSecond.bytes);
  const repeatedDocXml = dec.decode(repeatedParts.get('word/document.xml')!);
  const repeatedStylesXml = dec.decode(repeatedParts.get('word/styles.xml')!);
  const hash8 = sha256Hex(listSourceDocx).slice(0, 8);
  assert.match(repeatedStylesXml, new RegExp(`w:styleId="SealCopy_${hash8}_ListPara"[\\s\\S]*?<w:numId w:val="1"/>`));
  assert.match(repeatedStylesXml, new RegExp(`w:styleId="SealCopy_${hash8}_n2_ListPara"[\\s\\S]*?<w:numId w:val="2"/>`));
  const copy2Range = sealCopyRanges(repeatedDocXml).find((r) => r.name === '_Seal_C_list2')!;
  const copy2Xml = repeatedDocXml.slice(copy2Range.startXml, copy2Range.endXml);
  assert.match(copy2Xml, new RegExp(`<w:pStyle w:val="SealCopy_${hash8}_n2_ListPara"/>`));
  assert.match(copy2Xml, /<w:numId w:val="2"\/>/);
  assert.doesNotMatch(copy2Xml, /<w:numId w:val="1"\/>/);

  // R2 P2 #4: mixed batch with import_docx_blocks + insert_rows shares identity pool without duplicate bookmark IDs
  const mixTarget = await buildMinimalTargetDocx(
    '<w:p><w:r><w:t>Header</w:t></w:r></w:p>' +
      '<w:tbl><w:tr><w:tc><w:p><w:bookmarkStart w:id="1" w:name="RowBm"/><w:r><w:t>Tpl</w:t></w:r><w:bookmarkEnd w:id="1"/></w:p></w:tc></w:tr></w:tbl>',
  );
  const mixSrcDocx = await buildRichSourceDocx({
    bodyXml: '<w:p><w:bookmarkStart w:id="5" w:name="CopiedBm"/><w:r><w:t>Block</w:t></w:r><w:bookmarkEnd w:id="5"/></w:p>',
  });
  const mixRes = await editTextDocumentWithMeta(mixTarget, [
    {
      op: 'import_docx_blocks',
      at: 'p:0',
      position: 'after',
      sourceDocx: mixSrcDocx,
      sourceRange: { from: 'p:0', to: 'p:0' },
      copySeal: { name: '_Seal_C_mix', id: 2 },
    },
    {
      op: 'insert_rows',
      at: 't:0/r:0',
      mode: 'after',
      rows: [['AddedRow']],
    },
  ]);
  const mixParts = await validatePackageStructure(mixRes.bytes);
  const mixXml = dec.decode(mixParts.get('word/document.xml')!);
  const startIds = xmlElements(mixXml)
    .filter((el) => el.name === 'w:bookmarkStart')
    .map((el) => /\bw:id=["'](\d+)["']/.exec(mixXml.slice(el.start, el.openEnd))?.[1]);
  assert.equal(startIds.length, 4);
  assert.equal(new Set(startIds).size, startIds.length);

  // R2 P2 #5: missing non-zero numId fails closed, explicit numId=0 succeeds and stays 0
  const missingNumDocx = await buildRichSourceDocx({
    numberingXml:
      '<w:numbering xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">' +
      '<w:abstractNum w:abstractNumId="1"><w:lvl w:ilvl="0"><w:numFmt w:val="decimal"/></w:lvl></w:abstractNum>' +
      '<w:num w:numId="1"><w:abstractNumId w:val="1"/></w:num>' +
      '</w:numbering>',
    bodyXml: '<w:p><w:pPr><w:numPr><w:ilvl w:val="0"/><w:numId w:val="99"/></w:numPr></w:pPr><w:r><w:t>BadNum</w:t></w:r></w:p>',
  });
  await assert.rejects(
    () =>
      importDocxBlocks({
        targetParts: new Map(targetBmParts),
        targetDocumentXml: targetBmXml,
        at: 'p:0',
        position: 'after',
        sourceDocx: missingNumDocx,
        sourceRange: { from: 'p:0', to: 'p:0' },
      }),
    /w:numId="99"|缺失/,
  );

  const zeroNumDocx = await buildRichSourceDocx({
    bodyXml: '<w:p><w:pPr><w:numPr><w:numId w:val="0"/></w:numPr></w:pPr><w:r><w:t>CancelNum</w:t></w:r></w:p>',
  });
  const zeroRes = await importDocxBlocks({
    targetParts: new Map(targetBmParts),
    targetDocumentXml: targetBmXml,
    at: 'p:0',
    position: 'after',
    sourceDocx: zeroNumDocx,
    sourceRange: { from: 'p:0', to: 'p:0' },
  });
  assert.match(zeroRes.compiledXml, /<w:numId w:val="0"\/>/);
});

test('slice3 regression R3 P2 #1 & #2: STYLEREF dependency closure & rewrite and missing source style ref stripping', async () => {
  const targetStyle =
    '<w:style w:type="paragraph" w:styleId="MyHeading">' +
    '<w:name w:val="My Heading"/>' +
    '<w:pPr><w:outlineLvl w:val="0"/></w:pPr>' +
    '</w:style>';
  const targetDoc = await buildMinimalTargetDocx(
    '<w:p><w:pPr><w:pStyle w:val="MyHeading"/></w:pPr><w:r><w:t>TARGET heading</w:t></w:r></w:p>',
    `<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">${targetStyle}</w:styles>`,
  );

  // R3 P2 #1: STYLEREF "My Heading" pulls MyHeading into style closure (even without direct block usage) and rewrites field arg
  const styleRefSource = await buildRichSourceDocx({
    stylesXml: `<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">${targetStyle}</w:styles>`,
    bodyXml:
      '<w:p><w:r><w:t>Body with STYLEREF</w:t></w:r>' +
      '<w:fldSimple w:instr=" STYLEREF &quot;My Heading&quot; "><w:r><w:t>Hdr</w:t></w:r></w:fldSimple></w:p>',
  });
  const srRes = await editTextDocumentWithMeta(targetDoc, [
    {
      op: 'import_docx_blocks',
      at: 'p:0',
      position: 'after',
      sourceDocx: styleRefSource,
      sourceRange: { from: 'p:0', to: 'p:0' },
    },
  ]);
  const srParts = await validatePackageStructure(srRes.bytes);
  const srDocXml = dec.decode(srParts.get('word/document.xml')!);
  const srStylesXml = dec.decode(srParts.get('word/styles.xml')!);
  const srPrefix = `SealCopy_${sha256Hex(styleRefSource).slice(0, 8)}_`;
  assert.match(srStylesXml, new RegExp(`w:styleId="${srPrefix}MyHeading"[\\s\\S]*?<w:name w:val="${srPrefix}My Heading"/>`));
  assert.match(srDocXml, new RegExp(`w:instr=" STYLEREF &quot;${srPrefix}My Heading&quot; "`));

  // Undefined or numeric STYLEREF rejects fail-closed
  const targetParts = await validatePackageStructure(targetDoc);
  const targetDocXml = dec.decode(targetParts.get('word/document.xml')!);
  for (const badInstr of [' STYLEREF &quot;UndefinedStyle&quot; ', ' STYLEREF 1 ']) {
    const badStyleRefDocx = await buildRichSourceDocx({
      bodyXml: `<w:p><w:fldSimple w:instr="${badInstr}"><w:r><w:t>x</w:t></w:r></w:fldSimple></w:p>`,
    });
    await assert.rejects(
      () =>
        importDocxBlocks({
          targetParts: new Map(targetParts),
          targetDocumentXml: targetDocXml,
          at: 'p:0',
          position: 'after',
          sourceDocx: badStyleRefDocx,
          sourceRange: { from: 'p:0', to: 'p:0' },
        }),
      /STYLEREF/,
    );
  }

  // R3 P2 #2: Source explicit pStyle missing from source styles.xml must be stripped so Target's same-named heading style does not hijack it
  const missingStyleSource = await buildRichSourceDocx({
    bodyXml: '<w:p><w:pPr><w:pStyle w:val="MyHeading"/></w:pPr><w:r><w:t>BodyNotHeading</w:t></w:r></w:p>',
  });
  const msRes = await editTextDocumentWithMeta(targetDoc, [
    {
      op: 'import_docx_blocks',
      at: 'p:0',
      position: 'after',
      sourceDocx: missingStyleSource,
      sourceRange: { from: 'p:0', to: 'p:0' },
    },
  ]);
  const msParts = await validatePackageStructure(msRes.bytes);
  const msDocXml = dec.decode(msParts.get('word/document.xml')!);
  const msStylesXml = dec.decode(msParts.get('word/styles.xml')!);
  const pMatches = [...msDocXml.matchAll(/<w:p\b[\s\S]*?<\/w:p>/g)].map(m => m[0]);
  const importedPara = pMatches.find(p => p.includes('BodyNotHeading'))!;
  assert.ok(importedPara);
  assert.doesNotMatch(importedPara, /<w:pStyle\b/);
  const secHeadings = outline(msDocXml, msStylesXml).map(s => s.title);
  assert.deepEqual(secHeadings, ['TARGET heading']);
});
