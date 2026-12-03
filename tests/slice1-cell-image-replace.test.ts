import { test } from 'node:test';
import assert from 'node:assert/strict';
import fs from 'node:fs/promises';
import path from 'node:path';
import { randomUUID } from 'node:crypto';
import sharp from 'sharp';
import { editTextDocument } from '../src/core/docx/text-document.js';
import { compareDocuments } from '../src/core/docx/package-compare.js';
import { validatePackageStructure } from '../src/core/docx/package-structure.js';
import { bodyViewNodes } from '../src/core/docx/document-view.js';
import { resolveAddress } from '../src/core/docx/addresses.js';
import { sealRanges } from '../src/core/docx/seal-ranges.js';
import { editableText } from '../src/core/docx/visible-surgery.js';
import { finalizeDocument } from '../src/core/docx/finalize-document.js';
import { auditImageLayout } from '../src/core/docx/layout.js';
import { sha256Hex, writeZip } from '../src/core/docx/zip.js';
import { xmlElements } from '../src/core/docx/xml.js';
import { KnowledgeBase } from '../src/core/kb/index.js';
import { NodeHostPort } from '../src/shells/node-host.js';
import { runProject } from '../src/shells/cli/project-v2.js';
import { SEAL_BID_SKILL } from '../src/shells/dsh/seal-bid-skill.js';

const encode = (value: string) => new TextEncoder().encode(value);
const decode = (bytes: Uint8Array) => new TextDecoder('utf-8', { fatal: true }).decode(bytes);

async function makeDocx(bodyXml: string): Promise<Uint8Array> {
  return writeZip(new Map([
    [
      '[Content_Types].xml',
      encode('<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="xml" ContentType="application/xml"/></Types>'),
    ],
    [
      'word/document.xml',
      encode(`<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body>${bodyXml}<w:sectPr/></w:body></w:document>`),
    ],
  ]));
}

test('slice1: replaceText embeds centered images inside two-column placeholder cells without formatChanged or objectLost', async t => {
  const home = path.resolve('.tmp', `slice1-twocol-${randomUUID()}`);
  const projectRoot = path.join(home, 'project');
  await fs.mkdir(home, { recursive: true });
  const prev = process.env.SEAL_HOME;
  process.env.SEAL_HOME = home;
  t.after(async () => {
    if (prev === undefined) delete process.env.SEAL_HOME;
    else process.env.SEAL_HOME = prev;
    await fs.rm(home, { recursive: true, force: true });
  });

  const widePng = await sharp({ create: { width: 1200, height: 800, channels: 3, background: '#1f6feb' } }).png().toBuffer();
  const reversePng = await sharp({ create: { width: 1200, height: 800, channels: 3, background: '#2ea043' } }).png().toBuffer();
  const doc = await makeDocx(
    '<w:p><w:r><w:t>证件汇总</w:t></w:r></w:p>' +
    '<w:tbl>' +
      '<w:tblGrid><w:gridCol w:w="4000"/><w:gridCol w:w="4000"/></w:tblGrid>' +
      '<w:tr>' +
        '<w:tc><w:tcPr><w:tcW w:w="4000" w:type="dxa"/></w:tcPr><w:p><w:r><w:t>（此处附证件正面复印件）</w:t></w:r></w:p></w:tc>' +
        '<w:tc><w:tcPr><w:tcW w:w="4000" w:type="dxa"/></w:tcPr><w:p><w:r><w:t>（此处附证件反面复印件）</w:t></w:r></w:p></w:tc>' +
      '</w:tr>' +
    '</w:tbl>',
  );
  const tenderPath = path.join(home, 'tender.docx');
  await fs.writeFile(tenderPath, doc);

  const host = new NodeHostPort();
  await runProject(host, ['init', '--root', projectRoot, '--name', '单元格替图测试', '--deadline', '2027-06-30', '--tender', tenderPath]);
  await runProject(host, ['extract', '--project', projectRoot, '--tender', 'tender/1.docx', '--draft', 'main', '--ranges', JSON.stringify([{ from: 'p:0', to: 't:0' }])]);
  await fs.writeFile(path.join(projectRoot, 'materials', 'front.png'), widePng);
  await fs.writeFile(path.join(projectRoot, 'materials', 'back.png'), reversePng);

  const editRes = await runProject(host, [
    'edit',
    '--project', projectRoot,
    '--draft', 'main',
    '--ops', JSON.stringify([
      { op: 'insert_image', at: 't:0/r:0/c:0', image: 'materials/front.png', replaceText: '（此处附证件正面复印件）', alignment: 'center' },
      { op: 'insert_image', at: 't:0/r:0/c:1', image: 'materials/back.png', replaceText: '（此处附证件反面复印件）', alignment: 'center' },
    ]),
  ]) as { committed?: boolean; results: Array<{ status: string; views: Array<{ address: string }> }> };
  assert.notEqual(editRes.committed, false);
  assert.deepEqual(editRes.results.map(item => item.status), ['applied', 'applied']);

  const draftBytes = new Uint8Array(await fs.readFile(path.join(projectRoot, 'draft', 'main.docx')));
  const baseBytes = new Uint8Array(await fs.readFile(path.join(projectRoot, 'draft', 'main.base.docx')));
  const parts = await validatePackageStructure(draftBytes);
  const xml = decode(parts.get('word/document.xml')!);

  for (const cellAddr of ['t:0/r:0/c:0', 't:0/r:0/c:1']) {
    const cellXml = resolveAddress(xml, cellAddr).xml;
    assert.equal(editableText(cellXml), '');
    assert.match(cellXml, /<w:drawing\b/);
    assert.match(cellXml, /<w:jc w:val="center"\/>/);
  }
  assert.deepEqual(auditImageLayout(xml), []);

  const report = await runProject(host, ['check', '--project', projectRoot, '--draft', 'main']) as { counts: Record<string, number> };
  assert.equal(report.counts.C01, 0);
  assert.equal(report.counts.C07, 0);
  assert.equal(report.counts.C16, 0);

  const diffs = await compareDocuments(baseBytes, draftBytes);
  const modified = diffs.filter(item => item.kind === 'modified');
  assert.equal(modified.length, 2);
  assert.ok(modified.every(item => item.subtype === 'bracketText'));
  assert.equal(diffs.filter(item => item.kind === 'formatChanged').length, 0);
  assert.equal(diffs.filter(item => item.kind === 'objectLost').length, 0);

  const finalized = await finalizeDocument(
    draftBytes,
    baseBytes,
    { draftSha256: sha256Hex(draftBytes), baseSha256: sha256Hex(baseBytes), marks: [] },
    host,
  );
  const finalizedXml = decode((await validatePackageStructure(finalized)).get('word/document.xml')!);
  for (const cellAddr of ['t:0/r:0/c:0', 't:0/r:0/c:1']) {
    const cellXml = resolveAddress(finalizedXml, cellAddr).xml;
    assert.match(cellXml, /<w:drawing\b/);
    assert.match(cellXml, /<w:jc w:val="center"\/>/);
  }
});

test('slice1: unverified KB image and local pending image in multi-paragraph cell isolate pending scope & clear on finalize', async t => {
  const home = path.resolve('.tmp', `slice1-kb-pending-${randomUUID()}`);
  const projectRoot = path.join(home, 'project');
  await fs.mkdir(home, { recursive: true });
  const prev = process.env.SEAL_HOME;
  process.env.SEAL_HOME = home;
  t.after(async () => {
    if (prev === undefined) delete process.env.SEAL_HOME;
    else process.env.SEAL_HOME = prev;
    await fs.rm(home, { recursive: true, force: true });
  });

  const host = new NodeHostPort();
  const kb = new KnowledgeBase(host, path.join(home, 'vaults'));
  const vault = await kb.createVault({ vaultId: 'slice1-vault', name: '测试资料库' });
  await kb.save(vault.vaultId, { action: 'update', kind: 'subject', fields: { legalName: '测试企业' } });
  const unverifiedRec = await kb.save(vault.vaultId, {
    action: 'create',
    kind: 'record',
    fields: { type: '营业执照', title: '未核实证照', holder: '测试企业', validUntil: '长期' },
    body: '',
  });
  const imgBytes = await sharp({ create: { width: 900, height: 600, channels: 3, background: '#8250df' } }).png().toBuffer();
  await kb.save(vault.vaultId, {
    action: 'attach_file',
    kind: 'record',
    id: unverifiedRec.id!,
    file: { fileName: 'license.png', bytes: new Uint8Array(imgBytes) },
  });
  const savedRec = await kb.get(vault.vaultId, 'record', unverifiedRec.id!);
  const kbRef = `kb:${unverifiedRec.id!}/${(savedRec.fields.files as string[])[0]}`;

  const doc = await makeDocx(
    '<w:tbl>' +
      '<w:tblGrid><w:gridCol w:w="4000"/><w:gridCol w:w="4000"/></w:tblGrid>' +
      '<w:tr>' +
        '<w:tc><w:tcPr><w:tcW w:w="4000" w:type="dxa"/></w:tcPr><w:p><w:r><w:t>（此处附营业执照）</w:t></w:r></w:p></w:tc>' +
        '<w:tc><w:tcPr><w:tcW w:w="4000" w:type="dxa"/></w:tcPr>' +
          '<w:p><w:r><w:t>说明文字保持不变</w:t></w:r></w:p>' +
          '<w:p><w:r><w:t>（此处附待定扫描件）</w:t></w:r></w:p>' +
        '</w:tc>' +
      '</w:tr>' +
    '</w:tbl>',
  );
  const tenderPath = path.join(home, 'tender.docx');
  await fs.writeFile(tenderPath, doc);
  await runProject(host, ['init', '--root', projectRoot, '--name', 'KB待核图测试', '--deadline', '2027-06-30', '--vault', vault.vaultId, '--tender', tenderPath]);
  await runProject(host, ['extract', '--project', projectRoot, '--tender', 'tender/1.docx', '--draft', 'main', '--ranges', JSON.stringify([{ from: 't:0', to: 't:0' }])]);
  await fs.writeFile(path.join(projectRoot, 'materials', 'local.png'), imgBytes);

  await runProject(host, [
    'edit',
    '--project', projectRoot,
    '--draft', 'main',
    '--ops', JSON.stringify([
      { op: 'insert_image', at: 't:0/r:0/c:0', image: kbRef, replaceText: '（此处附营业执照）', alignment: 'center' },
      { op: 'insert_image', at: 't:0/r:0/c:1', image: 'materials/local.png', replaceText: '（此处附待定扫描件）', alignment: 'center', pending: { category: '待核对', note: '人工确认图' } },
    ]),
  ]);

  const draftBytes = new Uint8Array(await fs.readFile(path.join(projectRoot, 'draft', 'main.docx')));
  const xml = decode((await validatePackageStructure(draftBytes)).get('word/document.xml')!);

  for (const addr of ['t:0/r:0/c:0', 't:0/r:0/c:1']) {
    const cellXml = resolveAddress(xml, addr).xml;
    const cellEls = xmlElements(cellXml);
    const tcRoot = cellEls.findIndex(el => el.parent === null && el.name === 'w:tc');
    const directBlocks = cellEls.filter(el => el.parent === tcRoot && ['w:p', 'w:tbl'].includes(el.name));
    assert.equal(directBlocks.at(-1)?.name, 'w:p', `${addr} must end with w:p after clean pending image`);
    assert.match(cellXml, /<w:drawing\b/);
    assert.doesNotMatch(cellXml, /（图片待核对/);
    assert.match(cellXml, /<w:jc w:val="center"\/>/);
  }
  assert.match(editableText(resolveAddress(xml, 't:0/r:0/c:1').xml), /说明文字保持不变/);

  const ranges = sealRanges(xml);
  assert.equal(ranges.length, 2);
  assert.ok(ranges.every(range => !range.text.includes('说明文字保持不变')));
  assert.ok(ranges.every(range => range.text === '' && /<w:drawing\b/.test(xml.slice(range.startXml, range.endXml))));

  const report = await runProject(host, ['check', '--project', projectRoot, '--draft', 'main']) as { counts: Record<string, number> };
  assert.equal(report.counts.C10, 0);
  assert.equal(report.counts.C16, 0);

  const baseBytes = new Uint8Array(await fs.readFile(path.join(projectRoot, 'draft', 'main.base.docx')));
  const ledgerPath = path.join(projectRoot, 'ledger.json');
  const ledger = JSON.parse(await fs.readFile(ledgerPath, 'utf8')) as {
    pending: Array<{ id: string; originalHighlights: Array<string | null> }>;
  };
  const finalized = await finalizeDocument(
    draftBytes,
    baseBytes,
    {
      draftSha256: sha256Hex(draftBytes),
      baseSha256: sha256Hex(baseBytes),
      marks: ledger.pending.map(item => ({
        id: item.id,
        state: 'confirmed' as const,
        originalHighlights: item.originalHighlights,
      })),
    },
    host,
  );
  const finalXml = decode((await validatePackageStructure(finalized)).get('word/document.xml')!);
  assert.doesNotMatch(finalXml, /w:highlight/);
  assert.equal(sealRanges(finalXml).length, 0);
  assert.match(resolveAddress(finalXml, 't:0/r:0/c:0').xml, /<w:drawing\b/);
  assert.match(resolveAddress(finalXml, 't:0/r:0/c:1').xml, /<w:drawing\b/);
});

test('slice1: multi-paragraph cell preserves siblings, existing image, and nested table order without merging tables', async () => {
  const existingImg = await sharp({ create: { width: 100, height: 100, channels: 3, background: '#cf222e' } }).png().toBuffer();
  const newImg = await sharp({ create: { width: 400, height: 200, channels: 3, background: '#0969da' } }).png().toBuffer();

  const seed = await makeDocx(
    '<w:tbl>' +
      '<w:tblGrid><w:gridCol w:w="7000"/></w:tblGrid>' +
      '<w:tr><w:tc><w:tcPr><w:tcW w:w="7000" w:type="dxa"/></w:tcPr>' +
        '<w:p><w:r><w:t>第一段保留 （待插图） 末尾保留</w:t></w:r></w:p>' +
        '<w:tbl><w:tblGrid><w:gridCol w:w="3000"/></w:tblGrid><w:tr><w:tc><w:tcPr><w:tcW w:w="3000" w:type="dxa"/></w:tcPr><w:p><w:r><w:t>嵌套表格内容</w:t></w:r></w:p></w:tc></w:tr></w:tbl>' +
        '<w:p><w:r><w:t>第三段既有文字</w:t></w:r></w:p>' +
      '</w:tc></w:tr>' +
    '</w:tbl>',
  );
  const withSiblingImg = await editTextDocument(seed, [
    { op: 'insert_image', at: 't:0/r:0/c:0/p:1', image: existingImg },
  ]);

  // Verify nested labeled image before nested table terminates with spacer paragraph so adjacent w:tbl do not merge.
  const out = await editTextDocument(withSiblingImg, [
    {
      op: 'insert_image',
      at: 't:0/r:0/c:0',
      image: newImg,
      replaceText: '（待插图）',
      alignment: 'center',
      imageLabel: '（图片待核对）',
      pending: true,
    },
  ]);

  const xml = decode((await validatePackageStructure(out)).get('word/document.xml')!);
  const cellNodes = bodyViewNodes(xml)[0].children[0].children[0].children;
  // Expected order inside c:0:
  // 0: p ("第一段保留  末尾保留")
  // 1: table (captionedCellImage wrapper)
  // 2: p (emptyCellParagraph separating captionedCellImage from original nested table!)
  // 3: table (original nested table with "嵌套表格内容")
  // 4: p ("第三段既有文字")
  // 5: p (sibling existing image inserted earlier)
  assert.equal(cellNodes[0].kind, 'paragraph');
  assert.equal(editableText(cellNodes[0].xml), '第一段保留  末尾保留');
  assert.equal(cellNodes[1].kind, 'table');
  assert.match(cellNodes[1].xml, /<w:drawing\b/);
  assert.match(cellNodes[1].xml, /<w:jc w:val="center"\/>/);
  assert.equal(cellNodes[2].kind, 'paragraph');
  assert.equal(cellNodes[3].kind, 'table');
  assert.match(editableText(cellNodes[3].xml), /嵌套表格内容/);
  assert.equal(cellNodes[4].kind, 'paragraph');
  assert.equal(editableText(cellNodes[4].xml), '第三段既有文字');
  assert.equal(cellNodes[5].kind, 'paragraph');
  assert.match(cellNodes[5].xml, /<w:drawing\b/);

  const diffs = await compareDocuments(withSiblingImg, out);
  assert.equal(diffs.filter(item => item.kind === 'objectLost').length, 0);
});

test('slice1: full-body paragraph replaceText with pending resolves inserted node cleanly via applyBidEdits', async t => {
  const home = path.resolve('.tmp', `slice1-body-${randomUUID()}`);
  const projectRoot = path.join(home, 'project');
  await fs.mkdir(home, { recursive: true });
  const prev = process.env.SEAL_HOME;
  process.env.SEAL_HOME = home;
  t.after(async () => {
    if (prev === undefined) delete process.env.SEAL_HOME;
    else process.env.SEAL_HOME = prev;
    await fs.rm(home, { recursive: true, force: true });
  });

  const img = await sharp({ create: { width: 600, height: 400, channels: 3, background: '#1a7f37' } }).png().toBuffer();
  const doc = await makeDocx(
    '<w:p><w:r><w:t>标题</w:t></w:r></w:p>' +
    '<w:p><w:r><w:t>（此处附证明图片待核对）</w:t></w:r></w:p>',
  );
  const tenderPath = path.join(home, 'tender.docx');
  await fs.writeFile(tenderPath, doc);

  const host = new NodeHostPort();
  await runProject(host, ['init', '--root', projectRoot, '--name', '正文段落替图', '--deadline', '2027-06-30', '--tender', tenderPath]);
  await runProject(host, ['extract', '--project', projectRoot, '--tender', 'tender/1.docx', '--draft', 'main', '--ranges', JSON.stringify([{ from: 'p:0', to: 'p:1' }])]);
  await fs.writeFile(path.join(projectRoot, 'materials', 'cert.png'), img);

  const res = await runProject(host, [
    'edit',
    '--project', projectRoot,
    '--draft', 'main',
    '--ops', JSON.stringify([
      {
        op: 'insert_image',
        at: 'p:1',
        image: 'materials/cert.png',
        replaceText: '（此处附证明图片待核对）',
        alignment: 'center',
        pending: { category: '待核对', note: '待确认图像' },
      },
    ]),
  ]) as {
    committed?: boolean;
    results: Array<{ status: string; views: Array<{ address: string; text: string }> }>;
    pending: Array<{ category: string; id: string }>;
  };

  assert.notEqual(res.committed, false);
  assert.equal(res.results[0].status, 'applied');
  assert.deepEqual(res.results[0].views.map(v => v.address), ['p:2']);
  assert.equal(res.pending.length, 1);

  const draftBytes = new Uint8Array(await fs.readFile(path.join(projectRoot, 'draft', 'main.docx')));
  const baseBytes = new Uint8Array(await fs.readFile(path.join(projectRoot, 'draft', 'main.base.docx')));
  const xml = decode((await validatePackageStructure(draftBytes)).get('word/document.xml')!);
  assert.equal(editableText(resolveAddress(xml, 'p:1').xml), '');
  assert.match(resolveAddress(xml, 'p:2').xml, /<w:jc w:val="center"\/>/);
  assert.match(resolveAddress(xml, 'p:2').xml, /<w:drawing\b/);

  const diffs = await compareDocuments(baseBytes, draftBytes);
  assert.equal(diffs.filter(item => item.kind === 'formatChanged').length, 0);
  assert.ok(diffs.some(item => item.kind === 'modified' && item.subtype === 'bracketText' && item.address === 'p:1'));
});

test('slice1: atomic fail-closed rejections preserve original bytes across invalid replaceText / Seal / alignment cases', async t => {
  const img = await sharp({ create: { width: 120, height: 80, channels: 3, background: '#555555' } }).png().toBuffer();

  const assertRejectedNoMutation = async (doc: Uint8Array, edit: Parameters<typeof editTextDocument>[1][number], messageRe: RegExp) => {
    const before = doc.slice();
    await assert.rejects(editTextDocument(doc, [edit]), error => {
      assert.match((error as Error).message, messageRe);
      return true;
    });
    assert.deepEqual(doc, before);
  };

  // 1) Cell with text & omitted replaceText
  const cellTextDoc = await makeDocx(
    '<w:tbl><w:tblGrid><w:gridCol w:w="4000"/></w:tblGrid><w:tr><w:tc><w:p><w:r><w:t>已有文字</w:t></w:r></w:p></w:tc></w:tr></w:tbl>',
  );
  await assertRejectedNoMutation(cellTextDoc, { op: 'insert_image', at: 't:0/r:0/c:0', image: img }, /replaceText/);

  // 2) Not found, spanning paragraphs, nested table only
  const multiParaNestedDoc = await makeDocx(
    '<w:tbl><w:tblGrid><w:gridCol w:w="5000"/></w:tblGrid><w:tr><w:tc>' +
      '<w:p><w:r><w:t>第一段</w:t></w:r></w:p>' +
      '<w:p><w:r><w:t>第二段</w:t></w:r></w:p>' +
      '<w:tbl><w:tr><w:tc><w:p><w:r><w:t>仅在嵌套表</w:t></w:r></w:p></w:tc></w:tr></w:tbl>' +
    '</w:tc></w:tr></w:tbl>',
  );
  await assertRejectedNoMutation(multiParaNestedDoc, { op: 'insert_image', at: 't:0/r:0/c:0', image: img, replaceText: '不存在' }, /不存在/);
  await assertRejectedNoMutation(multiParaNestedDoc, { op: 'insert_image', at: 't:0/r:0/c:0', image: img, replaceText: '第一段\n第二段' }, /不存在|跨段落/);
  await assertRejectedNoMutation(multiParaNestedDoc, { op: 'insert_image', at: 't:0/r:0/c:0', image: img, replaceText: '仅在嵌套表' }, /不存在|嵌套表/);

  // 3) Duplicated across 2 paragraphs & duplicated within same paragraph
  const dupCellDoc = await makeDocx(
    '<w:tbl><w:tblGrid><w:gridCol w:w="5000"/></w:tblGrid><w:tr><w:tc>' +
      '<w:p><w:r><w:t>附图占位</w:t></w:r></w:p>' +
      '<w:p><w:r><w:t>附图占位</w:t></w:r></w:p>' +
      '<w:p><w:r><w:t>重复 重复</w:t></w:r></w:p>' +
    '</w:tc></w:tr></w:tbl>',
  );
  await assertRejectedNoMutation(dupCellDoc, { op: 'insert_image', at: 't:0/r:0/c:0', image: img, replaceText: '附图占位' }, /不唯一/);
  await assertRejectedNoMutation(dupCellDoc, { op: 'insert_image', at: 't:0/r:0/c:0', image: img, replaceText: '重复' }, /不唯一/);

  // 4) Interleaved <w:drawing>, <w:fldChar> begin..end, and <w:fldSimple>
  const interleavedDrawingDoc = await makeDocx(
    '<w:p><w:r><w:t>前</w:t></w:r><w:r><w:drawing><wp:inline xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"><wp:extent cx="100" cy="100"/><wp:docPr id="1" name="x"/></wp:inline></w:drawing></w:r><w:r><w:t>后</w:t></w:r></w:p>',
  );
  await assertRejectedNoMutation(interleavedDrawingDoc, { op: 'insert_image', at: 'p:0', image: img, replaceText: '前后' }, /交错/);

  const fieldCharDoc = await makeDocx(
    '<w:p><w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText>PAGE</w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r><w:r><w:t>1</w:t></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r></w:p>',
  );
  await assertRejectedNoMutation(fieldCharDoc, { op: 'insert_image', at: 'p:0', image: img, replaceText: '1' }, /域内部/);

  // P2 regression: same-run complex field (<w:fldChar> + result <w:t> in the same <w:r>) must also reject
  const sameRunFieldDoc = await makeDocx(
    '<w:p><w:r><w:fldChar w:fldCharType="begin"/><w:instrText>PAGE</w:instrText><w:fldChar w:fldCharType="separate"/><w:t>9</w:t><w:fldChar w:fldCharType="end"/></w:r></w:p>',
  );
  await assertRejectedNoMutation(sameRunFieldDoc, { op: 'insert_image', at: 'p:0', image: img, replaceText: '9' }, /域内部/);

  const fldSimpleDoc = await makeDocx(
    '<w:p><w:fldSimple w:instr="PAGE"><w:r><w:t>2</w:t></w:r></w:fldSimple></w:p>',
  );
  await assertRejectedNoMutation(fldSimpleDoc, { op: 'insert_image', at: 'p:0', image: img, replaceText: '2' }, /域内部/);

  // P1 regression: cross-paragraph _Seal_P_ where replaceText is outside range, but post-block insertion boundary is inside range
  const crossParaSealDoc = await makeDocx(
    '<w:p><w:r><w:t>前缀占位</w:t></w:r><w:bookmarkStart w:id="3" w:name="_Seal_P_span1"/><w:r><w:rPr><w:highlight w:val="yellow"/></w:rPr><w:t>跨段开始</w:t></w:r></w:p>' +
    '<w:p><w:r><w:rPr><w:highlight w:val="yellow"/></w:rPr><w:t>跨段结束</w:t></w:r><w:bookmarkEnd w:id="3"/></w:p>',
  );
  await assertRejectedNoMutation(crossParaSealDoc, { op: 'insert_image', at: 'p:0', image: img, replaceText: '前缀占位' }, /Seal 范围内部/);
  await assertRejectedNoMutation(crossParaSealDoc, { op: 'insert_image', at: 'p:0', image: img }, /Seal 范围内部/);

  // Cell variant: cross-paragraph _Seal_P_ inside cell where replaceText matches outside prefix in p:0, but post-p:0 splice boundary sits inside _Seal_P_
  const crossCellSealDoc = await makeDocx(
    '<w:tbl><w:tblGrid><w:gridCol w:w="5000"/></w:tblGrid><w:tr><w:tc>' +
      '<w:p><w:r><w:t>格内前缀</w:t></w:r><w:bookmarkStart w:id="4" w:name="_Seal_P_cspan1"/><w:r><w:rPr><w:highlight w:val="yellow"/></w:rPr><w:t>格段一</w:t></w:r></w:p>' +
      '<w:p><w:r><w:rPr><w:highlight w:val="yellow"/></w:rPr><w:t>格段二</w:t></w:r><w:bookmarkEnd w:id="4"/></w:p>' +
    '</w:tc></w:tr></w:tbl>',
  );
  await assertRejectedNoMutation(crossCellSealDoc, { op: 'insert_image', at: 't:0/r:0/c:0', image: img, replaceText: '格内前缀' }, /Seal 范围内部/);
  await assertRejectedNoMutation(crossCellSealDoc, { op: 'insert_image', at: 't:0/r:0/c:0/p:0', image: img }, /Seal 范围内部/);

  // 5) Touching _Seal_P_ and _Seal_F_ ranges
  const sealPDoc = await makeDocx(
    '<w:p><w:bookmarkStart w:id="1" w:name="_Seal_P_item1"/><w:r><w:rPr><w:highlight w:val="yellow"/></w:rPr><w:t>待定文字</w:t></w:r><w:bookmarkEnd w:id="1"/></w:p>',
  );
  await assertRejectedNoMutation(sealPDoc, { op: 'insert_image', at: 'p:0', image: img, replaceText: '待定文字' }, /Seal 范围/);

  const sealFDoc = await makeDocx(
    '<w:p><w:bookmarkStart w:id="2" w:name="_Seal_F_fact1"/><w:r><w:t>事实文字</w:t></w:r><w:bookmarkEnd w:id="2"/></w:p>',
  );
  await assertRejectedNoMutation(sealFDoc, { op: 'insert_image', at: 'p:0', image: img, replaceText: '事实文字' }, /Seal 范围/);

  // 6) Invalid alignment & replaceText on table address & applyBidEdits CLI rejection
  await assertRejectedNoMutation(
    dupCellDoc,
    { op: 'insert_image', at: 't:0', image: img, replaceText: '附图占位' },
    /段落或单元格/,
  );
  await assertRejectedNoMutation(
    await makeDocx('<w:p><w:r><w:t>占位</w:t></w:r></w:p>'),
    { op: 'insert_image', at: 'p:0', image: img, alignment: 'justify' as unknown as 'center' },
    /left、center 或 right/,
  );

  const home = path.resolve('.tmp', `slice1-atomic-${randomUUID()}`);
  const projectRoot = path.join(home, 'project');
  await fs.mkdir(home, { recursive: true });
  const prev = process.env.SEAL_HOME;
  process.env.SEAL_HOME = home;
  t.after(async () => {
    if (prev === undefined) delete process.env.SEAL_HOME;
    else process.env.SEAL_HOME = prev;
    await fs.rm(home, { recursive: true, force: true });
  });
  const tenderPath = path.join(home, 'tender.docx');
  await fs.writeFile(tenderPath, await makeDocx('<w:tbl><w:tblGrid><w:gridCol w:w="4000"/></w:tblGrid><w:tr><w:tc><w:p><w:r><w:t>格内占位</w:t></w:r></w:p></w:tc></w:tr></w:tbl>'));
  const host = new NodeHostPort();
  await runProject(host, ['init', '--root', projectRoot, '--name', '原子回滚', '--deadline', '2027-06-30', '--tender', tenderPath]);
  await runProject(host, ['extract', '--project', projectRoot, '--tender', 'tender/1.docx', '--draft', 'main', '--ranges', JSON.stringify([{ from: 't:0', to: 't:0' }])]);
  await fs.writeFile(path.join(projectRoot, 'materials', 'ok.png'), img);
  const beforeDraft = await fs.readFile(path.join(projectRoot, 'draft', 'main.docx'));
  await assert.rejects(
    runProject(host, [
      'edit',
      '--project', projectRoot,
      '--draft', 'main',
      '--ops', JSON.stringify([{ op: 'insert_image', at: 't:0/r:0/c:0', image: 'materials/ok.png', replaceText: '不存在的占位' }]),
    ]),
    /不存在/,
  );
  assert.deepEqual(await fs.readFile(path.join(projectRoot, 'draft', 'main.docx')), beforeDraft);
});

test('slice1: seal-bid skill documents placeholder cell embedding, example cleanup, and anti-fabrication', () => {
  assert.match(SEAL_BID_SKILL.content, /replaceText/);
  assert.match(SEAL_BID_SKILL.content, /表格填写说明.*填表示例|填表示例/);
  assert.match(SEAL_BID_SKILL.content, /违约金/);
  assert.match(SEAL_BID_SKILL.content, /附扫描件|实际不挂载/);
});
