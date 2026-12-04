import { test } from "node:test";
import assert from "node:assert/strict";
import fs from "node:fs/promises";
import path from "node:path";
import { randomUUID } from "node:crypto";
import sharp from "sharp";
import { applyTextBatch, applyTextBatchWithMeta } from "../src/core/docx/text-batch.js";
import { editTextDocumentWithMeta } from "../src/core/docx/text-document.js";
import { detectBlankHints } from "../src/core/docx/blank-hints.js";
import { viewBlankHints } from "../src/core/docx/document-view.js";
import { readZip, writeZip } from "../src/core/docx/zip.js";
import { extractPlainText } from "../src/core/docx/xml.js";
import { readDocument } from "../src/core/docx/read-document.js";
import { KnowledgeBase } from "../src/core/kb/index.js";
import {
  buildOutlineView,
  filterOutlineRows,
  outlineFilterCounts,
} from "../src/workbench/outline.js";
import { NodeHostPort } from "../src/shells/node-host.js";
import { executeProjectCommand } from "../src/shells/project-service.js";
import { knowledgeBasesRoot } from "../src/shells/knowledge-base-service.js";
import { runProject } from "../src/shells/cli/project-v2.js";

const enc = (value: string) => new TextEncoder().encode(value);
const dec = new TextDecoder("utf-8", { fatal: true });

async function makePng(r: number, g: number, b: number, w = 80, h = 60): Promise<Uint8Array> {
  return new Uint8Array(
    await sharp({
      create: { width: w, height: h, channels: 3, background: { r, g, b } },
    })
      .png()
      .toBuffer(),
  );
}

async function buildDocx(bodyXml: string, stylesExtra = ""): Promise<Uint8Array> {
  return writeZip(
    new Map([
      [
        "[Content_Types].xml",
        enc(
          '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">' +
            '<Default Extension="xml" ContentType="application/xml"/>' +
            '<Default Extension="rels" ContentType="application/vnd.openxmlformats-officedocument.relationships+xml"/>' +
            '<Default Extension="png" ContentType="image/png"/>' +
            '<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>' +
            '<Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/>' +
            "</Types>",
        ),
      ],
      [
        "_rels/.rels",
        enc(
          '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
            '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>' +
            "</Relationships>",
        ),
      ],
      [
        "word/_rels/document.xml.rels",
        enc(
          '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
            '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>' +
            "</Relationships>",
        ),
      ],
      [
        "word/styles.xml",
        enc(
          '<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">' +
            '<w:style w:type="paragraph" w:styleId="Heading1"><w:name w:val="heading 1"/><w:pPr><w:keepNext/><w:outlineLvl w:val="0"/></w:pPr></w:style>' +
            '<w:style w:type="paragraph" w:styleId="Heading2"><w:name w:val="heading 2"/><w:pPr><w:keepNext/><w:outlineLvl w:val="1"/></w:pPr></w:style>' +
            '<w:style w:type="paragraph" w:styleId="Heading3"><w:name w:val="heading 3"/><w:pPr><w:keepNext/><w:outlineLvl w:val="2"/></w:pPr></w:style>' +
            stylesExtra +
            "</w:styles>",
        ),
      ],
      [
        "word/document.xml",
        enc(
          `<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><w:body>${bodyXml}<w:sectPr/></w:body></w:document>`,
        ),
      ],
    ]),
  );
}

async function setupSandbox(t: test.TestContext, prefix: string) {
  const home = path.resolve(".tmp", `${prefix}-${randomUUID()}`);
  await fs.mkdir(home, { recursive: true });
  const prev = process.env.SEAL_HOME;
  process.env.SEAL_HOME = home;
  t.after(async () => {
    if (prev === undefined) delete process.env.SEAL_HOME;
    else process.env.SEAL_HOME = prev;
    await fs.rm(home, { recursive: true, force: true });
  });
  return { home, host: new NodeHostPort() };
}

test("same-anchor ordered multi-insertion supports insert + insert_image before & after, kept-heading break rules, and exact address mapping", async () => {
  const baseXml =
    '<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body>' +
    '<w:p><w:pPr><w:pStyle w:val="Heading2"/></w:pPr><w:r><w:t>三、资质证书</w:t></w:r></w:p>' +
    '<w:p><w:r><w:t>尾部段落</w:t></w:r></w:p>' +
    "<w:sectPr/></w:body></w:document>";

  // 1. Low-level applyTextBatchWithMeta allows before/after mix + replace at same anchor
  const lowRes = applyTextBatchWithMeta(baseXml, [
    { op: "insert", at: "p:0", position: "before", markdown: "前置第一段" },
    { op: "insert", at: "p:0", position: "before", markdown: "前置第二段" },
    { op: "replace", at: "p:0", find: "资质证书", value: "资格证明" },
    { op: "insert", at: "p:0", position: "after", markdown: "后置第一段" },
    { op: "insert", at: "p:0", position: "after", markdown: "后置第二段", pageBreakBefore: true },
  ]);
  assert.equal(
    extractPlainText(lowRes.xml),
    "前置第一段前置第二段三、资格证明后置第一段后置第二段尾部段落",
  );
  assert.deepEqual(lowRes.nonTocInsertedAddresses.get(0), ["p:0"]);
  assert.deepEqual(lowRes.nonTocInsertedAddresses.get(1), ["p:1"]);
  assert.deepEqual(lowRes.nonTocInsertedAddresses.get(3), ["p:3"]);
  assert.deepEqual(lowRes.nonTocInsertedAddresses.get(4), ["p:4"]);

  // Conflicts must still be rejected cleanly
  assert.throws(
    () =>
      applyTextBatch(baseXml, [
        { op: "delete", at: "p:0" },
        { op: "insert", at: "p:0", position: "after", markdown: "冲突" },
      ]),
    /同一编辑区域不能重复/,
  );

  // 2. editTextDocumentWithMeta: 1st op after Heading2 suppresses pageBreakBefore, 2nd op preserves pageBreakBefore
  const img1 = await makePng(200, 10, 10);
  const img2 = await makePng(10, 200, 10);
  const headingDoc = await buildDocx(
    '<w:p><w:pPr><w:pStyle w:val="Heading2"/></w:pPr><w:r><w:t>三、资质证书</w:t></w:r></w:p><w:p><w:r><w:t>后文</w:t></w:r></w:p>',
  );
  const docRes = await editTextDocumentWithMeta(headingDoc, [
    { op: "insert", at: "p:0", position: "after", markdown: "### 证照一", pageBreakBefore: true },
    { op: "insert_image", at: "p:0", image: img1, position: "after" },
    { op: "insert", at: "p:0", position: "after", markdown: "### 证照二", pageBreakBefore: true },
    { op: "insert_image", at: "p:0", image: img2, position: "after" },
  ]);
  const readBack = await readDocument(docRes.bytes, { mode: "blocks", limit: 50 });
  const texts = readBack.items.map((item) => item.text);
  assert.deepEqual(texts, [
    "三、资质证书",
    "证照一",
    "[图片]",
    "证照二",
    "[图片]",
    "后文",
  ]);
  assert.deepEqual(docRes.nonTocInsertedAddresses.get(0), ["p:1"]);
  assert.deepEqual(docRes.nonTocInsertedAddresses.get(1), ["p:2"]);
  assert.deepEqual(docRes.nonTocInsertedAddresses.get(2), ["p:3"]);
  assert.deepEqual(docRes.nonTocInsertedAddresses.get(3), ["p:4"]);
  // Verify pageBreakBefore count: suppressed on "证照一" right after Heading2, preserved on "证照二"
  const pageBreakMatches = docRes.documentXml.match(/<w:pageBreakBefore\/>/g) ?? [];
  assert.equal(pageBreakMatches.length, 1);

  // 3. Multiple insert_image appended into the same empty cell
  const cellDoc = await buildDocx(
    "<w:tbl><w:tr><w:tc><w:p/></w:tc></w:tr></w:tbl>",
  );
  const cellRes = await editTextDocumentWithMeta(cellDoc, [
    { op: "insert_image", at: "t:0/r:0/c:0", image: img1 },
    { op: "insert_image", at: "t:0/r:0/c:0", image: img2 },
  ]);
  const cellRead = await readDocument(cellRes.bytes, { mode: "blocks", limit: 20 });
  assert.equal(
    cellRead.items.filter((item) => item.text.includes("[图片]")).length,
    2,
  );
});

test("project-service supports kbId & images[] multi-page insert_image, position: before, pageBreakBefore, and mark_pending value on empty cell", async (t) => {
  const { home, host } = await setupSandbox(t, "seal-batch-mount");
  const kb = new KnowledgeBase(host, knowledgeBasesRoot());
  const created = await kb.createVault({ vaultId: "batch-vault", name: "测试柜" });
  await kb.save(
    created.vaultId,
    {
      action: "update",
      kind: "subject",
      fields: { legalName: "星辰示范公司" },
    },
    "human",
  );
  const vaultRoot = kb.vaultRoot(created.vaultId);
  const relDir = path.join(vaultRoot, "files", "batch-1");
  await fs.mkdir(relDir, { recursive: true });
  await fs.writeFile(path.join(relDir, "page-1.png"), await makePng(220, 40, 40));
  await fs.writeFile(path.join(relDir, "page-2.png"), await makePng(40, 220, 40));
  await fs.writeFile(path.join(relDir, "scan.pdf"), enc("%PDF-1.4 mock"));

  const auditRecord = await kb.save(created.vaultId, {
    action: "create",
    kind: "record",
    fields: {
      title: "年度审计报告",
      type: "财务报告",
      holder: "星辰示范公司",
      validUntil: "2099-12-31",
      files: ["files/batch-1/page-1.png", "files/batch-1/page-2.png", "files/batch-1/scan.pdf"],
    },
  });
  await kb.verify(created.vaultId, "record", auditRecord.id);
  const emptyRecord = await kb.save(created.vaultId, {
    action: "create",
    kind: "record",
    fields: {
      title: "无图记录",
      type: "其他",
      holder: "星辰示范公司",
      files: ["files/batch-1/scan.pdf"],
    },
  });

  const projectRoot = path.join(home, "proj");
  const tenderPath = path.join(home, "tender.docx");
  await fs.writeFile(
    tenderPath,
    await buildDocx(
      '<w:p><w:pPr><w:pStyle w:val="Heading2"/></w:pPr><w:r><w:t>3.8 财务审计证明</w:t></w:r></w:p>' +
        "<w:tbl><w:tr><w:tc><w:p><w:r><w:t>负责人姓名</w:t></w:r></w:p></w:tc><w:tc><w:p/></w:tc></w:tr></w:tbl>" +
        "<w:p><w:r><w:t>结束段</w:t></w:r></w:p>",
    ),
  );
  await runProject(host, [
    "init",
    "--root",
    projectRoot,
    "--name",
    "批量测试",
    "--deadline",
    "2028-12-31",
    "--tender",
    tenderPath,
    "--vault",
    created.vaultId,
  ]);
  await runProject(host, [
    "extract",
    "--project",
    projectRoot,
    "--tender",
    "tender/1.docx",
    "--draft",
    "商务",
    "--ranges",
    JSON.stringify([{ from: "p:0", to: "p:1" }]),
  ]);

  await fs.mkdir(path.join(projectRoot, "materials"), { recursive: true });
  await fs.writeFile(path.join(projectRoot, "materials", "extra-1.png"), await makePng(10, 10, 220));
  await fs.writeFile(path.join(projectRoot, "materials", "extra-2.png"), await makePng(120, 120, 10));

  // Same batch: insert title + kbId multi-page audit report (skips scan.pdf) + images[] + mark_pending with value on empty cell + image position before
  // Also send two `insert(..., pageBreakBefore: true)` on the same Heading2 anchor to verify 1st suppresses pageBreakBefore and 2nd preserves it through executeProjectCommand.
  const res = (await executeProjectCommand(host, {
    action: "edit",
    project: projectRoot,
    draft: "商务",
    ops: [
      { op: "insert", at: "p:0", position: "after", markdown: "### 审计报告（2页）", pageBreakBefore: true },
      { op: "insert", at: "p:0", position: "after", markdown: "### 补充说明页", pageBreakBefore: true },
      { op: "insert_image", at: "p:0", kbId: auditRecord.id, position: "after", alignment: "center", pageBreakBefore: true },
      { op: "mark_pending", at: "t:0/r:0/c:1", value: "待补负责人", pending: { category: "其他", note: "需人填写负责人" } },
      { op: "insert_image", at: "p:1", images: ["materials/extra-1.png", "materials/extra-2.png"], position: "before" },
    ],
  })) as {
    operations: number;
    results: Array<{ op: string; status: string; views: Array<{ address: string; text: string }> }>;
    pending: Array<{ note: string; category: string }>;
  };

  assert.equal(res.operations, 5);
  assert.equal(res.results.length, 5);
  assert.equal(res.results[0].views.length, 1);
  assert.equal(res.results[1].views.length, 1);
  assert.equal(res.results[2].views.length, 2);
  assert.equal(res.results[3].op, "mark_pending");
  assert.equal(res.results[3].views[0].text, "待补负责人");
  assert.equal(res.results[4].views.length, 2);
  assert.equal(res.pending.length, 1);
  assert.equal(res.pending[0].note, "需人填写负责人");
  assert.equal(res.pending[0].category, "其他");

  // Verify exact block order and C17 / pageBreakBefore:
  // op 0 (after kept Heading2 p:0) suppressed -> op 1 (2nd insert after p:0) preserved = 1 -> op 2 (2 images, pageBreakBefore on 1st only) = 1 => total 2
  const parts = await readZip(await fs.readFile(path.join(projectRoot, "draft", "商务.docx")));
  const docXml = dec.decode(parts.get("word/document.xml")!);
  const readRes = await readDocument(await fs.readFile(path.join(projectRoot, "draft", "商务.docx")), {
    mode: "blocks",
    limit: 50,
  });
  const blockTexts = readRes.items.filter((i) => i.kind === "paragraph").map((i) => i.text);
  assert.deepEqual(blockTexts, [
    "3.8 财务审计证明",
    "审计报告（2页）",
    "补充说明页",
    "[图片]",
    "[图片]",
    "负责人姓名",
    "待补负责人",
    "[图片]",
    "[图片]",
    "结束段",
  ]);
  assert.equal((docXml.match(/<w:pageBreakBefore\/>/g) ?? []).length, 2);

  // Error cases: kbId with zero images collapses error cleanly to caller index
  await assert.rejects(
    executeProjectCommand(host, {
      action: "edit",
      project: projectRoot,
      draft: "商务",
      ops: [
        { op: "insert", at: "p:0", position: "after", markdown: "正常段" },
        { op: "insert_image", at: "p:0", kbId: emptyRecord.id },
      ],
    }),
    (err: any) => {
      const diag = JSON.parse(err.message);
      assert.equal(diag.committed, false);
      assert.equal(diag.results.length, 2);
      assert.equal(diag.results[0].index, 0);
      assert.equal(diag.results[0].status, "rolled_back");
      assert.equal(diag.results[1].index, 1);
      assert.equal(diag.results[1].status, "rejected");
      assert.match(diag.results[1].suggestion, /不包含可挂载的图片文件/);
      return true;
    },
  );

  // Error cases: mark_pending value on non-empty text is rejected; omitting find/value error preserves clarity
  await assert.rejects(
    executeProjectCommand(host, {
      action: "edit",
      project: projectRoot,
      draft: "商务",
      ops: [
        { op: "mark_pending", at: "t:0/r:0/c:0/p:0", find: "负责人姓名", value: "覆盖", pending: { category: "其他", note: "错" } },
      ],
    }),
    /非空文本标黄待定不需要 value/,
  );
  await assert.rejects(
    executeProjectCommand(host, {
      action: "edit",
      project: projectRoot,
      draft: "商务",
      ops: [{ op: "mark_pending", at: "p:0", find: "不存在", pending: { category: "其他", note: "测试" } }],
    }),
    /原文片段不存在/,
  );
});

test("blank-hints avoids splitting spaced Chinese words inside brackets or underlined runs while keeping real multi-space gaps", () => {
  const bracketHints = detectBlankHints("p:0", "系（投 标 人 名 称）的法定代表人");
  assert.equal(bracketHints.length, 1);
  assert.equal(bracketHints[0].kind, "bracket");
  assert.equal(bracketHints[0].text, "（投 标 人 名 称）");

  const spacedCjkXml =
    "<w:p>" +
    '<w:r><w:rPr><w:u w:val="single"/></w:rPr><w:t>投</w:t></w:r>' +
    '<w:r><w:rPr><w:u w:val="single"/></w:rPr><w:t xml:space="preserve"> </w:t></w:r>' +
    '<w:r><w:rPr><w:u w:val="single"/></w:rPr><w:t>标</w:t></w:r>' +
    '<w:r><w:rPr><w:u w:val="single"/></w:rPr><w:t xml:space="preserve"> </w:t></w:r>' +
    '<w:r><w:rPr><w:u w:val="single"/></w:rPr><w:t>人</w:t></w:r>' +
    '<w:r><w:rPr><w:u w:val="single"/></w:rPr><w:t xml:space="preserve"> </w:t></w:r>' +
    '<w:r><w:rPr><w:u w:val="single"/></w:rPr><w:t>签</w:t></w:r>' +
    '<w:r><w:rPr><w:u w:val="single"/></w:rPr><w:t xml:space="preserve"> </w:t></w:r>' +
    '<w:r><w:rPr><w:u w:val="single"/></w:rPr><w:t>字</w:t></w:r>' +
    "</w:p>";
  const hintsWithoutBracket = viewBlankHints("p:1", "投 标 人 签 字", spacedCjkXml);
  assert.equal(
    hintsWithoutBracket.filter((h) => h.kind === "underlinedSpace").length,
    0,
  );

  // Split multi-space blank across two runs merges cleanly into one hint
  const multiSpaceXml =
    "<w:p>" +
    '<w:r><w:t>姓名：</w:t></w:r>' +
    '<w:r><w:rPr><w:u w:val="single"/></w:rPr><w:t xml:space="preserve">  </w:t></w:r>' +
    '<w:r><w:rPr><w:u w:val="single"/></w:rPr><w:t xml:space="preserve">  </w:t></w:r>' +
    "</w:p>";
  const merged = viewBlankHints("p:2", "姓名：    ", multiSpaceXml);
  assert.equal(merged.length, 1);
  assert.equal(merged[0].kind, "underlinedSpace");
  assert.equal(merged[0].text, "    ");
});

test("KnowledgeBase.search tokenizes and ranks exact relevance across >30 entries instead of character-soup early cutoff", async (t) => {
  const { host } = await setupSandbox(t, "seal-kb-search-rank");
  const kb = new KnowledgeBase(host, knowledgeBasesRoot());
  const { vaultId } = await kb.createVault({ vaultId: "rank-vault", name: "检索排序库" });
  await kb.save(
    vaultId,
    {
      action: "update",
      kind: "subject",
      fields: { legalName: "星辰设备公司" },
    },
    "human",
  );

  for (let i = 1; i <= 35; i++) {
    await kb.save(vaultId, {
      action: "create",
      kind: "record",
      fields: {
        title: `校准证书：检测仪表-${String(i).padStart(2, "0")}（项目编号 A${i}）`,
        type: "其他",
        holder: "星辰设备公司",
      },
      body: "仪器设备计量检验记录，工作证备查。",
    });
  }
  const target = await kb.save(vaultId, {
    action: "create",
    kind: "record",
    fields: {
      title: "特种设备作业人员证（项目负责人 T证 张工）",
      type: "人员证书",
      holder: "星辰设备公司",
      tags: ["项目负责人", "T证"],
    },
    body: "持证人张工具备特种设备安全管理和作业人员证（项目代号 T）。",
  });

  const hits = await kb.search(vaultId, {
    query: "项目负责人 T证 特种设备作业人员证",
    limit: 10,
  });
  assert.ok(hits.length >= 1);
  assert.equal(hits[0].id, target.id);
  // Single multi-character token does not falsely match unrelated records containing only "证"
  const strictHits = await kb.search(vaultId, {
    query: "T证",
    limit: 10,
  });
  assert.equal(strictHits.length, 1);
  assert.equal(strictHits[0].id, target.id);
});

test("outlineFilterCounts uncovered_req reflects outline linkage before drafting and response status once drafting begins", () => {
  const outline = {
    format: "seal-outline-1" as const,
    volumes: [{ name: "投标文件" }],
    nodes: [
      {
        id: "n1",
        volume: "投标文件",
        parentId: null,
        level: 1,
        title: "已关联章节A",
        kind: "authored" as const,
        included: true,
        requirementIds: ["r1"],
      },
      {
        id: "n2",
        volume: "投标文件",
        parentId: null,
        level: 1,
        title: "已关联章节B",
        kind: "template" as const,
        included: true,
        requirementIds: ["r2"],
      },
      {
        id: "n3",
        volume: "投标文件",
        parentId: null,
        level: 1,
        title: "未关联自拟章C",
        kind: "authored" as const,
        included: true,
      },
    ],
  };

  // Phase 1: neither r1 nor r2 has responses yet -> only unlinked authored n3 needs attention
  const phase1Reqs = [
    { id: "r1", kind: "评分项" as const, text: "方案1", quote: "方案1", source: { file: "tender/1.docx", address: "p:1" }, mustRespond: true, responses: [] },
    { id: "r2", kind: "格式要求" as const, text: "格式2", quote: "格式2", source: { file: "tender/1.docx", address: "p:2" }, mustRespond: true, responses: [] },
    { id: "r3", kind: "递交要求" as const, text: "递交", quote: "递交", source: { file: "tender/1.docx", address: "p:3" }, mustRespond: true, responses: [] },
  ];
  const view1 = buildOutlineView({
    outlineState: { kind: "value", outline },
    confirmationStatus: "unconfirmed",
    requirements: { kind: "value", items: phase1Reqs },
    materials: [],
  });
  const counts1 = outlineFilterCounts(view1.rows, "投标文件");
  assert.equal(view1.summary.uncoveredRequirements, 1); // r3 uncovered
  assert.equal(counts1.uncovered_req, 1); // only n3 unlinked authored, NOT n1/n2
  assert.deepEqual(
    filterOutlineRows(view1.rows, { filter: "uncovered_req", volume: "投标文件" }).map((r) => r.id),
    ["n3"],
  );

  // Phase 2: r1 now has a draft response, r2 does not -> n2 and n3 match
  const phase2Reqs = [
    { ...phase1Reqs[0], responses: [{ draft: "投标文件", address: "p:10" }] },
    phase1Reqs[1],
    phase1Reqs[2],
  ];
  const view2 = buildOutlineView({
    outlineState: { kind: "value", outline },
    confirmationStatus: "confirmed",
    requirements: { kind: "value", items: phase2Reqs },
    materials: [],
  });
  const counts2 = outlineFilterCounts(view2.rows, "投标文件");
  assert.equal(counts2.uncovered_req, 2); // n2 (missing response) + n3 (unlinked authored)
});
