import { test } from "node:test";
import assert from "node:assert/strict";
import fs from "node:fs/promises";
import path from "node:path";
import { randomUUID } from "node:crypto";
import sharp from "sharp";
import { compareBodyXml } from "../src/core/docx/compare.js";
import { checkDraft } from "../src/core/bid/check.js";
import { editBidDraft } from "../src/core/bid/edit.js";
import { checkOutlineConsistency } from "../src/core/bid/outline-check.js";
import { confirmPending } from "../src/core/bid/human-review.js";
import { sealLedger } from "../src/core/bid/ledger-integrity.js";
import type { BidLedger } from "../src/core/bid/project.js";
import type { OutlineDocument } from "../src/core/bid/outline-types.js";
import { editTextDocument } from "../src/core/docx/text-document.js";
import { readZip, sha256Hex, writeZip } from "../src/core/docx/zip.js";
import { KnowledgeBase } from "../src/core/kb/index.js";
import { NodeHostPort } from "../src/shells/node-host.js";
import { createPathRwMutex } from "../src/shells/shell-shared.js";
import {
  executeProjectCommand,
  invalidateProjectSnapshotCache,
  readProjectSnapshot,
} from "../src/shells/project-service.js";
import {
  buildSealRuntimeContext,
  buildSealWorkspaceSection,
  resolveSealSessionCwd,
} from "../src/shells/dsh/context-provider.js";
import { workflowTemplate } from "./fixtures/workflow-template.js";

function docXml(body: string): string {
  return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body>${body}<w:sectPr><w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1440" w:right="1800" w:bottom="1440" w:left="1800"/></w:sectPr></w:body></w:document>`;
}

async function makeMinimalDocx(body: string): Promise<Uint8Array> {
  const parts = new Map<string, Uint8Array>();
  const enc = (s: string) => new TextEncoder().encode(s);
  parts.set(
    "[Content_Types].xml",
    enc(
      '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-officedocument.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>',
    ),
  );
  parts.set(
    "_rels/.rels",
    enc(
      '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>',
    ),
  );
  parts.set("word/document.xml", enc(docXml(body)));
  return writeZip(parts);
}

function zipCompressionMethods(zipBytes: Uint8Array): Map<string, number> {
  const view = new DataView(
    zipBytes.buffer,
    zipBytes.byteOffset,
    zipBytes.byteLength,
  );
  const decoder = new TextDecoder("utf-8");
  const methods = new Map<string, number>();
  for (let i = 0; i <= zipBytes.length - 46; i++) {
    if (view.getUint32(i, true) !== 0x02014b50) continue;
    const method = view.getUint16(i + 10, true);
    const nameLen = view.getUint16(i + 28, true);
    const extraLen = view.getUint16(i + 30, true);
    const commentLen = view.getUint16(i + 32, true);
    const name = decoder.decode(zipBytes.subarray(i + 46, i + 46 + nameLen));
    methods.set(name, method);
    i += 45 + nameLen + extraLen + commentLen;
  }
  return methods;
}

test("Batch 1: DSH context-provider covers Bid Stage 1, Stage 2, Direct, KB vault, session.header.cwd and non-Seal dirs", async (t) => {
  await fs.mkdir(".tmp", { recursive: true });
  const sandbox = await fs.mkdtemp(
    path.resolve(".tmp", `ctx-provider-${randomUUID()}-`),
  );
  const sealHome = path.join(sandbox, "seal-home");
  const prevSealHome = process.env.SEAL_HOME;
  process.env.SEAL_HOME = sealHome;
  t.after(async () => {
    if (prevSealHome === undefined) delete process.env.SEAL_HOME;
    else process.env.SEAL_HOME = prevSealHome;
    await fs.rm(sandbox, { recursive: true, force: true });
  });

  // Non-Seal directory returns ""
  const plainDir = path.join(sandbox, "plain");
  await fs.mkdir(plainDir, { recursive: true });
  assert.equal(buildSealWorkspaceSection(plainDir), "");
  assert.equal(buildSealRuntimeContext(plainDir), "");

  // resolveSealSessionCwd prefers session.header.cwd
  assert.equal(
    resolveSealSessionCwd({
      session: { cwd: "/fallback", header: { cwd: "/preferred-header-cwd" } },
    }),
    "/preferred-header-cwd",
  );

  // Create KB vault with pending inbox batch
  const kbDir = path.join(sealHome, "vaults", "vault-ctx");
  const batchDir = path.join(kbDir, "inbox", "batch-1");
  await fs.mkdir(batchDir, { recursive: true });
  await fs.writeFile(
    path.join(kbDir, "vault.json"),
    JSON.stringify({ vaultId: "vault-ctx", name: "测试知识库" }),
  );
  await fs.writeFile(
    path.join(batchDir, "candidate-1.md"),
    "---\ntitle: 测试候选\n---\n内容",
  );
  await fs.writeFile(
    path.join(batchDir, "candidate-2.md"),
    "---\ntitle: 已处理候选\nprocessed: true\n---\n内容",
  );
  assert.match(buildSealWorkspaceSection(kbDir), /Seal 企业知识库目录/);
  const kbCtx = buildSealRuntimeContext(kbDir);
  assert.match(kbCtx, /测试知识库/);
  assert.match(kbCtx, /batch-1（待处理 1\/2）/);

  // Bid Stage 1 (outline_first unconfirmed) -> Stage 2 (confirmed) -> Direct
  const bidDir = path.join(sandbox, "bid-proj");
  await fs.mkdir(bidDir, { recursive: true });
  await fs.writeFile(
    path.join(bidDir, "seal-project.json"),
    JSON.stringify({
      name: "示例项目",
      deadline: "2028-05-01",
      vaultId: "vault-ctx",
      workflowMode: "outline_first",
      tenders: [{ copy: "tender/1.docx" }],
      drafts: [],
    }),
  );
  assert.match(buildSealWorkspaceSection(bidDir), /Seal 投标编制项目目录/);
  assert.doesNotMatch(buildSealWorkspaceSection(bidDir), new RegExp(bidDir.replace(/[.*+?^${}()|[\]\\]/g, "\\$&")));
  const s1Ctx = buildSealRuntimeContext(bidDir);
  assert.match(s1Ctx, /阶段一（大纲拟定与调整中，人工尚未确认）/);
  assert.match(s1Ctx, /测试知识库（vaultId: vault-ctx/);

  await fs.writeFile(
    path.join(bidDir, "outline.json"),
    JSON.stringify({ volumes: [{ name: "商务分册" }], nodes: [{ included: true }, { included: false }] }),
  );
  await fs.writeFile(
    path.join(bidDir, "ledger.json"),
    JSON.stringify({
      outlineConfirmation: {
        digest: "a".repeat(64),
        confirmedAt: "2028-01-01T00:00:00Z",
      },
    }),
  );
  const s2Ctx = buildSealRuntimeContext(bidDir);
  assert.match(s2Ctx, /阶段二（大纲已人工确认：摘要 aaaaaaaaaaaaaaaa…/);
  assert.match(s2Ctx, /启用章节：1 节/);

  await fs.writeFile(
    path.join(bidDir, "seal-project.json"),
    JSON.stringify({
      name: "直接模式项目",
      deadline: "2028-05-01",
      workflowMode: "direct",
      tenders: [{ copy: "tender/1.docx" }],
      drafts: ["商务分册"],
    }),
  );
  const directCtx = buildSealRuntimeContext(bidDir);
  assert.match(directCtx, /直接生成模式（direct）/);
});

test("Batch 2: createPathRwMutex overlaps readers & serializes writers; writeZip stores pre-compressed images without DEFLATE", async () => {
  const rw = createPathRwMutex(async (k) => k);
  let activeReaders = 0;
  let maxConcurrentReaders = 0;
  const events: string[] = [];

  // Two readers must run simultaneously
  const r1 = rw.read("p", async () => {
    activeReaders++;
    maxConcurrentReaders = Math.max(maxConcurrentReaders, activeReaders);
    events.push("r1-start");
    await new Promise((r) => setTimeout(r, 40));
    events.push("r1-end");
    activeReaders--;
    return 1;
  });
  const r2 = rw.read("p", async () => {
    activeReaders++;
    maxConcurrentReaders = Math.max(maxConcurrentReaders, activeReaders);
    events.push("r2-start");
    await new Promise((r) => setTimeout(r, 40));
    events.push("r2-end");
    activeReaders--;
    return 2;
  });
  const w1 = rw.write("p", async () => {
    assert.equal(activeReaders, 0, "writer must wait for all active readers");
    events.push("w1-start");
    await new Promise((r) => setTimeout(r, 25));
    events.push("w1-end");
    return 3;
  });
  const r3 = rw.read("p", async () => {
    events.push("r3-start");
    return 4;
  });
  assert.deepEqual(await Promise.all([r1, r2, w1, r3]), [1, 2, 3, 4]);
  assert.equal(maxConcurrentReaders, 2);
  assert.ok(events.indexOf("r2-start") < events.indexOf("r1-end"));
  assert.ok(events.indexOf("w1-start") > events.indexOf("r1-end"));
  assert.ok(events.indexOf("w1-start") > events.indexOf("r2-end"));
  assert.ok(events.indexOf("r3-start") > events.indexOf("w1-end"));

  // writeZip STORE vs DEFLATE
  const pngBytes = await sharp({
    create: { width: 8, height: 8, channels: 4, background: { r: 200, g: 50, b: 50, alpha: 1 } },
  }).png().toBuffer();
  const xmlBytes = new TextEncoder().encode("<w:document><w:body><w:p><w:r><w:t>Hello</w:t></w:r></w:p></w:body></w:document>");
  const zipped = await writeZip(
    new Map<string, Uint8Array>([
      ["word/document.xml", xmlBytes],
      ["word/media/image1.png", pngBytes],
      ["word/media/scan2.JPEG", pngBytes],
    ]),
  );
  const methods = zipCompressionMethods(zipped);
  assert.equal(methods.get("word/document.xml"), 8);
  assert.equal(methods.get("word/media/image1.png"), 0);
  assert.equal(methods.get("word/media/scan2.JPEG"), 0);
  const unzipped = await readZip(zipped);
  assert.deepEqual(unzipped.get("word/media/image1.png"), new Uint8Array(pngBytes));
  assert.deepEqual(unzipped.get("word/document.xml"), xmlBytes);
});

test("Batch 2: readProjectSnapshot reuses LRU cache on matching stamp and invalidates on write or manual invalidation", async (t) => {
  await fs.mkdir(".tmp", { recursive: true });
  const sandbox = await fs.mkdtemp(
    path.resolve(".tmp", `snap-cache-${randomUUID()}-`),
  );
  const sealHome = path.join(sandbox, "seal-home");
  const prevSealHome = process.env.SEAL_HOME;
  process.env.SEAL_HOME = sealHome;
  t.after(async () => {
    invalidateProjectSnapshotCache();
    if (prevSealHome === undefined) delete process.env.SEAL_HOME;
    else process.env.SEAL_HOME = prevSealHome;
    await fs.rm(sandbox, { recursive: true, force: true });
  });

  const host = new NodeHostPort();
  const tenderFile = path.join(sandbox, "tender.docx");
  await fs.writeFile(tenderFile, await workflowTemplate());
  const projectRoot = path.join(sandbox, "proj");
  await executeProjectCommand(host, {
    action: "init",
    root: projectRoot,
    name: "快照缓存测试",
    deadline: "2028-02-29",
    workflowMode: "direct",
    tenders: [tenderFile],
  });
  await executeProjectCommand(host, {
    action: "extract",
    project: projectRoot,
    tender: "tender/1.docx",
    draft: "商务分册",
    ranges: [{ from: "p:2", to: "p:3" }],
  });

  const snap1 = await readProjectSnapshot(host, projectRoot);
  const snap2 = await readProjectSnapshot(host, projectRoot);
  assert.equal(snap1, snap2, "same host+stamp must return cached snapshot instance");

  const [c1, c2] = await Promise.all([
    (invalidateProjectSnapshotCache(projectRoot), readProjectSnapshot(host, projectRoot)),
    readProjectSnapshot(host, projectRoot),
  ]);
  assert.notEqual(c1, snap1, "manual invalidation must recompute snapshot");
  assert.equal(c1, c2, "concurrent cache misses share singleflight computation");

  await executeProjectCommand(host, {
    action: "edit",
    project: projectRoot,
    draft: "商务分册",
    ops: [{ op: "replace", at: "p:0", find: "________", value: "示例科技有限公司", pending: { category: "其他", note: "测试" } }],
  });
  const snapAfterEdit = await readProjectSnapshot(host, projectRoot);
  assert.notEqual(snapAfterEdit, c1);
  assert.notEqual(snapAfterEdit.revision, c1.revision);
});

test("Batch 3 (B1 & B2): open/confirmed _Seal_P_ exempts covered C02 blanks while keeping unmarked siblings, and emits zero C06 formatChanged", async (t) => {
  await fs.mkdir(".tmp", { recursive: true });
  const sandbox = await fs.mkdtemp(
    path.resolve(".tmp", `c02-c06-${randomUUID()}-`),
  );
  const prevSealHome = process.env.SEAL_HOME;
  process.env.SEAL_HOME = path.join(sandbox, "seal-home");
  t.after(async () => {
    if (prevSealHome === undefined) delete process.env.SEAL_HOME;
    else process.env.SEAL_HOME = prevSealHome;
    await fs.rm(sandbox, { recursive: true, force: true });
  });

  const baseBytes = await makeMinimalDocx(
    '<w:p><w:r><w:rPr><w:b/></w:rPr><w:t xml:space="preserve">费用：（）元，工期：____天</w:t></w:r></w:p>' +
      '<w:p><w:r><w:rPr><w:highlight w:val="yellow"/></w:rPr><w:t xml:space="preserve">原有黄标：____</w:t></w:r></w:p>',
  );
  const baseParts = new Map(await readZip(baseBytes));
  const baseXml = new TextDecoder().decode(baseParts.get("word/document.xml")!);
  const host = new NodeHostPort();
  const baseHash = sha256Hex(baseBytes);
  const ledger: BidLedger = {
    format: "seal-ledger-1",
    tenders: {},
    bases: { 商务分册: baseHash },
    drafts: { 商务分册: baseHash },
    fills: [],
    pending: [],
    dismissals: [],
    acceptedChanges: [],
    requirements: [],
  };

  // Mark ONLY "（）" in p:0 and "____" in p:1, leaving "____" in p:0 unmarked
  const edited = await editBidDraft({
    name: "商务分册",
    old: baseBytes,
    base: baseBytes,
    host,
    ledger: structuredClone(ledger),
    images: new Map(),
    markdownImages: new Map(),
    operations: [
      {
        op: "mark_pending",
        at: "p:0",
        find: "（）",
        pending: { category: "报价", note: "待定费用" },
      },
      {
        op: "mark_pending",
        at: "p:1",
        find: "____",
        pending: { category: "报价", note: "待定已有黄标空白" },
      },
    ],
  });
  const afterParts = await readZip(edited.output);
  const afterXml = new TextDecoder().decode(afterParts.get("word/document.xml")!);

  // C06 check: mark_pending must emit ZERO formatChanged on unchanged text (even with bold or pre-existing yellow highlight)
  const diffs = compareBodyXml(baseXml, afterXml);
  assert.deepEqual(
    diffs.filter((d) => d.kind === "formatChanged"),
    [],
    `unexpected formatChanged: ${JSON.stringify(diffs)}`,
  );

  // Real formatting change inside OR outside _Seal_P_, or yellow highlight outside _Seal_P_, MUST still emit formatChanged
  const yellowOutside = baseXml.replace("<w:rPr><w:b/></w:rPr>", "<w:rPr><w:b/><w:highlight w:val=\"yellow\"/></w:rPr>");
  assert.ok(compareBodyXml(baseXml, yellowOutside).some((d) => d.kind === "formatChanged"));
  const boldChangedInsidePending = afterXml.replace(/<w:bookmarkStart[^>]*_Seal_P_[^>]*><w:r><w:rPr>/, (m) => m + "<w:i/>");
  assert.ok(compareBodyXml(baseXml, boldChangedInsidePending).some((d) => d.kind === "formatChanged"));

  // C02 check with OPEN _Seal_P_: p:0's "（）" & p:1's "____" are exempted; unmarked "____" in p:0 stays in C02!
  const secret = new TextEncoder().encode("test-secret-key-32-bytes-minimum!!");
  const openLedger = structuredClone(edited.ledger);
  await sealLedger(openLedger, sandbox, secret);
  const reportOpen = await checkDraft(host, {
    name: "商务分册",
    root: sandbox,
    draft: edited.output,
    base: baseBytes,
    ledger: openLedger,
    project: {
      format: "seal-project-1",
      name: "C02测试",
      deadline: "2028-05-01",
      vaultId: null,
      workflowMode: "direct",
      createdAt: "2028-01-01T00:00:00Z",
      tenders: [],
      drafts: ["商务分册"],
    },
    secret,
  });
  const c02Open = reportOpen.results.C02 as Array<{ address: string; hintText: string }>;
  assert.equal(c02Open.length, 1, `expected only unmarked sibling blank in C02, got ${JSON.stringify(c02Open)}`);
  assert.equal(c02Open[0].address, "p:0");
  assert.equal(c02Open[0].hintText, "____");

  // Confirm both _Seal_P_ items -> confirmed _Seal_P_ MUST STILL exempt covered blanks from C02!
  const confirmedLedger = structuredClone(edited.ledger);
  await sealLedger(confirmedLedger, sandbox, secret);
  for (const pItem of confirmedLedger.pending) {
    await confirmPending(
      confirmedLedger,
      "商务分册",
      pItem.id,
      afterXml,
      { root: sandbox, vaultId: null, deadline: "2028-05-01" },
      secret,
    );
  }
  const reportConfirmed = await checkDraft(host, {
    name: "商务分册",
    root: sandbox,
    draft: edited.output,
    base: baseBytes,
    ledger: confirmedLedger,
    project: {
      format: "seal-project-1",
      name: "C02测试",
      deadline: "2028-05-01",
      vaultId: null,
      workflowMode: "direct",
      createdAt: "2028-01-01T00:00:00Z",
      tenders: [],
      drafts: ["商务分册"],
    },
    secret,
  });
  assert.equal((reportConfirmed.results.C02 as Array<unknown>).length, 1);

  // Orphan/removed _Seal_P_ must NOT exempt C02 blanks
  const removedLedger = structuredClone(openLedger);
  removedLedger.pending = removedLedger.pending.map((p) => ({ ...p, status: "removed" as const }));
  await sealLedger(removedLedger, sandbox, secret);
  const reportRemoved = await checkDraft(host, {
    name: "商务分册",
    root: sandbox,
    draft: edited.output,
    base: baseBytes,
    ledger: removedLedger,
    project: {
      format: "seal-project-1",
      name: "C02测试",
      deadline: "2028-05-01",
      vaultId: null,
      workflowMode: "direct",
      createdAt: "2028-01-01T00:00:00Z",
      tenders: [],
      drafts: ["商务分册"],
    },
    secret,
  });
  assert.equal((reportRemoved.results.C02 as Array<unknown>).length, 3);
});

test("Batch 3 (B3): C17 exempts cover/headingless template nodes while still catching deleted headings that existed in base", async () => {
  const baseBytes = await makeMinimalDocx(
    '<w:p><w:r><w:t>项目名称：____</w:t></w:r></w:p>' +
      '<w:p><w:pPr><w:pStyle w:val="Heading1"/></w:pPr><w:r><w:t>第一章 投标函</w:t></w:r></w:p>' +
      '<w:p><w:r><w:t>致招标人：正文。</w:t></w:r></w:p>' +
      '<w:p><w:pPr><w:pStyle w:val="Heading1"/></w:pPr><w:r><w:t>第二章 开标一览表</w:t></w:r></w:p>' +
      '<w:p><w:r><w:t>表格说明。</w:t></w:r></w:p>',
  );
  // Draft deletes "第二章 开标一览表" while cover node ("投标文件封面") never existed in base either
  const draftBytes = await makeMinimalDocx(
    '<w:p><w:r><w:t>项目名称：示例项目</w:t></w:r></w:p>' +
      '<w:p><w:pPr><w:pStyle w:val="Heading1"/></w:pPr><w:r><w:t>第一章 投标函</w:t></w:r></w:p>' +
      '<w:p><w:r><w:t>致招标人：正文。</w:t></w:r></w:p>',
  );
  const baseParts = await readZip(baseBytes);
  const draftParts = await readZip(draftBytes);

  const outlineDoc: OutlineDocument = {
    format: "seal-outline-1",
    updatedAt: "2028-01-01T00:00:00Z",
    updatedBy: "human",
    volumes: [{ name: "商务标", tender: "tender/1.docx" }],
    nodes: [
      {
        id: "cover",
        title: "投标文件封面及签署页",
        volume: "商务标",
        parentId: null,
        level: 1,
        kind: "template",
        included: true,
        tenderSource: { file: "tender/1.docx", ranges: [{ from: "p:0", to: "p:0" }] },
      },
      {
        id: "ch1",
        title: "第一章 投标函",
        volume: "商务标",
        parentId: null,
        level: 1,
        kind: "template",
        included: true,
        tenderSource: { file: "tender/1.docx", ranges: [{ from: "p:1", to: "p:2" }] },
      },
      {
        id: "ch2",
        title: "第二章 开标一览表",
        volume: "商务标",
        parentId: null,
        level: 1,
        kind: "template",
        included: true,
        tenderSource: { file: "tender/1.docx", ranges: [{ from: "p:3", to: "p:4" }] },
      },
    ],
  };

  const issues = await checkOutlineConsistency({
    outlineState: { kind: "value", outline: outlineDoc },
    confirmationStatus: "confirmed",
    workflowMode: "outline_first",
    drafts: new Map([["商务标", draftBytes]]),
    draftParts: new Map([["商务标", draftParts]]),
    baseParts: new Map([["商务标", baseParts]]),
    ledger: {
      format: "seal-ledger-1",
      tenders: {},
      bases: {},
      drafts: {},
      fills: [],
      pending: [],
      dismissals: [],
      acceptedChanges: [],
      requirements: [],
    },
  });

  const missingIds = issues
    .filter((i) => i.kind === "missing_section")
    .map((i) => i.nodeId);
  assert.ok(!missingIds.includes("cover"), "headingless cover template must be exempted");
  assert.ok(missingIds.includes("ch2"), "deleted real heading from base must still fail C17");
});

test("Batch 3 (B4 & B5): TOC adds positive right indent margin and KB handles co-owned holders & non-expiring record types", async (t) => {
  // B4: TOC right indent
  const headingDoc = await makeMinimalDocx(
    '<w:p><w:r><w:t>目录标题占位</w:t></w:r></w:p>' +
      '<w:p><w:pPr><w:outlineLvl w:val="0"/></w:pPr><w:r><w:t>1. 这是一个用于验证右缩进余量的超长章节标题示例内容展示</w:t></w:r></w:p>',
  );
  const edited = await editTextDocument(headingDoc, [
    { op: "insert_toc", at: "p:0", position: "after" },
  ]);
  const editedXml = new TextDecoder().decode((await readZip(edited)).get("word/document.xml")!);
  const indMatch = /<w:tabs><w:tab w:val="right" w:leader="dot" w:pos="\d+"\/><\/w:tabs>[\s\S]*?<w:ind w:left="0" w:right="(\d+)"\/>/.exec(editedXml);
  assert.ok(indMatch, "TOC paragraph must include positive w:right indent");
  const rightIndent = Number(indMatch[1]);
  assert.ok(rightIndent > 0 && rightIndent <= 480);

  // B5: KB co-owned holder & non-expiring record types
  const home = path.resolve(".tmp", `kb-b5-${randomUUID()}`);
  await fs.mkdir(home, { recursive: true });
  t.after(async () => {
    await fs.rm(home, { recursive: true, force: true });
  });
  const kb = new KnowledgeBase(new NodeHostPort(), path.join(home, "vaults"));
  const vault = await kb.createVault({ vaultId: "b5-vault", name: "共有人与免效期测试" });
  await kb.save(vault.vaultId, {
    action: "update",
    kind: "subject",
    fields: {
      legalName: "示例公司A",
      forbiddenAffiliates: ["禁用关联方C"],
      thirdPartyHolders: ["合作单位B"],
    },
  });

  const coOwnedSelf = await kb.save(vault.vaultId, {
    action: "create",
    kind: "record",
    fields: { type: "资质证书", title: "共有专利1", holder: "示例公司A；合作单位B", number: "ZL1", validUntil: "长期" },
    body: "",
  });
  const coOwnedForbidden = await kb.save(vault.vaultId, {
    action: "create",
    kind: "record",
    fields: { type: "资质证书", title: "共有禁用", holder: "示例公司A；禁用关联方C", number: "ZL2", validUntil: "长期" },
    body: "",
  });
  const contract = await kb.save(vault.vaultId, {
    action: "create",
    kind: "record",
    fields: { type: "业绩合同", title: "业绩合同无有效期", holder: "示例公司A", client: "甲客户", amount: "100万元", signedOn: "2026-01-01" },
    body: "",
  });
  const auditReport = await kb.save(vault.vaultId, {
    action: "create",
    kind: "record",
    fields: { type: "财务审计", title: "审计报告无有效期", holder: "示例公司A", issuedOn: "2026-03-01" },
    body: "",
  });
  const certNoExpiry = await kb.save(vault.vaultId, {
    action: "create",
    kind: "record",
    fields: { type: "资质证书", title: "证书缺有效期", holder: "示例公司A", number: "CERT-1" },
    body: "",
  });
  for (const r of [coOwnedSelf, coOwnedForbidden, contract, auditReport, certNoExpiry]) {
    await kb.verify(vault.vaultId, "record", r.id!, []);
  }

  const report = await kb.health(vault.vaultId, "2028-01-01", { checkImages: "none" });
  const byId = new Map(report.records.map((r) => [r.id, r]));
  assert.equal(byId.get(coOwnedSelf.id)?.subject, "self");
  assert.ok(!report.issues.some((i) => i.id === coOwnedSelf.id && i.code === "subject_mismatch"));
  assert.equal(byId.get(coOwnedForbidden.id)?.subject, "forbidden");
  assert.equal(byId.get(contract.id)?.validity, "not_applicable");
  assert.ok(!report.issues.some((i) => i.id === contract.id && i.code === "validity_unknown"));
  assert.equal(byId.get(auditReport.id)?.validity, "not_applicable");
  assert.equal(byId.get(certNoExpiry.id)?.validity, "unknown");
  assert.ok(report.issues.some((i) => i.id === certNoExpiry.id && i.code === "validity_unknown"));
});
