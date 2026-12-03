import { test } from "node:test";
import assert from "node:assert/strict";
import fs from "node:fs/promises";
import path from "node:path";
import { randomUUID } from "node:crypto";
import { readZip, writeZip } from "../src/core/docx/zip.js";
import { NodeHostPort } from "../src/shells/node-host.js";
import { executeKbCommand } from "../src/shells/kb-command-service.js";
import { executeProjectCommand } from "../src/shells/project-service.js";
import { WorkbenchHost } from "../src/shells/dsh/workbench-host.js";
import { workflowTemplate } from "./fixtures/workflow-template.js";

async function collectTsFiles(dir: string): Promise<string[]> {
  const entries = await fs.readdir(dir, { withFileTypes: true });
  const files: string[] = [];
  for (const entry of entries.sort((a, b) => a.name.localeCompare(b.name))) {
    const full = path.join(dir, entry.name);
    if (entry.isDirectory()) {
      files.push(...(await collectTsFiles(full)));
    } else if (entry.isFile() && entry.name.endsWith(".ts")) {
      files.push(full);
    }
  }
  return files;
}

test("DSH layer has zero imports from CLI adapters and service layers omit destructive delete actions", async () => {
  const dshFiles = await collectTsFiles(path.resolve("src/shells/dsh"));
  assert.ok(dshFiles.length > 0);
  for (const file of dshFiles) {
    const content = await fs.readFile(file, "utf8");
    const rel = path.relative(process.cwd(), file);
    assert.doesNotMatch(
      content,
      /(?:\.\.\/cli\/|shells\/cli\/)/,
      `${rel} must not depend on CLI adapter layer`,
    );
  }

  const projectServiceSrc = await fs.readFile(
    path.resolve("src/shells/project-service.ts"),
    "utf8",
  );
  assert.doesNotMatch(projectServiceSrc, /delete_project|delete-project/);

  const kbServiceSrc = await fs.readFile(
    path.resolve("src/shells/kb-command-service.ts"),
    "utf8",
  );
  assert.doesNotMatch(
    kbServiceSrc,
    /delete_batch|delete-batch|delete_vault|delete-vault|delete_entry|delete-entry/,
  );
});

test("typed executeKbCommand and executeProjectCommand execute end-to-end without CLI argv serialization", async (t) => {
  await fs.mkdir(".tmp", { recursive: true });
  const sandbox = await fs.mkdtemp(
    path.resolve(".tmp", `wave4-service-${randomUUID()}-`),
  );
  const sealHome = path.join(sandbox, "seal-home");
  const prevSealHome = process.env.SEAL_HOME;
  process.env.SEAL_HOME = sealHome;
  t.after(async () => {
    if (prevSealHome === undefined) delete process.env.SEAL_HOME;
    else process.env.SEAL_HOME = prevSealHome;
    await fs.rm(sandbox, { recursive: true, force: true });
  });

  const host = new NodeHostPort();
  const createdVault = (await executeKbCommand(host, {
    command: "init",
    name: "Wave4测试库",
  })) as { vaultId: string };
  assert.ok(createdVault.vaultId);

  const savedRec = (await executeKbCommand(host, {
    command: "save",
    vaultId: createdVault.vaultId,
    referenceDate: "2028-02-29",
    data: {
      action: "create",
      kind: "record",
      fields: {
        type: "营业执照",
        title: "测试公司营业执照",
        number: "91310000123456789A",
        validUntil: "长期",
      },
      body: "企业营业执照内容",
    },
  })) as { id: string };
  assert.ok(savedRec.id);

  const searchRes = (await executeKbCommand(host, {
    command: "search",
    vaultId: createdVault.vaultId,
    referenceDate: "2028-02-29",
    query: "营业执照",
  })) as Array<{ id: string }>;
  assert.equal(searchRes.length, 1);
  assert.equal(searchRes[0].id, savedRec.id);

  const gotRec = (await executeKbCommand(host, {
    command: "get",
    vaultId: createdVault.vaultId,
    referenceDate: "2028-02-29",
    kind: "record",
    id: savedRec.id,
  })) as { id: string };
  assert.equal(gotRec.id, savedRec.id);

  const healthRes = (await executeKbCommand(host, {
    command: "health",
    vaultId: createdVault.vaultId,
    referenceDate: "2028-02-29",
  })) as { records: unknown[] };
  assert.equal(healthRes.records.length, 1);

  const tenderFile = path.join(sandbox, "tender.docx");
  await fs.writeFile(tenderFile, await workflowTemplate());
  const projectRoot = path.join(sandbox, "proj-wave4");

  const initRes = (await executeProjectCommand(host, {
    action: "init",
    root: projectRoot,
    name: "Wave4项目",
    deadline: "2028-02-29",
    vaultId: createdVault.vaultId,
    workflowMode: "direct",
    tenders: [tenderFile],
  })) as { drafts: string[] };
  assert.deepEqual(initRes.drafts, []);

  const extractRes = (await executeProjectCommand(host, {
    action: "extract",
    project: projectRoot,
    tender: "tender/1.docx",
    draft: "商务分册",
    ranges: [{ from: "p:2", to: "p:3" }],
  })) as { draft: string };
  assert.equal(extractRes.draft, "商务分册");

  const readRes = (await executeProjectCommand(host, {
    action: "read",
    project: projectRoot,
    file: "商务分册",
    mode: "blocks",
  })) as { items: unknown[] };
  assert.ok(readRes.items.length > 0);

  const editRes = (await executeProjectCommand(host, {
    action: "edit",
    project: projectRoot,
    draft: "商务分册",
    ops: [{ op: "replace", at: "p:1", find: "________", value: "Wave4测试单位" }],
  })) as { draft: string };
  assert.equal(editRes.draft, "商务分册");

  const checkRes = (await executeProjectCommand(host, {
    action: "check",
    project: projectRoot,
    draft: "商务分册",
  })) as { draft: string };
  assert.equal(checkRes.draft, "商务分册");

  const reqRes = (await executeProjectCommand(host, {
    action: "requirements",
    project: projectRoot,
    subAction: "list",
  })) as { kind: string };
  assert.equal(reqRes.kind, "missing");

  const outlineRes = (await executeProjectCommand(host, {
    action: "outline",
    project: projectRoot,
    subAction: "get",
  })) as { kind: string };
  assert.equal(outlineRes.kind, "missing");

  const typoSaveRes = (await executeProjectCommand(host, {
    action: "typography",
    project: projectRoot,
    subAction: "save",
    spec: { body: { fontSizePt: 12 } },
  })) as { saved: boolean };
  assert.equal(typoSaveRes.saved, true);

  const typoGetRes = (await executeProjectCommand(host, {
    action: "typography",
    project: projectRoot,
    subAction: "get",
  })) as { kind: string };
  assert.equal(typoGetRes.kind, "value");

  const typoClearRes = (await executeProjectCommand(host, {
    action: "typography",
    project: projectRoot,
    subAction: "clear",
  })) as { cleared: boolean };
  assert.equal(typoClearRes.cleared, true);
});

test("WorkbenchHost.projectStamp tracks nested subdirectory mutations and ignores symlinks without looping", async (t) => {
  await fs.mkdir(".tmp", { recursive: true });
  const sandbox = await fs.mkdtemp(
    path.resolve(".tmp", `wave4-stamp-${randomUUID()}-`),
  );
  const prevSealHome = process.env.SEAL_HOME;
  process.env.SEAL_HOME = path.join(sandbox, "seal-home");
  t.after(async () => {
    if (prevSealHome === undefined) delete process.env.SEAL_HOME;
    else process.env.SEAL_HOME = prevSealHome;
    await fs.rm(sandbox, { recursive: true, force: true });
  });

  const host = new NodeHostPort();
  const workbench = new WorkbenchHost(host);
  const tenderFile = path.join(sandbox, "tender.docx");
  await fs.writeFile(tenderFile, await workflowTemplate());
  const created = await workbench.create({
    name: "嵌套目录指纹测试",
    deadline: "2028-02-29",
    files: [tenderFile],
  });

  const stamp0 = (await workbench.projectStamp({ projectId: created.id })) as {
    kind: string;
    stamp: string;
  };
  assert.equal(stamp0.kind, "project");

  const nestedDir = path.join(created.root, "materials", "sub");
  const nestedFile = path.join(nestedDir, "page-1.png");
  await fs.mkdir(nestedDir, { recursive: true });
  await fs.writeFile(nestedFile, Buffer.from("png-v1"));
  const stamp1 = (await workbench.projectStamp({ projectId: created.id })) as {
    stamp: string;
  };
  assert.notEqual(stamp1.stamp, stamp0.stamp);

  await fs.writeFile(nestedFile, Buffer.from("png-v2-longer-payload"));
  const stamp2 = (await workbench.projectStamp({ projectId: created.id })) as {
    stamp: string;
  };
  assert.notEqual(stamp2.stamp, stamp1.stamp);

  // Add symlink pointing back to materials dir to verify non-following loop protection.
  const loopLink = path.join(created.root, "materials", "loop-link");
  await fs.symlink(path.join(created.root, "materials"), loopLink, "dir");
  const stamp3 = (await workbench.projectStamp({ projectId: created.id })) as {
    stamp: string;
  };
  assert.notEqual(stamp3.stamp, stamp2.stamp);

  await fs.unlink(nestedFile);
  const stamp4 = (await workbench.projectStamp({ projectId: created.id })) as {
    stamp: string;
  };
  assert.notEqual(stamp4.stamp, stamp3.stamp);

  // Deep nesting (> 6 levels) must still invalidate projectStamp.
  const deepDir = path.join(
    created.root,
    "materials",
    "d1",
    "d2",
    "d3",
    "d4",
    "d5",
    "d6",
    "d7",
    "d8",
  );
  const deepFile = path.join(deepDir, "deep.png");
  await fs.mkdir(deepDir, { recursive: true });
  await fs.writeFile(deepFile, Buffer.from("deep-v1"));
  const stampDeep1 = (await workbench.projectStamp({
    projectId: created.id,
  })) as { stamp: string };
  assert.notEqual(stampDeep1.stamp, stamp4.stamp);
  await fs.writeFile(deepFile, Buffer.from("deep-v2-modified"));
  const stampDeep2 = (await workbench.projectStamp({
    projectId: created.id,
  })) as { stamp: string };
  assert.notEqual(stampDeep2.stamp, stampDeep1.stamp);

  // Exceeding old 2000-entry cap must stay deterministic when idle and invalidate when 2005th file mutates.
  const bulkDir = path.join(created.root, "materials", "bulk");
  await fs.mkdir(bulkDir, { recursive: true });
  for (let start = 0; start < 2005; start += 200) {
    const end = Math.min(2005, start + 200);
    await Promise.all(
      Array.from({ length: end - start }, (_, idx) => {
        const n = String(start + idx).padStart(4, "0");
        return fs.writeFile(path.join(bulkDir, `f-${n}.txt`), "a");
      }),
    );
  }
  const stampBulk1 = (await workbench.projectStamp({
    projectId: created.id,
  })) as { stamp: string };
  const stampBulkIdle = (await workbench.projectStamp({
    projectId: created.id,
  })) as { stamp: string };
  assert.equal(stampBulkIdle.stamp, stampBulk1.stamp);

  await fs.writeFile(path.join(bulkDir, "f-2004.txt"), "modified-2005th-entry");
  const stampBulk2 = (await workbench.projectStamp({
    projectId: created.id,
  })) as { stamp: string };
  assert.notEqual(stampBulk2.stamp, stampBulk1.stamp);
});

test("readZip rejects corrupt deflate streams cleanly without emitting unhandledRejection", async () => {
  const valid = await writeZip(
    new Map([
      [
        "bad.txt",
        new TextEncoder().encode("compressed payload for corruption check 123456"),
      ],
    ]),
  );
  const corrupted = new Uint8Array(valid);
  const view = new DataView(corrupted.buffer, corrupted.byteOffset, corrupted.byteLength);
  const method = view.getUint16(8, true);
  assert.equal(method, 8);
  const compSize = view.getUint32(18, true);
  const nameLen = view.getUint16(26, true);
  const extraLen = view.getUint16(28, true);
  const dataStart = 30 + nameLen + extraLen;
  assert.ok(compSize >= 4);
  for (let i = 0; i < compSize; i++) {
    corrupted[dataStart + i] = 0xff;
  }

  const unhandled: unknown[] = [];
  const onUnhandled = (reason: unknown) => {
    unhandled.push(reason);
  };
  process.on("unhandledRejection", onUnhandled);
  try {
    await assert.rejects(() => readZip(corrupted));
    await new Promise((resolve) => setTimeout(resolve, 25));
    assert.deepEqual(unhandled, []);
  } finally {
    process.off("unhandledRejection", onUnhandled);
  }
});
