import { test, type TestContext } from "node:test";
import assert from "node:assert/strict";
import fs from "node:fs/promises";
import path from "node:path";
import { randomUUID } from "node:crypto";
import { NodeHostPort } from "../src/shells/node-host.js";
import { WorkbenchHost } from "../src/shells/dsh/workbench-host.js";
import { KnowledgeBase } from "../src/core/kb/index.js";
import { knowledgeBasesRoot } from "../src/shells/knowledge-base-service.js";
import {
  areAllIdsSelected,
  buildKnowledgeCatalog,
  togglePageSelection,
  toggleSelectedId,
} from "../src/workbench/knowledge.js";
import { en, zh } from "../src/shells/dsh/client-locale.js";
import type { HealthReport, KbEntry } from "../src/core/kb/types.js";
import { readDshClientSources } from "./helpers/client-sources.js";

async function createSandbox(t: TestContext, prefix: string) {
  await fs.mkdir(".tmp", { recursive: true });
  const sandbox = await fs.mkdtemp(path.resolve(".tmp", `${prefix}-${randomUUID()}-`));
  const previousSealHome = process.env.SEAL_HOME;
  process.env.SEAL_HOME = path.join(sandbox, "seal-home");
  t.after(async () => {
    if (previousSealHome === undefined) delete process.env.SEAL_HOME;
    else process.env.SEAL_HOME = previousSealHome;
    await fs.rm(sandbox, { recursive: true, force: true });
  });
  return sandbox;
}

test("kb batch operations: batchSetPolicy partial patch, deduplication, fail-closed, and HMAC preservation", async (t) => {
  await createSandbox(t, "kb-batch-policy");
  const host = new NodeHostPort();
  const kb = new KnowledgeBase(host, knowledgeBasesRoot());
  const vault = await kb.createVault({ vaultId: "batch-policy-vault", name: "批量策略测试库" });
  await kb.save(vault.vaultId, { action: "update", kind: "subject", fields: { legalName: "甲测试有限公司" } }, "human");

  const r1 = await kb.save(
    vault.vaultId,
    {
      action: "create",
      kind: "record",
      fields: { type: "资质证书", title: "资质A", holder: "甲测试有限公司", number: "A-001", validUntil: "2030-01-01" },
      body: "资质A说明",
    },
    "human",
  );
  await kb.verify(vault.vaultId, "record", r1.id);
  const r2 = await kb.save(
    vault.vaultId,
    {
      action: "create",
      kind: "record",
      fields: { type: "资质证书", title: "资质B", holder: "甲测试有限公司", number: "B-002", validUntil: "2030-01-01" },
      body: "资质B说明",
    },
    "human",
  );

  const m1 = await kb.save(
    vault.vaultId,
    { action: "create", kind: "material", fields: { title: "素材一" }, body: "正文一" },
    "human",
  );
  const m2 = await kb.save(
    vault.vaultId,
    { action: "create", kind: "material", fields: { title: "素材二" }, body: "正文二" },
    "human",
  );
  // Pre-seed m1 with verbatim + applyWhen to verify partial patch preserves existing policy fields
  await kb.setPolicy(vault.vaultId, "material", m1.id, {
    inclusion: "on_demand",
    reuseMode: "verbatim",
    applyWhen: "涉及防爆设备时",
  });

  // 1) Deduplicated partial batch policy update: sets inclusion="always" without wiping m1.reuseMode / applyWhen
  const policyRes = await kb.batchSetPolicy(
    vault.vaultId,
    [
      { kind: "record", id: r1.id },
      { kind: "record", id: r1.id }, // duplicate ignored cleanly
      { kind: "material", id: m1.id },
      { kind: "material", id: m2.id },
    ],
    { inclusion: "always" },
  );
  assert.equal(policyRes.updated, 3);

  const reloadedR1 = await kb.get(vault.vaultId, "record", r1.id);
  assert.equal(reloadedR1.verified, true, "verified HMAC must remain intact after batchSetPolicy");
  assert.equal(reloadedR1.fields.inclusion, "always");

  const reloadedM1 = await kb.get(vault.vaultId, "material", m1.id);
  assert.equal(reloadedM1.fields.inclusion, "always");
  assert.equal(reloadedM1.fields.reuseMode, "verbatim");
  assert.equal(reloadedM1.fields.applyWhen, "涉及防爆设备时");

  // 2) Material-only batch reuseMode update preserves inclusion="always"
  const reuseRes = await kb.batchSetPolicy(
    vault.vaultId,
    [
      { kind: "material", id: m1.id },
      { kind: "material", id: m2.id },
    ],
    { reuseMode: "verbatim" },
  );
  assert.equal(reuseRes.updated, 2);
  const reloadedM2 = await kb.get(vault.vaultId, "material", m2.id);
  assert.equal(reloadedM2.fields.inclusion, "always");
  assert.equal(reloadedM2.fields.reuseMode, "verbatim");

  // 3) Negative control: record + verbatim rejected BEFORE any writes
  await assert.rejects(
    kb.batchSetPolicy(
      vault.vaultId,
      [
        { kind: "material", id: m1.id },
        { kind: "record", id: r2.id },
      ],
      { inclusion: "on_demand", reuseMode: "verbatim" },
    ),
    /原文照搬/,
  );
  assert.equal((await kb.get(vault.vaultId, "material", m1.id)).fields.inclusion, "always");

  // 4) Negative control: missing ID rejects whole batch atomically (r2 stays untouched)
  await assert.rejects(
    kb.batchSetPolicy(
      vault.vaultId,
      [
        { kind: "record", id: r2.id },
        { kind: "record", id: "missing-rec-id" },
      ],
      { inclusion: "always" },
    ),
    /不存在/,
  );
  assert.equal((await kb.get(vault.vaultId, "record", r2.id)).fields.inclusion, undefined);

  // Audit log records batch_set_policy with actor=human
  const log = await host.readText(path.join(kb.vaultRoot(vault.vaultId), "log.jsonl"));
  assert.match(log, /"actor":"human".*"action":"batch_set_policy"/);
});

test("kb batch operations: batchVerify atomic HMAC signing and fail-closed on missing record", async (t) => {
  await createSandbox(t, "kb-batch-verify");
  const host = new NodeHostPort();
  const kb = new KnowledgeBase(host, knowledgeBasesRoot());
  const vault = await kb.createVault({ vaultId: "batch-verify-vault", name: "批量核实测试库" });
  await kb.save(vault.vaultId, { action: "update", kind: "subject", fields: { legalName: "乙测试有限公司" } }, "human");
  await kb.verify(vault.vaultId, "subject", "subject", ["legalName"]);

  const recs = [];
  for (let i = 1; i <= 3; i++) {
    recs.push(
      await kb.save(
        vault.vaultId,
        {
          action: "create",
          kind: "record",
          fields: { type: "认证证书", title: `证书${i}`, holder: "乙测试有限公司", number: `CERT-${i}`, validUntil: "2030-06-30" },
          body: `正文${i}`,
        },
        "human",
      ),
    );
  }

  // Negative control: fails cleanly when any ID is missing without verifying earlier IDs
  await assert.rejects(kb.batchVerify(vault.vaultId, [recs[0].id, "no-such-id"]), /不存在/);
  assert.equal((await kb.get(vault.vaultId, "record", recs[0].id)).verified, false);

  // Negative control: fail-closed immediately when HostPort lacks atomic writeFiles
  const rawBytesBefore = await fs.readFile(path.join(knowledgeBasesRoot(), vault.vaultId, "records", `${recs[0].id}.md`), "utf8");
  const logBefore = await fs.readFile(path.join(knowledgeBasesRoot(), vault.vaultId, "log.jsonl"), "utf8");
  const partialHost = new NodeHostPort();
  (partialHost as unknown as { writeFiles?: unknown }).writeFiles = undefined;
  let writesAttempted = 0;
  const origWriteText = partialHost.writeText.bind(partialHost);
  partialHost.writeText = async (filePath, content) => {
    writesAttempted++;
    return origWriteText(filePath, content);
  };
  partialHost.writeBytes = async () => {
    writesAttempted++;
    throw new Error("simulated mid-batch I/O failure");
  };
  const unsafeKb = new KnowledgeBase(partialHost, knowledgeBasesRoot());
  await assert.rejects(
    unsafeKb.batchSetPolicy(vault.vaultId, [{ kind: "record", id: recs[0].id }, { kind: "record", id: recs[1].id }], { inclusion: "always" }),
    /HostPort\.writeFiles|原子多文件写入/,
  );
  await assert.rejects(
    unsafeKb.batchVerify(vault.vaultId, [recs[0].id, recs[1].id]),
    /HostPort\.writeFiles|原子多文件写入/,
  );
  assert.equal(writesAttempted, 0);
  assert.equal(await fs.readFile(path.join(knowledgeBasesRoot(), vault.vaultId, "records", `${recs[0].id}.md`), "utf8"), rawBytesBefore);
  assert.equal(await fs.readFile(path.join(knowledgeBasesRoot(), vault.vaultId, "log.jsonl"), "utf8"), logBefore);

  // Batch verify with duplicate ID
  const verifyRes = await kb.batchVerify(vault.vaultId, [recs[0].id, recs[1].id, recs[2].id, recs[1].id]);
  assert.equal(verifyRes.verified, 3);

  for (const rec of recs) {
    const loaded = await kb.get(vault.vaultId, "record", rec.id);
    assert.equal(loaded.verified, true);
    assert.deepEqual(loaded.issues, []);
  }
  const health = await kb.health(vault.vaultId, "2026-12-01", { checkImages: "none" });
  assert.equal(
    health.issues.filter((i) => i.code === "record_unverified" || i.code === "verification_invalid").length,
    0,
  );
});

test("workbench knowledge: catalog matchedIds spans pages & pure selection helpers behave deterministically", () => {
  const makeRec = (idx: number): HealthReport["records"][number] => ({
    id: `rec-${idx}`,
    kind: "record",
    fields: { type: "资质证书", title: `证书 ${idx}` },
    body: "",
    verified: idx % 2 === 0,
    verifiedFields: [],
    issues: [],
    validity: "valid",
    subject: "self",
  });
  const records = Array.from({ length: 30 }, (_, i) => makeRec(i + 1));
  const materials: KbEntry[] = [];

  const page1 = buildKnowledgeCatalog({
    records,
    materials,
    issues: [],
    kind: "record",
    verified: "no",
    offset: 0,
    limit: 10,
  });
  assert.equal(page1.count, 15);
  assert.equal(page1.items.length, 10);
  assert.equal(page1.matchedIds.length, 15);
  assert.equal(page1.matchedIds[0], "rec-1");
  assert.equal(page1.matchedIds.at(-1), "rec-29");

  let sel = new Set<string>();
  sel = toggleSelectedId(sel, "rec-1");
  assert.equal(sel.has("rec-1"), true);
  assert.equal(areAllIdsSelected(sel, ["rec-1", "rec-3"]), false);

  const pageIds = page1.items.map((item) => item.id);
  sel = togglePageSelection(sel, pageIds);
  assert.equal(areAllIdsSelected(sel, pageIds), true);
  assert.equal(sel.size, 10);

  // Toggling page again removes all page IDs while preserving IDs outside current page
  sel = toggleSelectedId(sel, "rec-29");
  sel = togglePageSelection(sel, pageIds);
  assert.equal(sel.has("rec-1"), false);
  assert.equal(sel.has("rec-29"), true);
  assert.equal(sel.size, 1);
});

test("workbench-host & client wiring: batch_set_policy and batch_verify endpoints and i18n keys", async (t) => {
  await createSandbox(t, "kb-host-batch");
  const host = new NodeHostPort();
  const service = new WorkbenchHost(host);
  const kb = new KnowledgeBase(host, knowledgeBasesRoot());
  const vault = await kb.createVault({ vaultId: "wb-batch-vault", name: "工作台批量操作库" });
  const rec1 = await kb.save(
    vault.vaultId,
    { action: "create", kind: "record", fields: { type: "资质证书", title: "证照1" }, body: "" },
    "human",
  );
  const mat1 = await kb.save(
    vault.vaultId,
    { action: "create", kind: "material", fields: { title: "技术章节" }, body: "内容" },
    "human",
  );

  await assert.rejects(
    service.kb({
      action: "batch_set_policy",
      vaultId: vault.vaultId,
      items: [{ kind: "record", id: rec1.id }],
      policy: { reuseMode: "verbatim" },
    }),
    /原文照搬/,
  );

  const resPolicy = (await service.kb({
    action: "batch_set_policy",
    vaultId: vault.vaultId,
    items: [
      { kind: "record", id: rec1.id },
      { kind: "material", id: mat1.id },
    ],
    policy: { inclusion: "always" },
  })) as { updated: number };
  assert.equal(resPolicy.updated, 2);

  const resVerify = (await service.kb({
    action: "batch_verify",
    vaultId: vault.vaultId,
    ids: [rec1.id],
  })) as { verified: number };
  assert.equal(resVerify.verified, 1);
  assert.equal((await kb.get(vault.vaultId, "record", rec1.id)).verified, true);

  const clientSrc = await readDshClientSources();
  assert.match(clientSrc, /action:\s*"batch_set_policy"/);
  assert.match(clientSrc, /action:\s*"batch_verify"/);
  assert.deepEqual(Object.keys(zh).sort(), Object.keys(en).sort());
});
