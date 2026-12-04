import { test, type TestContext } from "node:test";
import assert from "node:assert/strict";
import fs from "node:fs/promises";
import path from "node:path";
import { randomUUID } from "node:crypto";
import { NodeHostPort } from "../src/shells/node-host.js";
import {
  WorkbenchHost,
  registerWorkbenchRoutes,
} from "../src/shells/dsh/workbench-host.js";
import { runProject } from "../src/shells/cli/project-v2.js";
import { KnowledgeBase } from "../src/core/kb/index.js";
import { knowledgeBasesRoot } from "../src/shells/knowledge-base-service.js";
import { writeZip } from "../src/core/docx/zip.js";
import type { HealthIssue, HealthReport, KbEntry } from "../src/core/kb/types.js";
import type { OutlineDocument } from "../src/core/bid/outline.js";
import {
  buildKnowledgeCatalog,
  formatHealthIssueMessage,
  kbFieldLabel,
} from "../src/workbench/knowledge.js";
import { buildOutlineView } from "../src/workbench/outline.js";
import { zh, en } from "../src/shells/dsh/client-locale.js";
import { readDshClientSources } from "./helpers/client-sources.js";

const enc = new TextEncoder();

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

async function buildDocx(bodyXml: string): Promise<Uint8Array> {
  return writeZip(
    new Map([
      [
        "[Content_Types].xml",
        enc.encode(
          '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="xml" ContentType="application/xml"/><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/></Types>',
        ),
      ],
      [
        "word/document.xml",
        enc.encode(
          `<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body>${bodyXml}<w:sectPr/></w:body></w:document>`,
        ),
      ],
      [
        "word/_rels/document.xml.rels",
        enc.encode(
          '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"></Relationships>',
        ),
      ],
    ]),
  );
}

function registerTestRoutes(service: WorkbenchHost) {
  const routes: Array<{
    path: string;
    methods: string[];
    fetch(request: Request): Promise<Response>;
  }> = [];
  registerWorkbenchRoutes(
    {
      fetch: {
        register(route) {
          routes.push(route);
          return async () => {};
        },
      },
    },
    service,
  );
  return {
    actionRoute: routes.find((r) => r.path === "/api/seal/action")!,
  };
}

function makeMaterial(id: string, overrides: Partial<KbEntry> = {}): KbEntry {
  return {
    id,
    kind: "material",
    fields: { title: id },
    body: "",
    verified: false,
    verifiedFields: [],
    issues: [],
    ...overrides,
  };
}

test("slice2b view models: buildKnowledgeCatalog policy projection/filters, buildOutlineView mandatoryKb, and health formatting", () => {
  const records: HealthReport["records"] = [
    {
      id: "r-always",
      kind: "record" as const,
      fields: {
        type: "营业执照",
        title: "营业执照",
        inclusion: "always",
        applyWhen: "任何投标均需附带",
      },
      body: "",
      verified: true,
      verifiedFields: ["title"],
      issues: [],
      validity: "valid" as const,
      subject: "self" as const,
    },
    {
      id: "r-od",
      kind: "record" as const,
      fields: { type: "资质证书", title: "普通资质" },
      body: "",
      verified: false,
      verifiedFields: [],
      issues: [],
      validity: "unknown" as const,
      subject: "self" as const,
    },
  ];
  const materials = [
    makeMaterial("m-verbatim", {
      fields: {
        title: "强制原文母本",
        inclusion: "always",
        reuseMode: "verbatim",
        applyWhen: "技术响应必须原样放入",
      },
    }),
    makeMaterial("m-adapt", {
      fields: { title: "参考方案段落" },
    }),
  ];
  const issues: HealthIssue[] = [
    {
      code: "policy_invalid",
      kind: "material",
      id: "m-broken",
      field: "inclusion",
      message: "策略字段 inclusion 无效",
    },
  ];

  const allCatalog = buildKnowledgeCatalog({ records, materials, issues });
  const byId = new Map(allCatalog.items.map((item) => [item.id, item]));
  assert.deepEqual(byId.get("r-always")?.policy, {
    inclusion: "always",
    reuseMode: "adapt",
    applyWhen: "任何投标均需附带",
  });
  assert.deepEqual(byId.get("m-verbatim")?.policy, {
    inclusion: "always",
    reuseMode: "verbatim",
    applyWhen: "技术响应必须原样放入",
  });
  assert.deepEqual(byId.get("m-adapt")?.policy, {
    inclusion: "on_demand",
    reuseMode: "adapt",
  });

  const alwaysOnly = buildKnowledgeCatalog({
    records,
    materials,
    issues,
    inclusion: "always",
  });
  assert.deepEqual(alwaysOnly.items.map((i) => i.id), ["r-always", "m-verbatim"]);

  const verbatimOnly = buildKnowledgeCatalog({
    records,
    materials,
    issues,
    kind: "material",
    reuseMode: "verbatim",
  });
  assert.deepEqual(verbatimOnly.items.map((i) => i.id), ["m-verbatim"]);

  assert.equal(kbFieldLabel("inclusion", "zh"), "默认是否附带");
  assert.equal(kbFieldLabel("reuseMode", "en"), "Reuse mode");
  assert.equal(kbFieldLabel("applyWhen", "en"), "Apply condition");
  assert.equal(
    formatHealthIssueMessage(issues[0], "zh"),
    "策略字段 inclusion 无效",
  );
  assert.equal(
    formatHealthIssueMessage(
      { code: "policy_invalid", message: "" },
      "en",
    ),
    "Knowledge base policy field is invalid",
  );

  // buildOutlineView mandatoryKb status projection (included:false binding must NOT mark bound)
  const outline: OutlineDocument = {
    format: "seal-outline-1",
    volumes: [{ name: "main", tender: "tender/1.docx", ranges: [{ from: "p:0", to: "p:1" }] }],
    nodes: [
      {
        id: "n-1",
        volume: "main",
        parentId: null,
        level: 1,
        title: "一、资质文件",
        kind: "attachment",
        included: true,
        evidence: [{ source: "kb", ref: "r-always" }],
      },
      {
        id: "n-2",
        volume: "main",
        parentId: null,
        level: 1,
        title: "二、被排除章节",
        kind: "authored",
        included: false,
        evidence: [{ source: "kb", ref: "m-verbatim" }],
      },
    ],
  };

  const view = buildOutlineView({
    outlineState: { kind: "value", outline },
    confirmationStatus: "unconfirmed",
    mandatoryKbEntries: [
      {
        id: "r-always",
        kind: "record",
        title: "营业执照",
        policy: { inclusion: "always", reuseMode: "adapt" },
        entryDigest: "d1",
        eligible: true,
      },
      {
        id: "m-verbatim",
        kind: "material",
        title: "强制原文母本",
        policy: { inclusion: "always", reuseMode: "verbatim", applyWhen: "技术必附" },
        entryDigest: "d2",
        eligible: true,
      },
      {
        id: "r-excluded",
        kind: "record",
        title: "专项证书",
        policy: { inclusion: "always", reuseMode: "adapt" },
        entryDigest: "d3",
        eligible: false,
        ineligibleReason: "证据在截标日已过期",
      },
      {
        id: "r-expired",
        kind: "record",
        title: "已过期必放证",
        policy: { inclusion: "always", reuseMode: "adapt" },
        entryDigest: "d4",
        eligible: false,
        ineligibleReason: "证据在截标日已过期",
      },
    ],
    kbExclusions: [
      {
        kbId: "r-excluded",
        kind: "record",
        entryDigest: "d3",
        vaultId: "v1",
        deadline: "2027-08-01",
        reason: "本标无需此专项",
        excludedAt: "2026-12-01T00:00:00Z",
        authorization: {
          payload: {
            kind: "kb_exclude",
            project: "/tmp/p",
            item: "r-excluded",
            fingerprint: "fp",
          },
          signature: "aa",
        },
      },
    ],
    validExcludedKbIds: new Set(["r-excluded"]),
  });

  assert.equal(view.kind, "value");
  const mMap = new Map(view.mandatoryKb.map((m) => [m.id, m]));
  assert.equal(mMap.get("r-always")?.status, "bound");
  assert.deepEqual(mMap.get("r-always")?.boundNodeIds, ["n-1"]);
  assert.equal(mMap.get("m-verbatim")?.status, "missing");
  assert.equal(mMap.get("r-excluded")?.status, "excluded");
  assert.equal(mMap.get("r-excluded")?.exclusionReason, "本标无需此专项");
  assert.equal(mMap.get("r-expired")?.status, "ineligible");

  // Enabled binding must take precedence over stale/prior exclusion in buildOutlineView
  const boundOverridesExcludedView = buildOutlineView({
    outlineState: { kind: "value", outline },
    confirmationStatus: "unconfirmed",
    mandatoryKbEntries: [
      {
        id: "r-always",
        kind: "record",
        title: "营业执照",
        policy: { inclusion: "always", reuseMode: "adapt" },
        entryDigest: "d1",
        eligible: true,
      },
    ],
    kbExclusions: [
      {
        kbId: "r-always",
        kind: "record",
        entryDigest: "d1",
        vaultId: "v1",
        deadline: "2027-08-01",
        reason: "旧排除原因不应覆盖已绑定启用章节",
        excludedAt: "2026-12-01T00:00:00Z",
        authorization: {
          payload: {
            kind: "kb_exclude",
            project: "/tmp/p",
            item: "r-always",
            fingerprint: "fp",
          },
          signature: "aa",
        },
      },
    ],
    validExcludedKbIds: new Set(["r-always"]),
  });
  const conflictItem = boundOverridesExcludedView.mandatoryKb.find((m) => m.id === "r-always");
  assert.equal(conflictItem?.status, "bound");
  assert.equal(conflictItem?.exclusionReason, undefined);
});

test("slice2b WorkbenchHost: kb(set_policy), catalog filtering, outline_exclude_kb & outline_restore_kb with C17 loop", async (t) => {
  const sandbox = await createSandbox(t, "slice2b-host");
  const host = new NodeHostPort();
  const service = new WorkbenchHost(host);
  const { actionRoute } = registerTestRoutes(service);

  const callAction = async (body: Record<string, unknown>) => {
    const res = await actionRoute.fetch(
      new Request("http://local/api/seal/action", {
        method: "POST",
        headers: { "content-type": "application/json" },
        body: JSON.stringify(body),
      }),
    );
    return { status: res.status, data: await res.json() };
  };

  const kb = new KnowledgeBase(host, knowledgeBasesRoot());
  const vault = await kb.createVault({ vaultId: "wb-policy-vault", name: "工作台策略库" });
  await kb.save(
    vault.vaultId,
    {
      action: "update",
      kind: "subject",
      fields: { legalName: "启航实业有限公司" },
    },
    "human",
  );

  const rec = await kb.save(
    vault.vaultId,
    {
      action: "create",
      kind: "record",
      fields: {
        type: "资质证书",
        title: "安全生产许可证",
        holder: "启航实业有限公司",
        number: "AQ-888",
        validUntil: "2029-12-31",
      },
      body: "许可证正本信息",
    },
    "human",
  );
  await kb.verify(vault.vaultId, "record", rec.id);

  const expiredRec = await kb.save(
    vault.vaultId,
    {
      action: "create",
      kind: "record",
      fields: {
        type: "认证证书",
        title: "旧版质量认证",
        holder: "启航实业有限公司",
        number: "OLD-999",
        validUntil: "2025-01-01",
      },
      body: "",
    },
    "human",
  );
  await kb.verify(vault.vaultId, "record", expiredRec.id);

  const mat = await kb.save(
    vault.vaultId,
    {
      action: "create",
      kind: "material",
      fields: { title: "服务响应母本" },
      body: "我方承诺在____小时内到达现场，联系方：【项目部】。",
    },
    "human",
  );

  // 1) Detail & revision check on record, set_policy preserves verified HMAC
  const recDetail = (await service.kb({
    action: "detail",
    vaultId: vault.vaultId,
    kind: "record",
    id: rec.id,
  })) as { entry: KbEntry; revision: string };
  assert.equal(recDetail.entry.verified, true);

  // Record cannot use verbatim
  await assert.rejects(
    service.kb({
      action: "set_policy",
      vaultId: vault.vaultId,
      kind: "record",
      id: rec.id,
      revision: recDetail.revision,
      policy: { inclusion: "always", reuseMode: "verbatim" },
    }),
    /原文照搬/,
  );

  // Stale revision rejected
  await assert.rejects(
    service.kb({
      action: "set_policy",
      vaultId: vault.vaultId,
      kind: "record",
      id: rec.id,
      revision: "0".repeat(64),
      policy: { inclusion: "always" },
    }),
    /版本冲突/,
  );

  const recPolicyRes = (await service.kb({
    action: "set_policy",
    vaultId: vault.vaultId,
    kind: "record",
    id: rec.id,
    revision: recDetail.revision,
    policy: {
      inclusion: "always",
      reuseMode: "adapt",
      applyWhen: "工程或安装类项目必填",
    },
  })) as { entry: KbEntry; revision: string };
  assert.equal(recPolicyRes.entry.verified, true, "verified HMAC must survive set_policy");
  assert.equal(recPolicyRes.entry.fields.inclusion, "always");

  // Human free-text save still blocks changing policy fields directly
  await assert.rejects(
    service.kb({
      action: "save",
      vaultId: vault.vaultId,
      revision: recPolicyRes.revision,
      data: {
        action: "update",
        kind: "record",
        id: rec.id,
        fields: { ...recPolicyRes.entry.fields, inclusion: "on_demand" },
        body: recPolicyRes.entry.body,
      },
    }),
    /策略字段/,
  );

  // Set expiredRec as always via HTTP action route
  const expDetail = (await service.kb({
    action: "detail",
    vaultId: vault.vaultId,
    kind: "record",
    id: expiredRec.id,
  })) as { revision: string };
  const expHttp = await callAction({
    operation: "kb",
    action: "set_policy",
    vaultId: vault.vaultId,
    kind: "record",
    id: expiredRec.id,
    revision: expDetail.revision,
    policy: { inclusion: "always" },
  });
  assert.equal(expHttp.status, 200);

  // Set material as always + verbatim via HTTP action route
  const matDetail = (await service.kb({
    action: "detail",
    vaultId: vault.vaultId,
    kind: "material",
    id: mat.id,
  })) as { revision: string };
  const matHttp = await callAction({
    operation: "kb",
    action: "set_policy",
    vaultId: vault.vaultId,
    kind: "material",
    id: mat.id,
    revision: matDetail.revision,
    policy: {
      inclusion: "always",
      reuseMode: "verbatim",
      applyWhen: "售后服务章节必须原样放入",
    },
  });
  assert.equal(matHttp.status, 200);

  // Catalog filters via WorkbenchHost.kb
  const alwaysCatalog = (await service.kb({
    action: "catalog",
    vaultId: vault.vaultId,
    inclusion: "always",
  })) as { items: Array<{ id: string; policy: { inclusion: string; reuseMode: string } }> };
  assert.deepEqual(
    alwaysCatalog.items.map((i) => i.id).sort(),
    [expiredRec.id, mat.id, rec.id].sort(),
  );
  const verbatimCatalog = (await service.kb({
    action: "catalog",
    vaultId: vault.vaultId,
    kind: "material",
    reuseMode: "verbatim",
  })) as { items: Array<{ id: string }> };
  assert.deepEqual(verbatimCatalog.items.map((i) => i.id), [mat.id]);

  // 2) Project + outline_exclude_kb / outline_restore_kb + C17 verification
  const tenderPath = path.join(sandbox, "tender.docx");
  await fs.writeFile(
    tenderPath,
    await buildDocx(
      "<w:p><w:r><w:t>一、资质证明</w:t></w:r></w:p><w:p><w:r><w:t>二、售后服务</w:t></w:r></w:p>",
    ),
  );
  const created = await service.create({
    name: "工作台必放排除测试",
    deadline: "2027-08-01",
    vaultId: vault.vaultId,
    workflowMode: "outline_first",
    files: [tenderPath],
  });
  const projectId = (created as { id: string }).id;
  const projectRoot = path.join(process.env.SEAL_HOME!, "projects", projectId);

  const firstOutline = (await service.outlineGet({ projectId })) as {
    revision: string;
  };
  await service.outlineSave({
    projectId,
    expectedRevision: firstOutline.revision,
    volumes: [{ name: "main", tender: "tender/1.docx", ranges: [{ from: "p:0", to: "p:1" }] }],
    nodes: [
      {
        id: "n-1",
        volume: "main",
        parentId: null,
        level: 1,
        title: "一、资质证明",
        kind: "attachment",
        included: true,
        evidence: [{ source: "kb", ref: rec.id }],
      },
      {
        id: "n-2",
        volume: "main",
        parentId: null,
        level: 1,
        title: "二、售后服务",
        kind: "authored",
        included: true,
      },
    ],
  });

  const outlineBefore = (await service.outlineGet({ projectId })) as {
    revision: string;
    view: {
      mandatoryKb: Array<{ id: string; status: string; ineligibleReason?: string }>;
      c17Issues: Array<{ kind: string; ref?: string }>;
    };
    mandatoryKbEntries: Array<{ id: string }>;
  };
  const beforeMap = new Map(outlineBefore.view.mandatoryKb.map((m) => [m.id, m]));
  assert.equal(beforeMap.get(rec.id)?.status, "bound");
  assert.equal(beforeMap.get(mat.id)?.status, "missing");
  assert.equal(beforeMap.get(expiredRec.id)?.status, "ineligible");
  assert.ok(outlineBefore.view.c17Issues.some((i) => i.ref === expiredRec.id));
  assert.ok(outlineBefore.view.c17Issues.some((i) => i.ref === mat.id));

  // Security & validation guards on outlineExcludeKb
  for (const forbiddenKey of ["signature", "authorization", "entryDigest", "excludedAt", "kind", "__sealSig"]) {
    const res = await callAction({
      operation: "outline_exclude_kb",
      projectId,
      expectedRevision: outlineBefore.revision,
      kbId: expiredRec.id,
      reason: "尝试注入字段",
      [forbiddenKey]: "tamper",
    });
    assert.equal(res.status, 400);
  }
  await assert.rejects(
    service.outlineExcludeKb({
      projectId,
      expectedRevision: outlineBefore.revision,
      kbId: expiredRec.id,
      reason: "   ",
    }),
    /排除原因不能为空/,
  );
  await assert.rejects(
    service.outlineExcludeKb({
      projectId,
      expectedRevision: outlineBefore.revision,
      kbId: "not-mandatory",
      reason: "无效条目",
    }),
    /不在「必须放入」清单中/,
  );
  await assert.rejects(
    service.outlineExcludeKb({
      projectId,
      expectedRevision: "bad-revision",
      kbId: expiredRec.id,
      reason: "版本冲突",
    }),
    /版本冲突/,
  );
  // Excluding a mandatory entry still bound to an enabled outline node must fail
  await assert.rejects(
    service.outlineExcludeKb({
      projectId,
      expectedRevision: outlineBefore.revision,
      kbId: rec.id,
      reason: "尝试直接排除已绑定条目",
    }),
    /已挂载到启用章节/,
  );

  // Exclude expiredRec and mat cleanly via HTTP /api/seal/action route
  const ex1 = await callAction({
    operation: "outline_exclude_kb",
    projectId,
    expectedRevision: outlineBefore.revision,
    kbId: expiredRec.id,
    reason: "本项目无需旧版质量认证",
  });
  assert.equal(ex1.status, 200);
  const revAfterEx1 = (ex1.data as { revision: string }).revision;

  const ex2 = await callAction({
    operation: "outline_exclude_kb",
    projectId,
    expectedRevision: revAfterEx1,
    kbId: mat.id,
    reason: "招标文件无售后条款要求",
  });
  assert.equal(ex2.status, 200);

  const outlineExcluded = ex2.data as {
    revision: string;
    view: {
      mandatoryKb: Array<{ id: string; status: string; exclusionReason?: string }>;
      c17Issues: Array<{ kind: string; ref?: string }>;
    };
    kbExclusions: Array<{ kbId: string; reason: string }>;
    validExcludedKbIds: string[];
  };
  const exMap = new Map(outlineExcluded.view.mandatoryKb.map((m) => [m.id, m]));
  assert.equal(exMap.get(expiredRec.id)?.status, "excluded");
  assert.equal(exMap.get(expiredRec.id)?.exclusionReason, "本项目无需旧版质量认证");
  assert.equal(exMap.get(mat.id)?.status, "excluded");
  assert.deepEqual(
    outlineExcluded.validExcludedKbIds.sort(),
    [expiredRec.id, mat.id].sort(),
  );
  assert.equal(
    outlineExcluded.view.c17Issues.some(
      (i) => i.kind === "missing_mandatory_kb" && (i.ref === expiredRec.id || i.ref === mat.id),
    ),
    false,
    "C17 missing_mandatory_kb must clear once excluded in WorkbenchHost",
  );

  // Verify anchor sealed cleanly
  const ledgerDisk = JSON.parse(await fs.readFile(path.join(projectRoot, "ledger.json"), "utf8"));
  const anchorPath = await host.ledgerAnchorPath!(projectRoot, false);
  const anchorDisk = JSON.parse(await fs.readFile(anchorPath, "utf8"));
  assert.deepEqual(anchorDisk, ledgerDisk.integrity);

  // Restore mat via HTTP route -> C17 obligation immediately returns!
  const restoreRes = await callAction({
    operation: "outline_restore_kb",
    projectId,
    expectedRevision: outlineExcluded.revision,
    kbId: mat.id,
  });
  assert.equal(restoreRes.status, 200);
  const restoredData = restoreRes.data as typeof outlineExcluded;
  assert.equal(
    restoredData.view.mandatoryKb.find((m) => m.id === mat.id)?.status,
    "missing",
  );
  assert.ok(
    restoredData.view.c17Issues.some((i) => i.kind === "missing_mandatory_kb" && i.ref === mat.id),
  );

  // Restoring a non-excluded entry rejects cleanly
  await assert.rejects(
    service.outlineRestoreKb({
      projectId,
      expectedRevision: restoredData.revision,
      kbId: mat.id,
    }),
    /未被排除/,
  );

  // Also check CLI project check sees exclusion for expiredRec active and mat missing
  const cliCheck = (await runProject(host, [
    "check",
    "--project",
    projectRoot,
    "--group",
    "C17",
  ])) as { outline?: Array<{ kind: string; ref?: string }> };
  assert.equal(
    (cliCheck.outline ?? []).some((i) => i.ref === expiredRec.id),
    false,
  );
  assert.ok((cliCheck.outline ?? []).some((i) => i.ref === mat.id));

  // Unbinding rec.id from enabled node allows outlineExcludeKb, and restore returns it to missing
  const unboundOutline = (await service.outlineSave({
    projectId,
    expectedRevision: restoredData.revision,
    volumes: [{ name: "main", tender: "tender/1.docx", ranges: [{ from: "p:0", to: "p:1" }] }],
    nodes: [
      {
        id: "n-1",
        volume: "main",
        parentId: null,
        level: 1,
        title: "一、资质证明",
        kind: "attachment",
        included: true,
        evidence: [],
      },
      {
        id: "n-2",
        volume: "main",
        parentId: null,
        level: 1,
        title: "二、售后服务",
        kind: "authored",
        included: true,
      },
    ],
  })) as { revision: string; view: { mandatoryKb: Array<{ id: string; status: string }> } };
  assert.equal(unboundOutline.view.mandatoryKb.find((m) => m.id === rec.id)?.status, "missing");

  const exRec = (await service.outlineExcludeKb({
    projectId,
    expectedRevision: unboundOutline.revision,
    kbId: rec.id,
    reason: "解除绑定后在本标排除",
  })) as { revision: string; view: { mandatoryKb: Array<{ id: string; status: string }> } };
  assert.equal(exRec.view.mandatoryKb.find((m) => m.id === rec.id)?.status, "excluded");

  const restoredRec = (await service.outlineRestoreKb({
    projectId,
    expectedRevision: exRec.revision,
    kbId: rec.id,
  })) as { view: { mandatoryKb: Array<{ id: string; status: string }> } };
  assert.equal(restoredRec.view.mandatoryKb.find((m) => m.id === rec.id)?.status, "missing");
});

test("slice2b locale & client wiring: zh/en keys match and client exposes policy & exclusion controls", async () => {
  const zhKeys = Object.keys(zh).sort();
  const enKeys = Object.keys(en).sort();
  assert.deepEqual(enKeys, zhKeys);
  for (const key of zhKeys) {
    assert.ok(zh[key as keyof typeof zh].trim().length > 0, `zh.${key}`);
    assert.ok(en[key as keyof typeof en].trim().length > 0, `en.${key}`);
  }

  const clientSrc = await readDshClientSources();
  assert.match(clientSrc, /action:\s*"set_policy"/);
  assert.match(clientSrc, /"outline_exclude_kb"/);
  assert.match(clientSrc, /"outline_restore_kb"/);
  assert.match(clientSrc, /onlyAlways/);
  assert.match(clientSrc, /onlyVerbatim/);
  assert.match(clientSrc, /mandatoryKbTitle/);
  assert.match(clientSrc, /mandatoryKbUnhandledCount/);
});
