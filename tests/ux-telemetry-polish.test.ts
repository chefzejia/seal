import { test, type TestContext } from "node:test";
import assert from "node:assert/strict";
import fs from "node:fs/promises";
import path from "node:path";
import { randomUUID } from "node:crypto";
import { emptyResults } from "../src/core/bid/report.js";
import { writeZip } from "../src/core/docx/zip.js";
import { KnowledgeBase } from "../src/core/kb/index.js";
import { SEAL_BID_SKILL } from "../src/shells/dsh/seal-bid-skill.js";
import { buildProjectToolDefinitions } from "../src/shells/dsh/project-tool-defs.js";
import { zh, en } from "../src/shells/dsh/client-locale.js";
import { createProjectViews } from "../src/shells/dsh/client/projects.js";
import type { ClientRuntime, Overview } from "../src/shells/dsh/client/types.js";
import { WorkbenchHost } from "../src/shells/dsh/workbench-host.js";
import { NodeHostPort } from "../src/shells/node-host.js";
import { knowledgeBasesRoot } from "../src/shells/knowledge-base-service.js";
import { runProject } from "../src/shells/cli/project.js";
import {
  buildMandatoryKbMountPrompt,
  type MandatoryKbStatusItem,
} from "../src/workbench/outline.js";
import {
  buildAiContinuationSummary,
  isSessionBusy,
  reviewItems,
} from "../src/workbench/review.js";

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

test("reviewItems enriches C12 and C14 cards with distinct requirement IDs, kinds, and text without adding modify", () => {
  const results = emptyResults();
  results.C12 = [
    { id: "R05", reason: "必须响应的要求没有响应位置" },
    { id: "R06", reason: "必须响应的要求没有响应位置" },
    { id: "R07", address: "p:99", reason: "响应段落不存在" },
    { id: "R_UNKNOWN", reason: "必须响应的要求没有响应位置" },
  ];
  results.C14 = [
    { id: "R08", address: "p:1", reason: "招标原文与引文不一致" },
  ];
  results.C17 = [
    {
      nodeId: "sec-1",
      kind: "missing_heading",
      title: "公司简介",
      reason: "大纲启用章节「公司简介」未出现在草稿正文中",
    },
  ];
  const report = { draft: "投标文件", complete: true, results, limitations: [] };
  const requirements = [
    { id: "R05", kind: "资格要求", text: "投标人须提供有效营业执照扫描件" },
    { id: "R06", kind: "评分项", text: "提供近三年类似项目业绩合同及验收证明" },
    { id: "R07", kind: "实质性条款", text: "交货期不超过合同签订后 30 日" },
    { id: "R08", kind: "废标条款", text: "投标有效期不得少于 90 日历天" },
  ];

  const items = reviewItems([report], new Map(), [], requirements);
  const c12 = items.filter((item) => item.code === "C12");
  assert.equal(c12.length, 4);
  assert.equal(c12[0].title, "R05 · 资格要求");
  assert.equal(c12[0].value, "投标人须提供有效营业执照扫描件");
  assert.deepEqual(c12[0].actions, []);

  assert.equal(c12[1].title, "R06 · 评分项");
  assert.equal(c12[1].value, "提供近三年类似项目业绩合同及验收证明");
  assert.notEqual(c12[0].title, c12[1].title);
  assert.notEqual(c12[0].value, c12[1].value);

  assert.equal(c12[2].address, "p:99");
  assert.equal(c12[2].title, "R07 · 实质性条款");
  assert.equal(c12[2].value, "交货期不超过合同签订后 30 日");
  assert.ok(!c12[2].actions.includes("modify"));

  assert.equal(c12[3].title, "R_UNKNOWN");
  assert.equal(c12[3].value, "");

  const c14 = items.find((item) => item.code === "C14")!;
  assert.equal(c14.title, "R08 · 废标条款");
  assert.equal(c14.value, "投标有效期不得少于 90 日历天");
  assert.ok(!c14.actions.includes("modify"));

  const c17 = items.find((item) => item.code === "C17")!;
  assert.equal(c17.title, "公司简介");
  assert.equal(c17.value, "公司简介");
});

test("buildAiContinuationSummary and isSessionBusy gate AI continuation banner accurately", () => {
  assert.equal(buildAiContinuationSummary({ C12: 5 }, 0), null);
  assert.equal(
    buildAiContinuationSummary({ C03: 2, C04: 4, C06: 3, C08: 1, C09: 1 }, 1),
    null,
  );

  const summary = buildAiContinuationSummary(
    { C02: 1, C04: 3, C12: 5, C17: 2 },
    1,
    { C02: "未填空白", C12: "未响应要求", C17: "章节与材料缺失" },
  );
  assert.ok(summary !== null);
  assert.equal(summary.total, 8);
  assert.deepEqual(summary.items, [
    { code: "C02", count: 1 },
    { code: "C12", count: 5 },
    { code: "C17", count: 2 },
  ]);
  assert.match(summary.prompt, /未填空白 1 项/);
  assert.match(summary.prompt, /未响应要求 5 项/);
  assert.match(summary.prompt, /章节与材料缺失 2 项/);
  assert.doesNotMatch(summary.prompt, /seal_requirements|seal_doc_edit|seal_outline|C02|C12|C17/);

  assert.equal(isSessionBusy(undefined), false);
  assert.equal(isSessionBusy({ status: "idle" }), false);
  assert.equal(isSessionBusy({ status: "active" }), false);
  assert.equal(isSessionBusy({ status: "completed", running: false, busy: false }), false);
  assert.equal(isSessionBusy({ running: true }), true);
  assert.equal(isSessionBusy({ busy: true }), true);
  assert.equal(isSessionBusy({ status: "running" }), true);
  assert.equal(isSessionBusy({ status: "streaming" }), true);
});

test("buildMandatoryKbMountPrompt renders clean natural-language outline mount prompt", () => {
  const item: MandatoryKbStatusItem = {
    id: "m-warranty",
    kind: "material",
    title: "标准售后服务承诺模板",
    policy: {
      inclusion: "always",
      reuseMode: "verbatim",
      applyWhen: "全部货物采购项目均须附带",
    },
    entryDigest: "d".repeat(64),
    eligible: true,
    status: "missing",
    boundNodeIds: [],
  };
  const prompt = buildMandatoryKbMountPrompt(item, { projectName: "XX 采购项目" });
  assert.match(prompt, /标准售后服务承诺模板/);
  assert.match(prompt, /原文照搬/);
  assert.match(prompt, /全部货物采购项目均须附带/);
  assert.match(prompt, /先只调整大纲，暂不生成草稿/);
  assert.doesNotMatch(prompt, /m-warranty|seal_outline/);
});

test("WorkbenchHost.outlineExcludeKb keeps strict default rejection and supports unbindFromOutline atomic unbind + exclude", async (t) => {
  const sandbox = await createSandbox(t, "ux-polish-exclude");
  const host = new NodeHostPort();
  const service = new WorkbenchHost(host);

  const kb = new KnowledgeBase(host, knowledgeBasesRoot());
  const vault = await kb.createVault({
    vaultId: `ux-polish-vault-${randomUUID().slice(0, 8)}`,
    name: "测试企业库",
  });
  await kb.save(
    vault.vaultId,
    {
      action: "update",
      kind: "subject",
      fields: { legalName: "示范科技有限公司" },
    },
    "human",
  );
  const recAttachment = await kb.save(
    vault.vaultId,
    {
      action: "create",
      kind: "record",
      fields: {
        type: "资质证书",
        title: "特种设备安装许可证",
        holder: "示范科技有限公司",
        validUntil: "2029-12-31",
      },
      body: "特种设备安装许可证正文",
    },
    "human",
  );
  await kb.verify(vault.vaultId, "record", recAttachment.id);
  const recDetail = (await service.kb({
    action: "detail",
    vaultId: vault.vaultId,
    kind: "record",
    id: recAttachment.id,
  })) as { revision: string };
  await service.kb({
    action: "set_policy",
    vaultId: vault.vaultId,
    kind: "record",
    id: recAttachment.id,
    revision: recDetail.revision,
    policy: { inclusion: "always", reuseMode: "adapt" },
  });

  const matShared = await kb.save(
    vault.vaultId,
    {
      action: "create",
      kind: "material",
      fields: { title: "通用维保说明" },
      body: "标准维保响应条款。",
    },
    "human",
  );
  const matDetail = (await service.kb({
    action: "detail",
    vaultId: vault.vaultId,
    kind: "material",
    id: matShared.id,
  })) as { revision: string };
  await service.kb({
    action: "set_policy",
    vaultId: vault.vaultId,
    kind: "material",
    id: matShared.id,
    revision: matDetail.revision,
    policy: { inclusion: "always", reuseMode: "verbatim" },
  });

  const tenderPath = path.join(sandbox, "tender.docx");
  await fs.writeFile(
    tenderPath,
    await buildDocx(
      "<w:p><w:r><w:t>一、投标函</w:t></w:r></w:p><w:p><w:r><w:t>二、实施方案</w:t></w:r></w:p>",
    ),
  );
  const created = (await service.create({
    name: "解绑并排除必放项测试",
    deadline: "2028-03-01",
    vaultId: vault.vaultId,
    workflowMode: "outline_first",
    files: [tenderPath],
  })) as { id: string };
  const projectId = created.id;

  const initialOutline = (await service.outlineGet({ projectId })) as {
    revision: string;
  };
  const saved = (await service.outlineSave({
    projectId,
    expectedRevision: initialOutline.revision,
    volumes: [{ name: "main", tender: "tender/1.docx", ranges: [{ from: "p:0", to: "p:1" }] }],
    nodes: [
      {
        id: "tpl-cover",
        volume: "main",
        parentId: null,
        level: 1,
        title: "一、投标函",
        kind: "template",
        lockedTemplate: true,
        included: true,
        tenderSource: { file: "tender/1.docx", ranges: [{ from: "p:0", to: "p:0" }] },
      },
      {
        id: "att-special",
        volume: "main",
        parentId: null,
        level: 1,
        title: "二、特种设备安装许可证",
        kind: "attachment",
        included: true,
        evidence: [{ source: "kb", ref: recAttachment.id }],
      },
      {
        id: "sec-plan",
        volume: "main",
        parentId: null,
        level: 1,
        title: "三、实施方案",
        kind: "authored",
        included: true,
        evidence: [{ source: "kb", ref: matShared.id }],
      },
    ],
  })) as { revision: string };

  // Default call without unbindFromOutline must continue rejecting
  await assert.rejects(
    service.outlineExcludeKb({
      projectId,
      expectedRevision: saved.revision,
      kbId: recAttachment.id,
      reason: "尝试不解绑直接排除",
    }),
    /已挂载到启用章节/,
  );

  // Non-boolean unbindFromOutline must fail loudly
  await assert.rejects(
    service.outlineExcludeKb({
      projectId,
      expectedRevision: saved.revision,
      kbId: recAttachment.id,
      reason: "非法参数测试",
      unbindFromOutline: "yes",
    }),
    /unbindFromOutline 必须是布尔值/,
  );

  // 1) Pure standalone attachment node -> unbinds evidence AND sets included=false
  const exAttachment = (await service.outlineExcludeKb({
    projectId,
    expectedRevision: saved.revision,
    kbId: recAttachment.id,
    reason: "本项目不涉及特种设备施工",
    unbindFromOutline: true,
  })) as {
    revision: string;
    outline: {
      kind: "value";
      outline: { nodes: Array<{ id: string; included: boolean; evidence?: unknown[] }> };
    };
    view: {
      mandatoryKb: Array<{ id: string; status: string; exclusionReason?: string }>;
    };
    validExcludedKbIds: string[];
  };

  assert.equal(exAttachment.outline.kind, "value");
  const attNodeAfter = exAttachment.outline.outline.nodes.find((n) => n.id === "att-special")!;
  assert.equal(attNodeAfter.included, false);
  assert.equal(attNodeAfter.evidence, undefined);
  assert.equal(
    exAttachment.view.mandatoryKb.find((m) => m.id === recAttachment.id)?.status,
    "excluded",
  );
  assert.ok(exAttachment.validExcludedKbIds.includes(recAttachment.id));

  // 2) Authored node -> unbinds evidence ONLY, preserves included=true
  const exShared = (await service.outlineExcludeKb({
    projectId,
    expectedRevision: exAttachment.revision,
    kbId: matShared.id,
    reason: "本项目另有专项维保章",
    unbindFromOutline: true,
  })) as {
    outline: {
      kind: "value";
      outline: { nodes: Array<{ id: string; included: boolean; evidence?: unknown[] }> };
    };
    view: {
      mandatoryKb: Array<{ id: string; status: string }>;
    };
    validExcludedKbIds: string[];
  };
  const authoredAfter = exShared.outline.outline.nodes.find((n) => n.id === "sec-plan")!;
  assert.equal(authoredAfter.included, true);
  assert.equal(authoredAfter.evidence, undefined);
  assert.equal(
    exShared.view.mandatoryKb.find((m) => m.id === matShared.id)?.status,
    "excluded",
  );
  assert.deepEqual(
    exShared.validExcludedKbIds.sort(),
    [recAttachment.id, matShared.id].sort(),
  );
});

test("seal_typography spec schema is self-describing and seal-bid warns against early text-only stop", async () => {
  const toolDefs = buildProjectToolDefinitions(
    {
      tools: { register: () => () => {} },
      effect: (fn) => fn(),
      workingDirectory: { ensure: async () => process.cwd() },
    },
    new NodeHostPort(),
  );
  const typoTool = toolDefs.find((d) => d.name === "seal_typography");
  assert.ok(typoTool, "seal_typography registration must exist");
  const specDescription = (typoTool.parameters.spec as { description: string }).description;
  for (const field of [
    "eastAsiaFont",
    "asciiFont",
    "fontSizePt",
    "alignment",
    "both",
    "lineRule",
    "lineSpacing",
    "firstLineIndentChars",
    "fillColor",
    "borderSizeEighthPt",
    "defaultAlignment",
  ]) {
    assert.ok(
      specDescription.includes(field),
      `seal_typography spec description must document ${field}`,
    );
  }

  assert.match(SEAL_BID_SKILL.content, /严禁口头预告后提前停手/);
  assert.match(SEAL_BID_SKILL.content, /seal_requirements\(action="patch"\)/);

  // Verify zh/en locale dictionaries define all new UX keys with non-empty strings
  for (const key of [
    "requirementContent",
    "mandatoryKbAiMount",
    "mandatoryKbUnbindAndExclude",
    "mandatoryKbUnbindHint",
    "mandatoryKbSaveBeforeAction",
    "mandatoryKbNoSession",
    "mandatoryKbAiMountSent",
    "aiContinueTitle",
    "aiContinueButton",
    "aiContinueSent",
  ] as const) {
    assert.ok(typeof zh[key] === "string" && zh[key].trim().length > 0, `zh.${key}`);
    assert.ok(typeof en[key] === "string" && en[key].trim().length > 0, `en.${key}`);
  }
});

test("WorkbenchHost.review enriches real C12 missing-response items from requirements.json", async (t) => {
  const sandbox = await createSandbox(t, "ux-polish-review-c12");
  const host = new NodeHostPort();
  const service = new WorkbenchHost(host);

  const tenderPath = path.join(sandbox, "tender.docx");
  await fs.writeFile(
    tenderPath,
    await buildDocx(
      "<w:p><w:r><w:t>投标人须提供有效营业执照扫描件。</w:t></w:r></w:p><w:p><w:r><w:t>投标人须提供近三年财务审计报告。</w:t></w:r></w:p>",
    ),
  );
  const created = (await service.create({
    name: "C12 详情展示测试",
    deadline: "2028-04-01",
    workflowMode: "direct",
    files: [tenderPath],
  })) as { id: string };
  const projectRoot = path.join(process.env.SEAL_HOME!, "projects", created.id);

  await runProject(host, [
    "extract",
    "--project",
    projectRoot,
    "--tender",
    "tender/1.docx",
    "--draft",
    "投标文件",
    "--ranges",
    JSON.stringify([{ from: "p:0", to: "p:0" }]),
  ]);

  await runProject(host, [
    "requirements",
    "--project",
    projectRoot,
    "--action",
    "save",
    "--items",
    JSON.stringify([
      {
        id: "R05",
        kind: "资格要求",
        text: "投标人须提供有效营业执照扫描件",
        quote: "投标人须提供有效营业执照扫描件。",
        source: { file: "tender/1.docx", address: "p:0" },
        mustRespond: true,
        responses: [],
      },
      {
        id: "R06",
        kind: "资格要求",
        text: "投标人须提供近三年财务审计报告",
        quote: "投标人须提供近三年财务审计报告。",
        source: { file: "tender/1.docx", address: "p:1" },
        mustRespond: true,
        responses: [],
      },
    ]),
  ]);

  const review = (await service.review({
    projectId: created.id,
  })) as {
    kind: string;
    groups: Array<{
      id: string;
      items: Array<{ id: string; title?: string; value: string; reason: string }>;
    }>;
  };
  assert.equal(review.kind, "project");
  const c12Group = review.groups.find((g) => g.id === "C12");
  assert.ok(c12Group, "C12 group must be present");
  assert.equal(c12Group.items.length, 2);
  assert.equal(c12Group.items[0].id, "R05");
  assert.equal(c12Group.items[0].title, "R05 · 资格要求");
  assert.equal(c12Group.items[0].value, "投标人须提供有效营业执照扫描件");
  assert.equal(c12Group.items[1].id, "R06");
  assert.equal(c12Group.items[1].title, "R06 · 资格要求");
  assert.equal(c12Group.items[1].value, "投标人须提供近三年财务审计报告");
});

test("reviewItems formats media pending labels via KB titles, deduplicates C05 reasons without double semicolons, and hides text modify on media items", () => {
  const results = emptyResults();
  results.C04 = [
    {
      id: "m-unverified",
      category: "待核对",
      note: "图片证据未核实或效期、主体未知",
      value: "图片证据（kb:rec-mgr/files/rec-mgr/manager-cert.png、kb:rec-unknown/files/rec-unknown/other.png）",
      address: "p:17",
      media: true,
    },
    {
      id: "quote-1",
      category: "报价",
      note: "总价",
      value: "￥1,580.00万元",
      address: "t:0/r:1/c:1/p:0",
    },
  ];
  results.C05 = [
    { id: "m-unverified", note: "图片证据未核实或效期、主体未知" },
    { id: "m-unverified", reason: "事实来源未核实" },
    { id: "m-unverified", reason: "事实来源未核实" },
    { id: "m-unverified", reason: "引用资料未核实或效期、主体未知" },
  ];
  const report = { draft: "商务与技术标", complete: true, results, limitations: [] };
  const items = reviewItems(
    [report],
    new Map(),
    [],
    [],
    [{ id: "rec-mgr", title: "项目经理高级工程师职称证书", type: "人员证书" }],
  );

  const mediaItem = items.find((item) => item.id === "m-unverified")!;
  assert.equal(
    mediaItem.value,
    "图片证据：项目经理高级工程师职称证书（manager-cert.png）、other.png",
  );
  assert.equal(
    mediaItem.reason,
    "图片证据未核实或效期、主体未知；事实来源未核实；引用资料未核实或效期、主体未知",
  );
  assert.ok(!mediaItem.reason.includes("；；"));
  assert.ok(mediaItem.actions.includes("confirm"));
  assert.ok(!mediaItem.actions.includes("modify"));

  const quoteItem = items.find((item) => item.id === "quote-1")!;
  assert.equal(quoteItem.value, "￥1,580.00万元");
  assert.ok(quoteItem.actions.includes("modify"));
});

test("ProjectList exposes openWorkbench without auto-prompting AI on direct projects with drafts and hides dead-end outline button", async () => {
  assert.equal(zh.openWorkbench, "打开工作台");
  assert.equal(en.openWorkbench, "Open workbench");

  const associatedCalls: Array<{ id: string; prompt: boolean }> = [];
  const collectElements = (node: any, out: any[] = []): any[] => {
    if (!node) return out;
    if (Array.isArray(node)) {
      for (const child of node) collectElements(child, out);
      return out;
    }
    if (typeof node === "function") return out;
    if (typeof node === "object" && "type" in node) {
      if (typeof node.type === "function") {
        collectElements(node.type(node.props ?? {}), out);
      } else {
        out.push(node);
        collectElements(node.props?.children, out);
      }
    }
    return out;
  };

  const mockReact = {
    createElement: (type: unknown, props?: Record<string, unknown>, ...children: unknown[]) => ({
      type,
      props: { ...(props ?? {}), children: children.length === 1 ? children[0] : children },
    }),
    Fragment: "fragment",
    useState: <T>(initial: T | (() => T)) => [
      typeof initial === "function" ? (initial as () => T)() : initial,
      () => {},
    ],
    useEffect: () => {},
    useRef: <T>(value: T) => ({ current: value }),
    useSyncExternalStore: <T>(_sub: unknown, snapshot: () => T) => snapshot(),
  };

  const rt = {
    React: mockReact,
    h: mockReact.createElement,
    ctx: {
      sessions: {
        list: {
          subscribe: () => () => {},
          getSnapshot: () => ({ phase: "ready", ids: [], byId: {} }),
        },
      },
      workspaces: {
        list: {
          subscribe: () => () => {},
          getSnapshot: () => ({ archivedSessionIds: [] }),
        },
      },
    },
    t: (key: keyof typeof zh) => zh[key],
    outlineStatusMeta: () => ({ className: "seal-badge", label: "无大纲" }),
    api: async () => ({}),
    useAction: () => ({
      busy: false,
      error: null,
      run: async (fn: () => Promise<void>) => fn(),
    }),
    actionStatus: () => null,
    useInlineDelete: () => ({
      targetKey: null,
      busy: false,
      error: null,
      open: () => {},
      close: () => {},
      confirm: async () => {},
    }),
    renderDeleteConfirm: () => null,
    FilePicker: () => null,
    openReview: () => {},
    associate: async (project: { id: string }, prompt: boolean) => {
      associatedCalls.push({ id: project.id, prompt });
    },
  } as unknown as ClientRuntime;

  const { ProjectList } = createProjectViews(rt);
  const overview: Overview = {
    vaults: [{ vaultId: "v1", name: "测试库" }],
    projects: [
      {
        id: "proj-direct-with-draft",
        root: "/tmp/proj-direct",
        project: {
          name: "已有草稿直写项目",
          vaultId: "v1",
          deadline: "2028-12-31",
          workflowMode: "direct",
          drafts: ["商务与技术标"],
        },
        outlineSummary: {
          kind: "missing",
          confirmationStatus: "missing",
          confirmedAt: null,
          totalNodes: 0,
          includedNodes: 0,
          excludedNodes: 0,
          missingMaterials: 0,
          needsReviewMaterials: 0,
          uncoveredRequirements: 0,
          c17Gaps: 0,
          volumeCount: 0,
        },
      },
      {
        id: "proj-fresh-outline",
        root: "/tmp/proj-fresh",
        project: {
          name: "新建大纲项目",
          vaultId: "v1",
          deadline: "2028-12-31",
          workflowMode: "outline_first",
          drafts: [],
        },
        outlineSummary: {
          kind: "missing",
          confirmationStatus: "missing",
          confirmedAt: null,
          totalNodes: 0,
          includedNodes: 0,
          excludedNodes: 0,
          missingMaterials: 0,
          needsReviewMaterials: 0,
          uncoveredRequirements: 0,
          c17Gaps: 0,
          volumeCount: 0,
        },
      },
    ],
  };

  const tree = ProjectList({
    overview,
    reload: () => {},
    onGoStart: () => {},
    onOpenOutline: () => {},
  });
  const articles = collectElements(tree).filter((el) => el.type === "article");
  assert.equal(articles.length, 2);

  const directButtons = collectElements(articles[0]).filter((el) => el.type === "button");
  const directLabels = directButtons.map((btn) => btn.props.children);
  assert.ok(directLabels.includes("打开工作台"));
  assert.ok(!directLabels.includes("创建关联会话"));
  assert.ok(!directLabels.includes("编辑大纲"));
  await directButtons.find((btn) => btn.props.children === "打开工作台")!.props.onClick();

  const freshButtons = collectElements(articles[1]).filter((el) => el.type === "button");
  const freshLabels = freshButtons.map((btn) => btn.props.children);
  assert.ok(freshLabels.includes("创建关联会话"));
  assert.ok(freshLabels.includes("编辑大纲"));
  await freshButtons.find((btn) => btn.props.children === "创建关联会话")!.props.onClick();

  assert.deepEqual(associatedCalls, [
    { id: "proj-direct-with-draft", prompt: false },
    { id: "proj-fresh-outline", prompt: true },
  ]);
});
