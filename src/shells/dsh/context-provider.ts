import * as fs from "node:fs";
import * as path from "node:path";
import { knowledgeBasesRoot } from "../knowledge-base-service.js";

type WorkspaceKind = "bid" | "kb" | null;

interface RawProjectMeta {
  name?: string;
  deadline?: string;
  vaultId?: string | null;
  workflowMode?: "outline_first" | "direct";
  tenders?: Array<{ copy?: string }>;
  drafts?: string[];
}

interface RawOutlineMeta {
  volumes?: Array<{ name?: string }>;
  nodes?: Array<{ included?: boolean }>;
}

interface RawLedgerMeta {
  outlineConfirmation?: {
    digest?: string;
    confirmedAt?: string;
  };
}

interface RawVaultMeta {
  vaultId?: string;
  name?: string;
}

function sanitizeContextField(value: unknown, fallback = ""): string {
  if (typeof value !== "string") return fallback;
  const cleaned = value.replace(/[\r\n\u2028\u2029\u0000-\u001f\u007f]+/g, " ").trim();
  return cleaned || fallback;
}

function readJsonSync<T>(filePath: string): T | null {
  try {
    if (!fs.existsSync(filePath)) return null;
    return JSON.parse(fs.readFileSync(filePath, "utf8")) as T;
  } catch {
    return null;
  }
}

function detectWorkspaceKind(cwd: string | undefined): WorkspaceKind {
  if (typeof cwd !== "string" || !cwd.trim()) return null;
  if (fs.existsSync(path.join(cwd, "seal-project.json"))) return "bid";
  if (fs.existsSync(path.join(cwd, "vault.json"))) return "kb";
  return null;
}

function readVaultNameSync(vaultId: string | null | undefined): string | null {
  if (typeof vaultId !== "string" || !vaultId.trim()) return null;
  try {
    const meta = readJsonSync<RawVaultMeta>(
      path.join(knowledgeBasesRoot(), vaultId.trim(), "vault.json"),
    );
    const cleaned = sanitizeContextField(meta?.name);
    return cleaned || null;
  } catch {
    return null;
  }
}

const CANDIDATE_HEADER_BYTES = 2048;
const CANDIDATE_CACHE_MAX = 512;

interface CandidateProcessedCacheEntry {
  mtimeNs: bigint;
  size: bigint;
  processed: boolean;
}

const candidateProcessedCache = new Map<string, CandidateProcessedCacheEntry>();

function rememberCandidateProcessed(
  filePath: string,
  entry: CandidateProcessedCacheEntry,
): void {
  if (candidateProcessedCache.has(filePath)) {
    candidateProcessedCache.delete(filePath);
  } else {
    while (candidateProcessedCache.size >= CANDIDATE_CACHE_MAX) {
      const oldest = candidateProcessedCache.keys().next().value;
      if (oldest === undefined) break;
      candidateProcessedCache.delete(oldest);
    }
  }
  candidateProcessedCache.set(filePath, entry);
}

function extractClosedFrontmatter(text: string): { closed: boolean; body: string } {
  const open = /^---\r?\n/.exec(text);
  if (!open) return { closed: false, body: "" };
  const afterOpen = text.slice(open[0].length);
  if (/^---(?:\r?\n|$)/.test(afterOpen)) {
    return { closed: true, body: "" };
  }
  const close = /\r?\n---(?:\r?\n|$)/.exec(afterOpen);
  if (!close) return { closed: false, body: "" };
  return { closed: true, body: afterOpen.slice(0, close.index) };
}

function isCandidateProcessedSync(filePath: string): boolean {
  const st = fs.statSync(filePath, { bigint: true });
  const cached = candidateProcessedCache.get(filePath);
  if (cached && cached.mtimeNs === st.mtimeNs && cached.size === st.size) {
    rememberCandidateProcessed(filePath, cached);
    return cached.processed;
  }

  let headerText = "";
  let bytesRead = 0;
  const fd = fs.openSync(filePath, "r");
  try {
    const buffer = Buffer.allocUnsafe(CANDIDATE_HEADER_BYTES);
    while (bytesRead < CANDIDATE_HEADER_BYTES) {
      const chunk = fs.readSync(
        fd,
        buffer,
        bytesRead,
        CANDIDATE_HEADER_BYTES - bytesRead,
        bytesRead,
      );
      if (chunk === 0) break;
      bytesRead += chunk;
    }
    headerText = buffer.subarray(0, bytesRead).toString("utf8");
  } finally {
    fs.closeSync(fd);
  }

  let fm = extractClosedFrontmatter(headerText);
  if (!fm.closed && /^---\r?\n/.test(headerText) && st.size > BigInt(bytesRead)) {
    fm = extractClosedFrontmatter(fs.readFileSync(filePath, "utf8"));
  }
  const processed = fm.closed && /^processed:\s*true\b/m.test(fm.body);
  rememberCandidateProcessed(filePath, {
    mtimeNs: st.mtimeNs,
    size: st.size,
    processed,
  });
  return processed;
}

function listPendingKbBatchesSync(vaultRoot: string): Array<{ batchId: string; pendingCount: number; totalCount: number }> {
  const inboxDir = path.join(vaultRoot, "inbox");
  try {
    if (!fs.existsSync(inboxDir)) return [];
    const entries = fs.readdirSync(inboxDir, { withFileTypes: true }).sort((a, b) => a.name.localeCompare(b.name));
    const batches: Array<{ batchId: string; pendingCount: number; totalCount: number }> = [];
    for (const entry of entries) {
      if (!entry.isDirectory() || !/^batch-[a-z0-9-]+$/i.test(entry.name)) continue;
      const batchDir = path.join(inboxDir, entry.name);
      let totalCount = 0;
      let pendingCount = 0;
      for (const file of fs.readdirSync(batchDir)) {
        if (!/^candidate-[a-z0-9-]+\.md$/i.test(file)) continue;
        totalCount++;
        try {
          if (!isCandidateProcessedSync(path.join(batchDir, file))) pendingCount++;
        } catch {
          pendingCount++;
        }
      }
      if (totalCount > 0) batches.push({ batchId: entry.name, pendingCount, totalCount });
    }
    return batches;
  } catch {
    return [];
  }
}

/** Extract workspace directory from a DSH `systemPrompt` assembly context without trusting optional fields. */
export function resolveSealSessionCwd(context: unknown): string | undefined {
  if (!context || typeof context !== "object") return undefined;
  const record = context as {
    session?: { cwd?: unknown; header?: { cwd?: unknown } };
    agent?: { session?: { cwd?: unknown; header?: { cwd?: unknown } } };
  };
  const candidate =
    record.agent?.session?.header?.cwd ??
    record.session?.header?.cwd ??
    record.agent?.session?.cwd ??
    record.session?.cwd;
  return typeof candidate === "string" && candidate.trim() ? candidate : undefined;
}

/** Stable, path-free Seal workspace guidance injected into the system prompt so prompt prefix cache stays intact. */
export function buildSealWorkspaceSection(cwd: string | undefined): string {
  const kind = detectWorkspaceKind(cwd);
  if (kind === "bid") {
    return [
      "当前工作区是一个 Seal 投标编制项目目录。即使用户对话采用自然语言，你也必须严格遵守以下 Seal 工程规范与安全边界：",
      "1. 开始处理项目前，先调用 `skill` 工具加载 `seal-bid` 操作手册，并严格按手册分阶段推进。",
      "2. 只能通过 Seal 专用工具读取招标文件与操作项目产物（`seal_doc_read`、`seal_requirements`、`seal_outline`、`seal_typography`、`seal_doc_extract`、`seal_doc_edit`、`seal_check`、`seal_kb_search`、`seal_kb_get`）。严禁用通用文件或终端工具改写草稿、`ledger.json`、`requirements.json`、`outline.json` 或知识库。",
      "3. 严禁越权替人确认待定项、确认大纲、接受原文改动、核实知识库资料、标记要求已覆盖或导出终稿；遇到当前阶段禁止的工具调用边界时必须停下向人汇报。",
      "4. 所有业务结论、阶段指令与具体项目参数见运行时上下文 `seal:project-state`。",
    ].join("\n");
  }
  if (kind === "kb") {
    return [
      "当前工作区是一个 Seal 企业知识库目录。即使用户对话采用自然语言，你也必须严格遵守以下 Seal 知识库规范：",
      "1. 先调用 `skill` 工具加载 `seal-kb` 操作手册。",
      "2. 使用 `seal_kb_search`、`seal_kb_get` 逐页读取待分类候选，必要时用文件/图像查看能力读取扫描件 PNG 提取主体、证照编号、有效期与关键条款。",
      "3. 调用 `seal_kb_save` 分类建档（`subject` / `record` / `material`），在 `files` 中引用库内可挂载相对路径，并结合原文或通用规律合理设置初始引用策略（`inclusion` / `reuseMode` / `applyWhen`）；处理完批次数条后用 `dismissCandidateIds` / `dismiss_candidates` 批量清理候选。",
      "4. 严禁修改客户原始附件或设置任何人工核实字段（`verified`、`verifiedFields` 等），完成后向人输出清晰的人工核实清单。",
    ].join("\n");
  }
  return "";
}

/** Dynamic per-project or per-vault Seal runtime context rendered as durable runtime context outside user chat bubbles. */
export function buildSealRuntimeContext(cwd: string | undefined): string {
  const kind = detectWorkspaceKind(cwd);
  if (!cwd || !kind) return "";

  const safeCwd = sanitizeContextField(cwd);
  if (kind === "bid") {
    const project = readJsonSync<RawProjectMeta>(path.join(cwd, "seal-project.json"));
    if (!project) return "";
    const outline = readJsonSync<RawOutlineMeta>(path.join(cwd, "outline.json"));
    const ledger = readJsonSync<RawLedgerMeta>(path.join(cwd, "ledger.json"));
    const mode = project.workflowMode ?? "outline_first";
    const tenders = (project.tenders ?? [])
      .map((item) => sanitizeContextField(item?.copy))
      .filter((item) => item.length > 0)
      .join("、") || "见项目 tender/ 目录";
    const vaultId = typeof project.vaultId === "string" && project.vaultId.trim() ? project.vaultId.trim() : null;
    const safeVaultId = vaultId ? sanitizeContextField(vaultId) : null;
    const vaultName = readVaultNameSync(vaultId);
    const vaultLine = safeVaultId
      ? vaultName
        ? `${vaultName}（vaultId: ${safeVaultId}；用 \`seal_kb_search\` / \`seal_kb_get\` 检索主体与证据）`
        : `${safeVaultId}（用 \`seal_kb_search\` / \`seal_kb_get\` 检索主体与证据）`
      : "未关联企业知识库（无库模式：事实性内容允许填写但保持待定交人核对，不得编造主体资质、业绩或数据）";
    const confirmationDigest = sanitizeContextField(ledger?.outlineConfirmation?.digest);
    const isConfirmed =
      mode === "outline_first" &&
      confirmationDigest.length > 0;
    const drafts = Array.isArray(project.drafts)
      ? project.drafts.map((d) => sanitizeContextField(d)).filter((d) => d.length > 0)
      : [];
    const volumeNames = (outline?.volumes ?? [])
      .map((v) => sanitizeContextField(v?.name))
      .filter((n) => n.length > 0);
    const includedCount = Array.isArray(outline?.nodes)
      ? outline.nodes.filter((n) => n?.included !== false).length
      : 0;

    const lines = [
      `项目目录：${safeCwd}`,
      `项目名称：${sanitizeContextField(project.name, sanitizeContextField(path.basename(cwd), "未命名项目"))}`,
      `项目登记招标副本：${tenders}`,
      `截标日：${sanitizeContextField(project.deadline, "未设定")}`,
      `关联企业知识库：${vaultLine}`,
      `当前编制模式：${mode === "outline_first" ? "先确认大纲再生成标书（outline_first）" : "直接生成（direct）"}`,
    ];

    if (mode === "outline_first" && !isConfirmed) {
      lines.push(
        "当前阶段：【阶段一（大纲拟定与调整中，人工尚未确认）】",
        outline
          ? `当前大纲状态：已提交（分册：${volumeNames.join("、") || "默认"}；启用节点：${includedCount} 节；草稿分册数：${drafts.length}）。`
          : "当前大纲状态：尚未提交 `outline.json`。",
        "阶段一执行协议：",
        "- 若尚未保存要求与大纲：通读招标文件，先调用 `seal_requirements(action=\"save\")` 保存完整要求清单，检索知识库预匹配证照与素材，并调用 `seal_outline(action=\"save\")` 提交结构化编制大纲草案（标明分册、固定格式与 `tenderSource.ranges`、自拟章节与关联 `requirementIds`、证明材料与已匹配 KB 记录或 `materialMissing: true`）。",
        "- 若人请求微调大纲或挂载必放知识库条目：先调用 `seal_outline(action=\"get\")`（含 `mandatoryKb` 与材料列表）查看最新大纲，再调用 `seal_outline(action=\"patch\")` 或 `save` 更新；严禁改动已锁定固定格式节点的标题、分册或类型。",
        "- 提交或更新大纲后立即向人汇报大纲结构、评分项覆盖与待补材料清单，提示在右侧栏或全宽大纲编辑器修改、补传材料并点击「确认大纲并开始生成标书」，随后暂停等待；在人确认大纲前严禁调用 `seal_doc_extract` 或 `seal_doc_edit` 编辑草稿。",
      );
    } else if (mode === "outline_first" && isConfirmed) {
      const confirmedAt = sanitizeContextField(ledger?.outlineConfirmation?.confirmedAt, "已确认");
      lines.push(
        `当前阶段：【阶段二（大纲已人工确认：摘要 ${confirmationDigest.slice(0, 16)}…，确认于 ${confirmedAt}）】`,
        `已规划分册：${volumeNames.join("、") || "默认分册"}；启用章节：${includedCount} 节；当前已提取草稿分册：${drafts.join("、") || "尚未提取"}`,
        "阶段二执行协议：",
        "1. 先调用 `seal_outline(action=\"get\")` 读入最新人工确认版大纲（含增删改后的章节、单节 `note` 写作批注、绑定 KB 记录及人上传至 `materials/` 的文件与 `renderedPages`）。",
        "2. 严格按确认分册与 `tenderSource.ranges` 调用 `seal_doc_extract` 建立分册草稿（跳过招标文件自身章标题，仅保留 `included: true` 节点）。",
        "3. 处理疑似空白并撰写全部启用自拟章节，逐条落实单节 `note` 批注；仅对 `materialMissing: true` 且无绑定材料的节点留待定黄标占位，常规正文保持白底。",
        "4. 挂载全部已绑定知识库证据（优先 `kbId` 整件挂载多页图像或 `{{record:...}}`，严禁一图一条刷 `seal_doc_edit`）及上传材料 `renderedPages` 全部分页；同锚点插图与文字请在同一次 `seal_doc_edit` 批量提交。",
        "5. 若模板含目录占位页，先清理占位提示再调用 `insert_toc` 生成/刷新原生目录；调用 `seal_requirements(action=\"patch\")` 回写响应位置。",
        "6. 运行 `seal_check` 并清除 AI 可处理的阻断检查项（C02/C11/C12/C13/C14/C16/C17），不得擅自消除待定项或原文改动项，完成后向人汇报交接。",
      );
    } else {
      lines.push(
        "当前阶段：【直接生成模式（direct）】",
        "执行协议：加载 `seal-bid` 后直接完成读标、`seal_requirements(action=\"save\")`、分册提取、填表、撰写、批量挂载证据、`insert_toc`、回写要求位置与 `seal_check` 交接。",
      );
    }
    return lines.join("\n");
  }

  // Knowledge base workspace
  const vault = readJsonSync<RawVaultMeta>(path.join(cwd, "vault.json"));
  if (!vault) return "";
  const vaultId = sanitizeContextField(vault.vaultId, sanitizeContextField(path.basename(cwd), "unknown-vault"));
  const batches = listPendingKbBatchesSync(cwd);
  const batchSummary =
    batches.length > 0
      ? batches
          .map((b) => `${sanitizeContextField(b.batchId)}（待处理 ${b.pendingCount}/${b.totalCount}）`)
          .join("、")
      : "暂无待处理批次";
  return [
    `知识库根目录（vaultRoot）：${safeCwd}`,
    `知识库名称：${sanitizeContextField(vault.name, vaultId)}（vaultId: ${vaultId}）`,
    `入库待分类批次：${batchSummary}`,
    "执行协议：先用 `seal_kb_search(vaultId, batchId)` 与 `seal_kb_get(vaultId, id, offset)` 逐页读取待分类候选；按 `seal-kb` 规范归纳主体档案、证据记录（含合理 `validUntil`、`inclusion`、`reuseMode`、`applyWhen`）与写作素材并调用 `seal_kb_save` 写入，处理完毕用 `dismissCandidateIds` / `dismiss_candidates` 标记已处理，最后向人汇报需要核实的主体与条目清单。",
  ].join("\n");
}
