import fs from "node:fs/promises";
import path from "node:path";
import { invalidateProjectSnapshotCache } from "../project-service.js";
import { executeKbCommand } from "../kb-command-service.js";
import { KnowledgeBase } from "../../core/kb/index.js";
import type {
  KbInclusionPolicy,
  KbKind,
  KbReuseMode,
} from "../../core/kb/types.js";
import { DOCUMENT_ASSET_MIMES } from "../shell-shared.js";
import {
  assertKnowledgeBaseTree,
  knowledgeBasesRoot,
  serializedKnowledgeBase,
} from "../knowledge-base-service.js";
import { buildKnowledgeCatalog } from "../../workbench/knowledge.js";
import {
  fileList,
  nativeSha256Hex,
  regular,
  required,
  type WorkbenchHostContext,
} from "./workbench-host-utils.js";

export async function kbOp(ctx: WorkbenchHostContext, input: Record<string, unknown>) {
  const action = required(input.action, "知识库操作");
  if (action === "create")
    return executeKbCommand(ctx.host, {
      command: "init",
      name: required(input.name, "知识库名称"),
    });
  const vaultId = required(input.vaultId, "知识库"),
    root = knowledgeBasesRoot();
  assertKnowledgeBaseTree(root);
  if (action === "catalog") {
    const kb = new KnowledgeBase(ctx.host, root),
      health = await kb.health(
        vaultId,
        new Date().toISOString().slice(0, 10),
        { checkImages: "existence" },
      ),
      pendingBatches = await kb.listPendingBatches(vaultId);
    return {
      root: kb.vaultRoot(vaultId),
      ...buildKnowledgeCatalog({
        records: health.records,
        materials: health.materials ?? [],
        issues: health.issues,
        pendingBatches,
        kind:
          input.kind === "record" || input.kind === "material"
            ? input.kind
            : undefined,
        query: typeof input.query === "string" ? input.query : undefined,
        type: typeof input.type === "string" ? input.type : undefined,
        validity:
          typeof input.validity === "string" ? input.validity : undefined,
        verified:
          typeof input.verified === "string" ? input.verified : undefined,
        inclusion:
          typeof input.inclusion === "string" ? input.inclusion : undefined,
        reuseMode:
          typeof input.reuseMode === "string" ? input.reuseMode : undefined,
        offset: input.offset === undefined ? 0 : Number(input.offset),
        issueOffset:
          input.issueOffset === undefined ? 0 : Number(input.issueOffset),
      }),
    };
  }
  if (action === "candidates")
    return new KnowledgeBase(ctx.host, root).listCandidates(
      vaultId,
      required(input.batchId, "批次"),
      25,
      typeof input.after === "string" ? input.after : undefined,
    );
  if (action === "candidate")
    return new KnowledgeBase(ctx.host, root).getCandidate(
      vaultId,
      required(input.id, "候选编号"),
    );
  if (action === "verify")
    return serializedKnowledgeBase(root, async () => {
      const kb = new KnowledgeBase(ctx.host, root),
        kind = required(input.kind, "资料类型") as KbKind,
        id = required(input.id, "资料编号");
      if (!["subject", "record"].includes(kind))
        throw new Error("该资料不能核实");
      const current = await kb.get(vaultId, kind, id);
      if (nativeSha256Hex(JSON.stringify(current)) !== input.revision)
        throw new Error("资料已变化，请重新核对后核实");
      const fields = input.fields;
      if (
        !Array.isArray(fields) ||
        fields.some((field) => typeof field !== "string")
      )
        throw new Error("核实字段无效");
      const verified = await kb.verify(vaultId, kind, id, fields as string[]);
      invalidateProjectSnapshotCache();
      return verified;
    });
  if (action === "detail") {
    const kind = required(input.kind, "资料类型") as KbKind;
    if (!["subject", "record", "material"].includes(kind))
      throw new Error("资料类型无效");
    const entry = await new KnowledgeBase(ctx.host, root).get(
      vaultId,
      kind,
      required(input.id, "资料编号"),
    );
    return { entry, revision: nativeSha256Hex(JSON.stringify(entry)) };
  }
  if (action === "ingest")
    return executeKbCommand(ctx.host, {
      command: "ingest",
      vaultId,
      files: fileList(input.files),
    });
  if (action === "save")
    return serializedKnowledgeBase(root, async () => {
      const data = input.data as {
        kind: KbKind;
        id: string;
        action: "update";
        fields: Record<string, unknown>;
        body: string;
      };
      if (
        !data ||
        data.action !== "update" ||
        !["subject", "record", "material"].includes(data.kind)
      )
        throw new Error("资料修改参数无效");
      const kb = new KnowledgeBase(ctx.host, root),
        current = await kb.get(vaultId, data.kind, data.id);
      if (nativeSha256Hex(JSON.stringify(current)) !== input.revision)
        throw new Error("版本冲突：资料已变化，请重新核对后保存");
      const sanitizedFields: Record<string, unknown> = {};
      for (const [fieldKey, fieldValue] of Object.entries(data.fields ?? {})) {
        if (fieldKey === "inclusion" || fieldKey === "reuseMode" || fieldKey === "applyWhen") {
          if (JSON.stringify(fieldValue) !== JSON.stringify(current.fields[fieldKey])) {
            throw new Error("知识库策略字段只能通过策略设置操作修改");
          }
          continue;
        }
        sanitizedFields[fieldKey] = fieldValue;
      }
      const saved = await kb.save(vaultId, { ...data, fields: sanitizedFields }, "human");
      invalidateProjectSnapshotCache();
      return saved;
    });
  if (action === "set_policy" || action === "batch_set_policy") {
    const parsePolicyInput = (
      rawPolicy: unknown,
      options: { requireInclusion: boolean; hasRecordTarget: boolean },
    ) => {
      if (!rawPolicy || typeof rawPolicy !== "object" || Array.isArray(rawPolicy)) {
        throw new Error("知识库策略参数无效");
      }
      const policyObj = rawPolicy as Record<string, unknown>;
      for (const key of Object.keys(policyObj)) {
        if (key !== "inclusion" && key !== "reuseMode" && key !== "applyWhen") {
          throw new Error(`不支持的知识库策略字段：${key}`);
        }
      }
      let inclusion: KbInclusionPolicy | undefined;
      if (policyObj.inclusion !== undefined || options.requireInclusion) {
        if (policyObj.inclusion !== "always" && policyObj.inclusion !== "on_demand") {
          throw new Error("默认放入策略必须为 always 或 on_demand");
        }
        inclusion = policyObj.inclusion;
      }
      let reuseMode: KbReuseMode | undefined;
      if (policyObj.reuseMode !== undefined) {
        if (policyObj.reuseMode !== "adapt" && policyObj.reuseMode !== "verbatim") {
          throw new Error("内容复用方式必须为 adapt 或 verbatim");
        }
        if (options.hasRecordTarget && policyObj.reuseMode === "verbatim") {
          throw new Error("证据记录不支持设为原文照搬");
        }
        reuseMode = policyObj.reuseMode;
      }
      let applyWhen: string | undefined;
      if (policyObj.applyWhen !== undefined) {
        if (typeof policyObj.applyWhen !== "string") {
          throw new Error("适用条件必须为文本");
        }
        const trimmed = policyObj.applyWhen.trim();
        if (trimmed.length > 200) {
          throw new Error("适用条件长度不能超过 200 字");
        }
        applyWhen = trimmed;
      }
      const nextPolicy = {
        ...(inclusion !== undefined ? { inclusion } : {}),
        ...(reuseMode !== undefined ? { reuseMode } : {}),
        ...(applyWhen !== undefined ? { applyWhen } : {}),
      };
      if (Object.keys(nextPolicy).length === 0) {
        throw new Error("至少需要指定一项知识库策略字段");
      }
      return nextPolicy;
    };
    if (action === "set_policy") {
      const kind = required(input.kind, "资料类型") as KbKind;
      if (kind !== "record" && kind !== "material") {
        throw new Error("只能设置证据记录或写作素材的策略");
      }
      const id = required(input.id, "资料编号");
      const revision = required(input.revision, "修订版本");
      const nextPolicy = parsePolicyInput(input.policy, {
        requireInclusion: true,
        hasRecordTarget: kind === "record",
      });
      return serializedKnowledgeBase(root, async () => {
        const kb = new KnowledgeBase(ctx.host, root);
        const current = await kb.get(vaultId, kind, id);
        if (nativeSha256Hex(JSON.stringify(current)) !== revision) {
          throw new Error("版本冲突：资料已变化，请刷新后重试");
        }
        const updated = await kb.setPolicy(vaultId, kind, id, nextPolicy);
        invalidateProjectSnapshotCache();
        return { entry: updated, revision: nativeSha256Hex(JSON.stringify(updated)) };
      });
    }
    const rawItems = input.items;
    if (!Array.isArray(rawItems) || rawItems.length === 0) {
      throw new Error("请先选择要设置策略的知识库条目");
    }
    const items: Array<{ kind: "record" | "material"; id: string }> = [];
    for (const rawItem of rawItems) {
      if (!rawItem || typeof rawItem !== "object") {
        throw new Error("批量策略条目参数无效");
      }
      const item = rawItem as Record<string, unknown>;
      if (
        (item.kind !== "record" && item.kind !== "material") ||
        typeof item.id !== "string" ||
        !item.id.trim()
      ) {
        throw new Error("批量策略条目必须包含有效的资料类型与编号");
      }
      items.push({ kind: item.kind, id: item.id.trim() });
    }
    const nextPolicy = parsePolicyInput(input.policy, {
      requireInclusion: false,
      hasRecordTarget: items.some((item) => item.kind === "record"),
    });
    return serializedKnowledgeBase(root, async () => {
      const updated = await new KnowledgeBase(ctx.host, root).batchSetPolicy(vaultId, items, nextPolicy);
      invalidateProjectSnapshotCache();
      return updated;
    });
  }
  if (action === "batch_verify") {
    const rawIds = input.ids;
    if (
      !Array.isArray(rawIds) ||
      rawIds.length === 0 ||
      rawIds.some((id) => typeof id !== "string" || !id.trim())
    ) {
      throw new Error("请先选择要人工核实的证据记录");
    }
    const ids = (rawIds as string[]).map((id) => id.trim());
    return serializedKnowledgeBase(root, async () => {
      const updated = await new KnowledgeBase(ctx.host, root).batchVerify(vaultId, ids);
      invalidateProjectSnapshotCache();
      return updated;
    });
  }
  if (action === "delete_batch") {
    const batchId = required(input.batchId, "批次");
    return serializedKnowledgeBase(root, async () => {
      const updated = await new KnowledgeBase(ctx.host, root).deleteBatch(vaultId, batchId);
      invalidateProjectSnapshotCache();
      return updated;
    });
  }
  if (action === "delete_entry") {
    const kind = required(input.kind, "资料类型");
    if (kind !== "record" && kind !== "material") {
      throw new Error("只能删除证据记录或写作素材");
    }
    const id = required(input.id, "资料编号");
    const revision = required(input.revision, "修订版本");
    return serializedKnowledgeBase(root, async () => {
      const kb = new KnowledgeBase(ctx.host, root);
      const current = await kb.get(vaultId, kind, id);
      if (nativeSha256Hex(JSON.stringify(current)) !== revision) {
        throw new Error("版本冲突：资料已变化，请刷新后重试");
      }
      const deleted = await kb.deleteEntry(vaultId, kind, id, "human");
      invalidateProjectSnapshotCache();
      return deleted;
    });
  }
  if (action === "delete_vault") {
    if (!/^[\p{L}\p{N}-]+$/u.test(vaultId)) {
      throw new Error("知识库 ID 只能包含字母、数字、连字符与中文");
    }
    return serializedKnowledgeBase(root, async () => {
      let physicalRoot: string;
      try {
        const rootStat = await fs.lstat(root);
        if (rootStat.isSymbolicLink() || !rootStat.isDirectory()) {
          throw new Error("知识库根目录无效");
        }
        physicalRoot = await fs.realpath(root);
      } catch (error) {
        if ((error as NodeJS.ErrnoException).code === "ENOENT") {
          throw new Error("知识库不存在");
        }
        throw error;
      }
      const target = path.join(root, vaultId);
      let targetStat;
      try {
        targetStat = await fs.lstat(target);
      } catch (error) {
        if ((error as NodeJS.ErrnoException).code === "ENOENT") {
          throw new Error("知识库不存在");
        }
        throw error;
      }
      if (targetStat.isSymbolicLink() || !targetStat.isDirectory()) {
        throw new Error("知识库目录无效（不能为符号链接）");
      }
      const physicalTarget = await fs.realpath(target);
      if (physicalTarget !== path.join(physicalRoot, vaultId)) {
        throw new Error("知识库路径越界");
      }

      const projectsDir = path.join(ctx.home, "projects");
      let projectEntries: Array<{ name: string }> = [];
      try {
        projectEntries = await fs.readdir(projectsDir, { withFileTypes: true });
      } catch (error) {
        if ((error as NodeJS.ErrnoException).code !== "ENOENT") throw error;
      }
      const referencingProjects: string[] = [];
      const brokenProjects: string[] = [];
      for (const entry of projectEntries) {
        if (entry.name.startsWith(".")) continue;
        const projectDir = path.join(projectsDir, entry.name);
        try {
          const entryStat = await fs.lstat(projectDir);
          if (entryStat.isSymbolicLink() || !entryStat.isDirectory()) {
            brokenProjects.push(entry.name);
            continue;
          }
          const metaPath = path.join(projectDir, "seal-project.json");
          const metaStat = await fs.lstat(metaPath);
          if (metaStat.isSymbolicLink() || !metaStat.isFile()) {
            brokenProjects.push(entry.name);
            continue;
          }
          const parsed = JSON.parse(await fs.readFile(metaPath, "utf8")) as {
            format?: unknown;
            name?: unknown;
            vaultId?: unknown;
          };
          if (
            !parsed ||
            typeof parsed !== "object" ||
            Array.isArray(parsed) ||
            parsed.format !== "seal-project-1" ||
            (parsed.vaultId !== null && typeof parsed.vaultId !== "string")
          ) {
            brokenProjects.push(entry.name);
            continue;
          }
          if (parsed.vaultId === vaultId) {
            const displayName =
              typeof parsed.name === "string" && parsed.name.trim()
                ? parsed.name.trim()
                : entry.name;
            referencingProjects.push(displayName);
          }
        } catch {
          brokenProjects.push(entry.name);
        }
      }
      if (referencingProjects.length > 0) {
        throw new Error(
          `知识库正在被投标项目「${referencingProjects.join("、")}」引用，无法删除`,
        );
      }
      if (brokenProjects.length > 0) {
        throw new Error(
          `无法确认损坏项目「${brokenProjects[0]}」是否引用该知识库，请先在「进行中的投标」清理对应损坏项目`,
        );
      }
      await fs.rm(physicalTarget, { recursive: true, force: false });
      invalidateProjectSnapshotCache();
      return { deleted: true, vaultId };
    });
  }
  if (action === "search")
    return executeKbCommand(ctx.host, {
      command: "search",
      vaultId,
      referenceDate: new Date().toISOString().slice(0, 10),
      query: typeof input.query === "string" ? input.query : "",
      limit: 100,
      ...(typeof input.type === "string" && input.type
        ? { type: input.type }
        : {}),
      ...(typeof input.validity === "string" && input.validity
        ? { validity: input.validity }
        : {}),
    });
  throw new Error("知识库操作无效");
}

export async function kbFileOp(ctx: WorkbenchHostContext, input: Record<string, unknown>) {
  const root = knowledgeBasesRoot();
  assertKnowledgeBaseTree(root);
  const vaultId = required(input.vaultId, "知识库"),
    kb = new KnowledgeBase(ctx.host, root);
  const kind = required(input.kind, "类型");
  if (!["subject", "record", "material", "candidate"].includes(kind))
    throw new Error("类型无效");
  const id = required(input.id, "编号");
  const entry =
    kind === "candidate"
      ? await kb.getCandidate(vaultId, id)
      : await kb.get(vaultId, kind as KbKind, id);
  const files =
    kind === "candidate"
      ? Array.isArray(entry.fields.imageFiles)
        ? entry.fields.imageFiles
        : Array.isArray(entry.fields.files)
          ? entry.fields.files.filter(
              (file) =>
                typeof file === "string" &&
                /\.(png|jpe?g|gif|bmp|webp|svg|tiff?)$/i.test(file),
            )
          : []
      : entry.fields.files;
  const index = Number(input.index);
  if (
    !Array.isArray(files) ||
    !Number.isSafeInteger(index) ||
    index < 0 ||
    index >= files.length
  )
    throw new Error("原件不存在");
  const relative = files[index];
  if (
    typeof relative !== "string" ||
    !/^files\//.test(relative) ||
    relative
      .split("/")
      .some((part) => !part || part === "." || part === "..") ||
    relative.includes("\\")
  )
    throw new Error("原件路径无效");
  const file = await regular(path.join(kb.vaultRoot(vaultId), relative));
  return {
    bytes: await fs.readFile(file),
    name: path.basename(file),
    type:
      DOCUMENT_ASSET_MIMES[path.extname(file).toLowerCase()] ??
      "application/octet-stream",
  };
}
