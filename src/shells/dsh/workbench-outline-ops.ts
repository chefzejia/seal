import fs from "node:fs/promises";
import path from "node:path";
import { randomUUID } from "node:crypto";
import {
  clearTypographyFile,
  computeProjectStamp,
  invalidateProjectSnapshotCache,
  readProjectSnapshot,
  serializedProject,
  serializedProjectRead,
  writeOutlineFile,
} from "../project-service.js";
import { KnowledgeBase } from "../../core/kb/index.js";
import type { KbEntry } from "../../core/kb/types.js";
import {
  ALLOWED_OUTLINE_MATERIAL_EXTS,
  BASIC_IMAGE_EXTS,
  OUTLINE_MATERIAL_MIMES,
} from "../shell-shared.js";
import {
  assertKnowledgeBaseTree,
  knowledgeBasesRoot,
  serializedKnowledgeBase,
} from "../knowledge-base-service.js";
import { assertOutputIsolation } from "../output-isolation.js";
import {
  assertLockedTemplateTransitions,
  confirmOutline,
  excludeMandatoryKbEntry,
  isSafeMaterialPath,
  parseOutline,
  restoreMandatoryKbEntry,
  validateOutlineInput,
  type OutlineEvidenceBinding,
  type OutlineNode,
} from "../../core/bid/outline.js";
import { validatePackageStructure } from "../../core/docx/package-structure.js";
import {
  bindEvidenceToNode,
  buildOutlineExecutionPrompt,
  buildOutlineView,
} from "../../workbench/outline.js";
import {
  encoder,
  ensureContainedDirectory,
  identifier,
  nativeSha256Hex,
  outlinePdfMaxPages,
  persistSealedLedger,
  readBinding,
  regular,
  required,
  resolveVaultName,
  sanitizeMaterialBaseName,
  type WorkbenchHostContext,
} from "./workbench-host-utils.js";

export async function readOutlineGetUnlocked(ctx: WorkbenchHostContext, root: string, projectId: string, cache = true) {
  const snapshot = await readProjectSnapshot(ctx.host, root, { cache });
  const binding = await readBinding(root);
  const vaultName = await resolveVaultName(ctx.host, snapshot.project.vaultId);
  const confirmedAt = snapshot.outlineConfirmation.valid
    ? (snapshot.ledger.outlineConfirmation?.confirmedAt ?? null)
    : null;
  const view = buildOutlineView({
    outlineState: snapshot.outline,
    confirmationStatus: snapshot.outlineConfirmation.status,
    confirmedAt,
    requirements: snapshot.requirements,
    kbRecords: snapshot.kbRecords,
    materials: snapshot.materials,
    c17Issues: snapshot.outlineResults,
    mandatoryKbEntries: snapshot.mandatoryKbEntries,
    kbExclusions: snapshot.ledger.kbExclusions ?? [],
    validExcludedKbIds: snapshot.kbExclusions.validIds,
  });
  const projectStamp = await computeProjectStamp(ctx.host, root);
  return {
    projectKind: "project" as const,
    projectId,
    project: snapshot.project,
    vaultName,
    revision: snapshot.revision,
    projectStamp,
    binding,
    outline: snapshot.outline,
    view,
    kbRecords: snapshot.kbRecords,
    materials: snapshot.materials,
    requirements: snapshot.requirements,
    mandatoryKbEntries: snapshot.mandatoryKbEntries,
    kbExclusions: (snapshot.ledger.kbExclusions ?? []).filter(
      (record) =>
        record &&
        typeof record.kbId === "string" &&
        snapshot.kbExclusions.validIds.has(record.kbId),
    ),
    validExcludedKbIds: [...snapshot.kbExclusions.validIds],
  };
}

export async function outlineGetOp(ctx: WorkbenchHostContext, input: Record<string, unknown>) {
  const selected = input.projectId ?? (await ctx.projectForCwd(input.cwd));
  if (!selected) return { kind: "not_project" as const };
  const id = required(selected, "项目");
  const root = await ctx.projectRoot(id);
  return serializedProjectRead(root, () => readOutlineGetUnlocked(ctx, root, id, true));
}

export async function outlineSaveOp(ctx: WorkbenchHostContext, input: Record<string, unknown>) {
  const forbidden = [
    "confirmed",
    "confirmedAt",
    "authorization",
    "approved",
    "lockedBy",
    "verified",
    "verifiedAt",
    "verifiedFields",
    "digest",
    "signature",
    "outlineConfirmation",
  ];
  for (const key of Object.keys(input)) {
    if (forbidden.includes(key) || key.startsWith("__seal")) {
      throw new Error(`大纲保存禁止传入确认、签名或核实字段：${key}`);
    }
  }
  const id = identifier(input.projectId);
  const root = await ctx.projectRoot(id);
  const expectedRevision = required(
    input.expectedRevision ?? input.revision,
    "修订版本",
  );
  if (input.volumes === undefined || input.nodes === undefined) {
    throw new Error("保存大纲必须提供 volumes 与 nodes");
  }
  return serializedProject(root, async () => {
    const snapshot = await readProjectSnapshot(ctx.host, root, { cache: false });
    if (snapshot.revision !== expectedRevision) {
      throw new Error(
        "版本冲突：大纲、草稿或资料已变化。当前编辑已保留，请刷新后核对。",
      );
    }
    const validated = validateOutlineInput({
      format: "seal-outline-1",
      volumes: input.volumes,
      nodes: input.nodes,
      updatedAt: new Date().toISOString(),
      updatedBy: "human",
    });
    if (!validated.outline) {
      throw new Error(
        validated.errors[0]?.reason ?? "编制大纲格式校验失败",
      );
    }
    if (snapshot.outline.kind === "value") {
      assertLockedTemplateTransitions(
        snapshot.outline.outline,
        validated.outline,
      );
    }
    const registeredCopies = new Set(
      snapshot.project.tenders.map((item) => item.copy),
    );
    for (const vol of validated.outline.volumes) {
      if (vol.tender !== undefined && !registeredCopies.has(vol.tender)) {
        throw new Error(
          `分册「${vol.name}」的招标文件 ${vol.tender} 不属于项目登记招标副本`,
        );
      }
    }
    for (const node of validated.outline.nodes) {
      if (
        node.tenderSource &&
        !registeredCopies.has(node.tenderSource.file)
      ) {
        throw new Error(
          `节点「${node.title}」的 tenderSource.file（${node.tenderSource.file}）不属于项目登记招标副本`,
        );
      }
    }
    await writeOutlineFile(
      ctx.host,
      root,
      snapshot.project,
      validated.outline,
    );
    return readOutlineGetUnlocked(ctx, root, id, false);
  });
}

export async function outlineUploadMaterialOp(ctx: WorkbenchHostContext, input: Record<string, unknown>) {
  const id = identifier(input.projectId);
  const root = await ctx.projectRoot(id);
  const expectedRevision = required(
    input.expectedRevision ?? input.revision,
    "修订版本",
  );
  const rawFilePath = required(input.filePath, "材料文件路径");
  if (!path.isAbsolute(rawFilePath)) {
    throw new Error("材料文件路径必须为本机绝对路径");
  }
  let stat;
  try {
    stat = await fs.lstat(rawFilePath);
  } catch (error) {
    if ((error as NodeJS.ErrnoException).code === "ENOENT") {
      throw new Error(`材料文件不存在：${rawFilePath}`);
    }
    throw error;
  }
  if (stat.isSymbolicLink() || !stat.isFile()) {
    throw new Error("材料文件必须是普通文件（不支持符号链接）");
  }
  const physicalSource = await fs.realpath(rawFilePath);
  assertOutputIsolation(
    { directories: [root] },
    { files: [rawFilePath, physicalSource] },
  );

  const ext = path.extname(rawFilePath).toLowerCase();
  if (!ALLOWED_OUTLINE_MATERIAL_EXTS.has(ext)) {
    throw new Error(
      `不支持的材料文件扩展名（${ext || "无扩展名"}）；允许：.png、.jpg、.jpeg、.webp、.bmp、.tif、.tiff、.gif、.pdf、.docx、.txt、.md`,
    );
  }

  const nodeId =
    input.nodeId !== undefined && input.nodeId !== null && input.nodeId !== ""
      ? required(input.nodeId, "节点编号")
      : undefined;
  const label =
    typeof input.label === "string" && input.label.trim()
      ? input.label.trim()
      : path.basename(rawFilePath);

  return serializedProject(root, async () => {
    const snapshot = await readProjectSnapshot(ctx.host, root, { cache: false });
    if (snapshot.revision !== expectedRevision) {
      throw new Error(
        "版本冲突：大纲、草稿或资料已变化。请刷新后重新上传。",
      );
    }
    if (
      nodeId &&
      snapshot.outline.kind === "value" &&
      !snapshot.outline.outline.nodes.some((node) => node.id === nodeId)
    ) {
      throw new Error(`目标大纲节点不存在：${nodeId}`);
    }

    const physicalRoot = await fs.realpath(root);
    const outlineDir = await ensureContainedDirectory(
      physicalRoot,
      "materials",
      "outline",
    );
    const uuid = randomUUID();
    const base = sanitizeMaterialBaseName(rawFilePath);
    const relRef = `materials/outline/${uuid}-${base}${ext}`;
    const copiedPath = path.join(outlineDir, `${uuid}-${base}${ext}`);
    const pagesDirName = `${uuid}-pages`;
    const pagesDir = path.join(outlineDir, pagesDirName);
    const sourceBytes = new Uint8Array(await fs.readFile(physicalSource));

    await ctx.host.writeBytes(copiedPath, sourceBytes);

    let renderedPages: string[] | undefined;
    try {
      if (BASIC_IMAGE_EXTS.has(ext)) {
        if (!ctx.host.validateImage) {
          throw new Error("宿主不支持图片校验能力");
        }
        await ctx.host.validateImage(
          sourceBytes,
          OUTLINE_MATERIAL_MIMES[ext],
        );
      } else if (ext === ".pdf") {
        if (!ctx.host.extractPdf) {
          throw new Error("宿主不支持 PDF 渲染能力");
        }
        const verifiedPagesDir = await ensureContainedDirectory(
          physicalRoot,
          "materials",
          "outline",
          pagesDirName,
        );
        const maxPages = outlinePdfMaxPages();
        const pdfResult = await ctx.host.extractPdf(
          copiedPath,
          verifiedPagesDir,
          {
            dpi: 150,
            maxPages,
          },
        );
        renderedPages = pdfResult.pages
          .map((page) => page.imagePath)
          .filter(
            (pagePath): pagePath is string =>
              typeof pagePath === "string" && pagePath.length > 0,
          )
          .map((pagePath) =>
            path.relative(physicalRoot, pagePath).split(path.sep).join("/"),
          );
        if (
          pdfResult.truncatedPages > 0 ||
          renderedPages.length !== pdfResult.pageCount
        ) {
          throw new Error(
            `PDF 共 ${pdfResult.pageCount} 页，超过单次上传上限 ${maxPages} 页或部分页面未完整渲染（实际渲染 ${renderedPages.length} 页，截断 ${pdfResult.truncatedPages} 页）；请拆分 PDF 后重试`,
          );
        }
        if (
          renderedPages.length === 0 ||
          renderedPages.some((page) => !isSafeMaterialPath(page))
        ) {
          throw new Error("PDF 未渲染出有效图片页，请确认 PDF 文件完整且非空");
        }
      } else if (ext === ".docx") {
        await validatePackageStructure(sourceBytes);
      } else if (ext === ".txt" || ext === ".md") {
        new TextDecoder("utf-8", { fatal: true }).decode(sourceBytes);
      }

      const saveToKb = input.saveToKb === true;
      let binding: OutlineEvidenceBinding = {
        source: "material",
        ref: relRef,
        label,
        ...(renderedPages ? { renderedPages } : {}),
      };
      let syncedKbId: string | undefined;
      let syncedKbRoot: string | undefined;
      let syncedVaultId: string | undefined;

      if (saveToKb) {
        const vaultId = snapshot.project.vaultId;
        if (!vaultId) {
          throw new Error("当前项目未关联企业知识库，无法同步存入知识库");
        }
        const pageBuffers: Uint8Array[] = [];
        for (const relPage of renderedPages ?? []) {
          pageBuffers.push(
            new Uint8Array(await fs.readFile(path.join(physicalRoot, relPage))),
          );
        }
        const created = await createVerifiedKbRecordFromMaterial(ctx, {
          vaultId,
          input,
          defaultTitle: label,
          base,
          ext,
          sourceBytes,
          pageBuffers,
        });
        syncedKbId = created.record.id;
        syncedKbRoot = created.kbRoot;
        syncedVaultId = vaultId;
        binding = {
          source: "kb",
          ref: created.record.id,
          label: created.kbTitle,
        };
      }

      if (nodeId && snapshot.outline.kind === "value") {
        const nextOutline = bindEvidenceToNode(
          snapshot.outline.outline,
          nodeId,
          binding,
          {
            updatedAt: new Date().toISOString(),
            updatedBy: "human",
          },
        );
        try {
          await writeOutlineFile(
            ctx.host,
            root,
            snapshot.project,
            nextOutline,
          );
        } catch (outlineError) {
          if (syncedKbId && syncedKbRoot && syncedVaultId) {
            await rollbackKbRecordBestEffort(
              ctx,
              syncedKbRoot,
              syncedVaultId,
              syncedKbId,
            );
          }
          throw outlineError;
        }
      }
      if (saveToKb) {
        await fs.rm(copiedPath, { force: true }).catch(() => {});
        await fs
          .rm(pagesDir, { recursive: true, force: true })
          .catch(() => {});
      }

      const refreshed = await readOutlineGetUnlocked(ctx, root, id, false);
      return {
        ...refreshed,
        sessionBinding: refreshed.binding,
        binding,
        ...(syncedKbId ? { syncedKbId } : {}),
      };
    } catch (error) {
      await fs.rm(copiedPath, { force: true }).catch(() => {});
      await fs.rm(pagesDir, { recursive: true, force: true }).catch(() => {});
      throw new Error(
        `材料上传失败：${error instanceof Error ? error.message : String(error)}`,
      );
    }
  });
}

export async function outlineVerifyKbOp(ctx: WorkbenchHostContext, input: Record<string, unknown>) {
  const id = identifier(input.projectId);
  const root = await ctx.projectRoot(id);
  const kbId = required(input.kbId, "知识库记录编号");
  const expectedKbRevision = required(input.expectedKbRevision, "记录修订版本");
  return serializedProject(root, async () => {
    const snapshot = await readProjectSnapshot(ctx.host, root, { cache: false });
    const vaultId = snapshot.project.vaultId;
    if (!vaultId) {
      throw new Error("当前项目未关联企业知识库");
    }
    const kbRoot = knowledgeBasesRoot();
    assertKnowledgeBaseTree(kbRoot);
    await serializedKnowledgeBase(kbRoot, async () => {
      const kb = new KnowledgeBase(ctx.host, kbRoot);
      const current = await kb.get(vaultId, "record", kbId);
      if (nativeSha256Hex(JSON.stringify(current)) !== expectedKbRevision) {
        throw new Error("版本冲突：知识库记录已变化，请刷新后重新核实");
      }
      await kb.verify(vaultId, "record", kbId, []);
    });
    invalidateProjectSnapshotCache();
    return readOutlineGetUnlocked(ctx, root, id, false);
  });
}

export async function outlinePromoteMaterialToKbOp(ctx: WorkbenchHostContext, input: Record<string, unknown>) {
  const id = identifier(input.projectId);
  const root = await ctx.projectRoot(id);
  const expectedRevision = required(
    input.expectedRevision ?? input.revision,
    "修订版本",
  );
  const nodeId = required(input.nodeId, "节点编号");
  const materialRef = required(input.materialRef, "材料路径");
  if (!isSafeMaterialPath(materialRef)) {
    throw new Error("材料路径不安全");
  }
  return serializedProject(root, async () => {
    const snapshot = await readProjectSnapshot(ctx.host, root, { cache: false });
    if (snapshot.revision !== expectedRevision) {
      throw new Error("版本冲突：大纲或资料已变化，请刷新后重试");
    }
    const vaultId = snapshot.project.vaultId;
    if (!vaultId) {
      throw new Error("当前项目未关联企业知识库，无法同步存入知识库");
    }
    if (snapshot.outline.kind !== "value") {
      throw new Error("当前项目尚未生成编制大纲");
    }
    const node = snapshot.outline.outline.nodes.find((n) => n.id === nodeId);
    if (!node) {
      throw new Error(`目标大纲节点不存在：${nodeId}`);
    }
    const existingBinding = (node.evidence ?? []).find(
      (ev) => ev.source === "material" && ev.ref === materialRef,
    );
    if (!existingBinding) {
      throw new Error("节点上未找到对应的本地材料绑定");
    }

    const physicalRoot = await fs.realpath(root);
    const materialsRoot = await fs.realpath(
      path.join(physicalRoot, "materials"),
    );
    const absTarget = await regular(path.join(physicalRoot, materialRef));
    if (!absTarget.startsWith(materialsRoot + path.sep)) {
      throw new Error("材料路径越界");
    }
    const sourceBytes = new Uint8Array(await fs.readFile(absTarget));
    const ext = path.extname(materialRef).toLowerCase();
    const base = sanitizeMaterialBaseName(materialRef, true);
    const defaultTitle =
      existingBinding.label || node.title || path.basename(materialRef);

    const pageBuffers: Uint8Array[] = [];
    for (const pageRef of existingBinding.renderedPages ?? []) {
      if (!isSafeMaterialPath(pageRef)) {
        throw new Error("PDF 渲染页路径不安全");
      }
      const absPage = await regular(path.join(physicalRoot, pageRef));
      if (!absPage.startsWith(materialsRoot + path.sep)) {
        throw new Error("PDF 渲染页路径越界");
      }
      pageBuffers.push(new Uint8Array(await fs.readFile(absPage)));
    }

    const {
      kbRoot,
      record: createdRecord,
      kbTitle,
    } = await createVerifiedKbRecordFromMaterial(ctx, {
      vaultId,
      input,
      defaultTitle,
      base,
      ext,
      sourceBytes,
      pageBuffers,
    });

    const nextNodes = snapshot.outline.outline.nodes.map((item) => {
      if (item.id !== nodeId) return item;
      const remaining = (item.evidence ?? []).filter(
        (ev) => !(ev.source === "material" && ev.ref === materialRef),
      );
      const kbBinding: OutlineEvidenceBinding = {
        source: "kb",
        ref: createdRecord.id,
        label: kbTitle,
      };
      return {
        ...item,
        materialMissing: false,
        evidence: [...remaining, kbBinding],
      };
    });
    try {
      await writeOutlineFile(ctx.host, root, snapshot.project, {
        ...snapshot.outline.outline,
        nodes: nextNodes,
        updatedAt: new Date().toISOString(),
        updatedBy: "human",
      });
    } catch (outlineError) {
      await rollbackKbRecordBestEffort(
        ctx,
        kbRoot,
        vaultId,
        createdRecord.id,
      );
      throw outlineError;
    }
    const refreshed = await readOutlineGetUnlocked(ctx, root, id, false);
    return { ...refreshed, syncedKbId: createdRecord.id };
  });
}

export async function outlineConfirmOp(ctx: WorkbenchHostContext, input: Record<string, unknown>) {
  const forbidden = [
    "digest",
    "signature",
    "authorization",
    "confirmed",
    "confirmedAt",
    "approved",
    "verified",
    "verifiedFields",
  ];
  for (const key of Object.keys(input)) {
    if (forbidden.includes(key) || key.startsWith("__seal")) {
      throw new Error(
        "大纲确认只能由宿主读取已保存大纲签名，客户端不得传入摘要、签名或确认字段",
      );
    }
  }
  const id = identifier(input.projectId);
  const root = await ctx.projectRoot(id);
  const expectedRevision = required(
    input.expectedRevision ?? input.revision,
    "修订版本",
  );
  return serializedProject(root, async () => {
    const snapshot = await readProjectSnapshot(ctx.host, root, { cache: false });
    if (snapshot.revision !== expectedRevision) {
      throw new Error(
        "版本冲突：大纲、草稿或资料已变化。请刷新后重新核对并确认。",
      );
    }
    if (!snapshot.secret || !snapshot.ledger.integrity) {
      throw new Error("台账或授权密钥无法核验");
    }
    if (snapshot.outline.kind !== "value") {
      throw new Error("编制大纲尚未建立或格式无效，无法确认");
    }
    const outlineDoc = snapshot.outline.outline;
    if (!outlineDoc.nodes.some((node) => node.included)) {
      throw new Error("编制大纲至少需要保留 1 个启用章节，才能确认");
    }
    const ledger = structuredClone(snapshot.ledger);
    const confirmedAt = new Date().toISOString();
    const confirmation = await confirmOutline(
      ledger,
      outlineDoc,
      {
        root,
        vaultId: snapshot.project.vaultId,
        deadline: snapshot.project.deadline,
        mandatoryKbDigest: snapshot.mandatoryKbDigest,
      },
      snapshot.secret,
      confirmedAt,
    );
    await persistSealedLedger(ctx.host, root, snapshot.anchor.path, ledger, snapshot.secret);
    const vaultName = await resolveVaultName(ctx.host, snapshot.project.vaultId);
    const prompt = buildOutlineExecutionPrompt(
      {
        name: snapshot.project.name,
        deadline: snapshot.project.deadline,
        vaultId: snapshot.project.vaultId,
        vaultName,
      },
      outlineDoc,
      {
        digest: confirmation.digest,
        confirmedAt: confirmation.confirmedAt,
      },
    );
    return {
      confirmed: true,
      digest: confirmation.digest,
      confirmedAt: confirmation.confirmedAt,
      prompt,
    };
  });
}

export async function typographyClearOp(ctx: WorkbenchHostContext, input: Record<string, unknown>) {
  const id = identifier(input.projectId);
  const root = await ctx.projectRoot(id);
  const expectedRevision = required(
    input.expectedRevision ?? input.revision,
    "修订版本",
  );
  return serializedProject(root, async () => {
    const snapshot = await readProjectSnapshot(ctx.host, root, { cache: false });
    if (snapshot.revision !== expectedRevision) {
      throw new Error(
        "版本冲突：项目排版规范、草稿或资料已变化。请刷新后再试。",
      );
    }
    return await clearTypographyFile(ctx.host, root, snapshot.project);
  });
}

export async function outlineExcludeKbOp(ctx: WorkbenchHostContext, input: Record<string, unknown>) {
  const forbidden = [
    "signature",
    "authorization",
    "entryDigest",
    "excludedAt",
    "kind",
  ];
  for (const key of Object.keys(input)) {
    if (forbidden.includes(key) || key.startsWith("__seal")) {
      throw new Error(
        "知识库必放项排除只能由宿主读取条目摘要并签名，客户端不得传入签名或摘要字段",
      );
    }
  }
  const id = identifier(input.projectId);
  const root = await ctx.projectRoot(id);
  const expectedRevision = required(
    input.expectedRevision ?? input.revision,
    "修订版本",
  );
  const kbId = required(input.kbId, "知识库条目编号").trim();
  const reason = required(input.reason, "排除原因").trim();
  if (reason.length > 300) {
    throw new Error("排除原因长度不能超过 300 字");
  }
  if (
    input.unbindFromOutline !== undefined &&
    typeof input.unbindFromOutline !== "boolean"
  ) {
    throw new Error("unbindFromOutline 必须是布尔值");
  }
  const unbindFromOutline = input.unbindFromOutline === true;
  return serializedProject(root, async () => {
    const snapshot = await readProjectSnapshot(ctx.host, root, { cache: false });
    if (snapshot.revision !== expectedRevision) {
      throw new Error(
        "版本冲突：大纲、草稿或资料已变化。请刷新后重试。",
      );
    }
    if (!snapshot.secret || !snapshot.ledger.integrity) {
      throw new Error("台账或授权密钥无法核验");
    }
    const target = snapshot.mandatoryKbEntries.find((item) => item.id === kbId);
    if (!target) {
      throw new Error("该条目当前不在「必须放入」清单中");
    }
    const nowIso = new Date().toISOString();
    let serializedOutline: string | null = null;
    const outlineTarget = path.join(root, "outline.json");
    if (snapshot.outline.kind === "value") {
      const currentOutline = snapshot.outline.outline;
      const boundNode = currentOutline.nodes.find(
        (node) =>
          node.included &&
          (node.evidence ?? []).some(
            (ev) => ev.source === "kb" && ev.ref === kbId,
          ),
      );
      if (boundNode && !unbindFromOutline) {
        throw new Error(
          `该必放条目已挂载到启用章节「${boundNode.title}」，请先在大纲中解除绑定并保存后再标为本标不用`,
        );
      }
      if (boundNode && unbindFromOutline) {
        const hasChildrenById = new Set<string>();
        for (const node of currentOutline.nodes) {
          if (node.parentId) hasChildrenById.add(node.parentId);
        }
        const updatedNodes = currentOutline.nodes.map((node) => {
          if (!node.included) return node;
          const existingEvidence = node.evidence ?? [];
          if (
            !existingEvidence.some(
              (ev) => ev.source === "kb" && ev.ref === kbId,
            )
          ) {
            return node;
          }
          const remainingEvidence = existingEvidence.filter(
            (ev) => !(ev.source === "kb" && ev.ref === kbId),
          );
          const nextNode: OutlineNode = { ...node };
          if (remainingEvidence.length === 0) {
            delete nextNode.evidence;
          } else {
            nextNode.evidence = remainingEvidence;
          }
          if (
            node.kind === "attachment" &&
            node.lockedTemplate !== true &&
            remainingEvidence.length === 0 &&
            !(node.requirementIds && node.requirementIds.length > 0) &&
            !hasChildrenById.has(node.id)
          ) {
            nextNode.included = false;
          }
          return nextNode;
        });
        const candidateOutline = {
          ...currentOutline,
          nodes: updatedNodes,
          updatedAt: nowIso,
          updatedBy: "human" as const,
        };
        const validated = validateOutlineInput(candidateOutline);
        if (!validated.outline) {
          throw new Error(
            validated.errors[0]?.reason ?? "解绑必放条目后大纲校验失败",
          );
        }
        assertLockedTemplateTransitions(currentOutline, validated.outline);
        const jsonText = JSON.stringify(validated.outline, null, 2);
        if (parseOutline(jsonText).kind !== "value") {
          throw new Error("编制大纲序列化校验失败");
        }
        assertOutputIsolation(
          { files: [outlineTarget] },
          {
            files: snapshot.project.tenders.map((item) =>
              path.resolve(root, item.copy),
            ),
            directories: [
              path.join(root, "tender"),
              path.join(root, "draft"),
            ],
          },
        );
        await regular(outlineTarget);
        serializedOutline = jsonText;
      }
    }
    const ledger = structuredClone(snapshot.ledger);
    await excludeMandatoryKbEntry(
      ledger,
      {
        kbId: target.id,
        kind: target.kind,
        entryDigest: target.entryDigest,
        reason,
      },
      {
        root,
        vaultId: snapshot.project.vaultId,
        deadline: snapshot.project.deadline,
      },
      snapshot.secret,
      nowIso,
    );
    await persistSealedLedger(ctx.host, 
      root,
      snapshot.anchor.path,
      ledger,
      snapshot.secret,
      serializedOutline !== null
        ? [{ path: outlineTarget, data: encoder.encode(serializedOutline) }]
        : [],
    );
    return readOutlineGetUnlocked(ctx, root, id, false);
  });
}

export async function outlineRestoreKbOp(ctx: WorkbenchHostContext, input: Record<string, unknown>) {
  const forbidden = [
    "signature",
    "authorization",
    "entryDigest",
    "excludedAt",
    "kind",
    "reason",
  ];
  for (const key of Object.keys(input)) {
    if (forbidden.includes(key) || key.startsWith("__seal")) {
      throw new Error(
        "恢复知识库必放项不允许客户端传入签名、摘要或内部字段",
      );
    }
  }
  const id = identifier(input.projectId);
  const root = await ctx.projectRoot(id);
  const expectedRevision = required(
    input.expectedRevision ?? input.revision,
    "修订版本",
  );
  const kbId = required(input.kbId, "知识库条目编号").trim();
  return serializedProject(root, async () => {
    const snapshot = await readProjectSnapshot(ctx.host, root, { cache: false });
    if (snapshot.revision !== expectedRevision) {
      throw new Error(
        "版本冲突：大纲、草稿或资料已变化。请刷新后重试。",
      );
    }
    if (!snapshot.secret || !snapshot.ledger.integrity) {
      throw new Error("台账或授权密钥无法核验");
    }
    const ledger = structuredClone(snapshot.ledger);
    const restored = restoreMandatoryKbEntry(ledger, kbId);
    if (!restored) {
      throw new Error("该条目当前未被排除");
    }
    await persistSealedLedger(ctx.host, root, snapshot.anchor.path, ledger, snapshot.secret);
    return readOutlineGetUnlocked(ctx, root, id, false);
  });
}

async function createVerifiedKbRecordFromMaterial(ctx: WorkbenchHostContext, params: {
  vaultId: string;
  input: Record<string, unknown>;
  defaultTitle: string;
  base: string;
  ext: string;
  sourceBytes: Uint8Array;
  pageBuffers: readonly Uint8Array[];
}): Promise<{ kbRoot: string; record: KbEntry; kbTitle: string }> {
  const kbRoot = knowledgeBasesRoot();
  assertKnowledgeBaseTree(kbRoot);
  const kbTitle =
    typeof params.input.kbTitle === "string" && params.input.kbTitle.trim()
      ? params.input.kbTitle.trim()
      : params.defaultTitle;
  const kbType =
    typeof params.input.kbType === "string" && params.input.kbType.trim()
      ? params.input.kbType.trim()
      : "其他";
  const kbValidUntil =
    typeof params.input.kbValidUntil === "string"
      ? params.input.kbValidUntil.trim()
      : "";
  const kbHolderInput =
    typeof params.input.kbHolder === "string" && params.input.kbHolder.trim()
      ? params.input.kbHolder.trim()
      : "";
  const kbTextBody =
    params.ext === ".txt" || params.ext === ".md"
      ? new TextDecoder("utf-8", { fatal: true }).decode(params.sourceBytes)
      : "";

  const record = await serializedKnowledgeBase(kbRoot, async () => {
    const kb = new KnowledgeBase(ctx.host, kbRoot);
    const subject = await kb.get(params.vaultId, "subject");
    const holder =
      kbHolderInput ||
      (typeof subject.fields.legalName === "string"
        ? subject.fields.legalName.trim()
        : "");
    const fields: Record<string, string> = {
      type: kbType,
      title: kbTitle,
      ...(kbValidUntil ? { validUntil: kbValidUntil } : {}),
      ...(holder ? { holder } : {}),
    };
    const created = await kb.save(params.vaultId, {
      action: "create",
      kind: "record",
      fields,
      body: kbTextBody,
    });
    try {
      for (let i = 0; i < params.pageBuffers.length; i++) {
        await kb.save(params.vaultId, {
          action: "attach_file",
          kind: "record",
          id: created.id,
          file: {
            fileName: `${params.base}-p${i + 1}.png`,
            bytes: params.pageBuffers[i],
          },
        });
      }
      await kb.save(params.vaultId, {
        action: "attach_file",
        kind: "record",
        id: created.id,
        file: {
          fileName: `${params.base}${params.ext}`,
          bytes: params.sourceBytes,
        },
      });
      return await kb.verify(params.vaultId, "record", created.id, []);
    } catch (kbError) {
      await kb
        .deleteEntry(params.vaultId, "record", created.id, "human")
        .catch(() => {});
      throw kbError;
    }
  });
  invalidateProjectSnapshotCache();
  return { kbRoot, record, kbTitle };
}

async function rollbackKbRecordBestEffort(
  ctx: WorkbenchHostContext,
  kbRoot: string,
  vaultId: string,
  recordId: string,
): Promise<void> {
  await serializedKnowledgeBase(kbRoot, async () => {
    await new KnowledgeBase(ctx.host, kbRoot).deleteEntry(
      vaultId,
      "record",
      recordId,
      "human",
    );
  }).catch(() => {});
  invalidateProjectSnapshotCache();
}
