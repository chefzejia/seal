import fs from "node:fs/promises";
import path from "node:path";
import { homedir } from "node:os";
import { randomUUID } from "node:crypto";
import type { HostPort } from "../../core/host.js";
import {
  computeProjectStamp,
  executeProjectCommand,
  executeProjectCommandUnlocked,
  invalidateProjectSnapshotCache,
  readProjectSnapshot,
  serializedProject,
  serializedProjectRead,
} from "../project-service.js";
import { KnowledgeBase } from "../../core/kb/index.js";
import { mapWithConcurrency, OUTLINE_MATERIAL_MIMES } from "../shell-shared.js";
import {
  assertKnowledgeBaseTree,
  knowledgeBasesRoot,
  serializedKnowledgeBase,
} from "../knowledge-base-service.js";
import { assertOutputIsolation } from "../output-isolation.js";
import {
  confirmPending,
  acceptChange,
  markCoverage,
  reviewHint,
  type DraftReviewCache,
} from "../../core/bid/human-review.js";
import { requirementCoverageDigest } from "../../core/bid/requirements.js";
import { isSafeMaterialPath } from "../../core/bid/outline.js";
import { finalizeDraftMarkers } from "../../core/bid/finalize.js";
import { checkIdentity } from "../../core/bid/check.js";
import { invalidDates } from "../../core/bid/dates.js";
import { readableParagraphs } from "../../core/docx/read-document.js";
import { validatePackageStructure } from "../../core/docx/package-structure.js";
import { validatePackageImages } from "../../core/docx/package-images.js";
import { auditImageLayout } from "../../core/docx/layout.js";
import { sealCopyRanges, sealRanges } from "../../core/docx/seal-ranges.js";
import { resolveAddress } from "../../core/docx/addresses.js";
import { editableText } from "../../core/docx/visible-surgery.js";
import type { Difference } from "../../core/docx/compare.js";
import { reviewPage } from "../../workbench/review.js";
import { buildRequirementsView } from "../../workbench/requirements.js";
import { summarizeVaultOverview } from "../../workbench/knowledge.js";
import {
  OUTLINE_PDF_MAX_PAGES,
  currentEnvironment,
  decode,
  encoder,
  ensureContainedDirectory,
  fileList,
  identifier,
  itemsFor,
  message,
  nativeSha256Hex,
  outlineSummaryFor,
  persistSealedLedger,
  readBinding,
  regular,
  required,
  resolveVaultName,
} from "./workbench-host-utils.js";
import {
  outlineConfirmOp,
  outlineExcludeKbOp,
  outlineGetOp,
  outlinePromoteMaterialToKbOp,
  outlineRestoreKbOp,
  outlineSaveOp,
  outlineUploadMaterialOp,
  outlineVerifyKbOp,
  typographyClearOp,
} from "./workbench-outline-ops.js";
import { kbFileOp, kbOp } from "./workbench-kb-ops.js";

export { OUTLINE_PDF_MAX_PAGES, ensureContainedDirectory };

/** Owner-carrier entrypoints; never register these methods as Agent tools or CLI commands. */
export class WorkbenchHost {
  readonly home: string;
  constructor(readonly host: HostPort) {
    this.home = path.resolve(
      process.env.SEAL_HOME ?? path.join(homedir(), ".seal"),
    );
  }

  async status() {
    const manifest = JSON.parse(
      await fs.readFile(
        new URL("../../../package.json", import.meta.url),
        "utf8",
      ),
    );
    return {
      version: manifest.version as string,
      home: this.home,
      knowledgeBasesRoot: knowledgeBasesRoot(),
      temporaryDirectory: process.env.TMPDIR ?? null,
      environment: currentEnvironment(),
    };
  }

  async projectRoot(id: unknown): Promise<string> {
    const directory = path.join(this.home, "projects", identifier(id));
    const physical = await fs.realpath(directory);
    if (
      physical !== directory ||
      !physical.startsWith(path.join(this.home, "projects") + path.sep)
    )
      throw new Error("项目路径越界");
    return physical;
  }

  private async computeProjectStamp(root: string): Promise<string> {
    return computeProjectStamp(this.host, root);
  }

  async projectStamp(input: Record<string, unknown>) {
    const selected = input.projectId ?? (await this.projectForCwd(input.cwd));
    if (!selected) return { kind: "not_project" as const };
    const id = required(selected, "项目");
    const root = await this.projectRoot(id);
    return {
      kind: "project" as const,
      projectId: id,
      stamp: await this.computeProjectStamp(root),
    };
  }

  async projectForCwd(cwd: unknown) {
    if (typeof cwd !== "string" || !path.isAbsolute(cwd)) return null;
    try {
      const physical = await fs.realpath(cwd),
        id = path.basename(physical);
      return (await this.projectRoot(id)) === physical ? id : null;
    } catch {
      return null;
    }
  }


  async overview() {
    let projectEntries: string[];
    try {
      projectEntries = await fs.readdir(path.join(this.home, "projects"));
    } catch (error) {
      if ((error as NodeJS.ErrnoException).code !== "ENOENT") throw error;
      projectEntries = [];
    }
    const projects = await mapWithConcurrency(
      projectEntries,
      4,
      async (id): Promise<Record<string, unknown>> => {
        try {
          const root = await this.projectRoot(id);
          const snapshot = await serializedProjectRead(root, () =>
            readProjectSnapshot(this.host, root),
          );
          const binding = await readBinding(root);
          return {
            id,
            root,
            project: snapshot.project,
            ready: snapshot.ready,
            counts: snapshot.counts,
            outlineSummary: outlineSummaryFor(snapshot),
            binding,
          };
        } catch (error) {
          return { id, error: message(error) };
        }
      },
    );
    const vaultRoot = knowledgeBasesRoot();
    assertKnowledgeBaseTree(vaultRoot);
    let vaultEntries: string[];
    try {
      vaultEntries = await fs.readdir(vaultRoot);
    } catch (error) {
      if ((error as NodeJS.ErrnoException).code !== "ENOENT") throw error;
      vaultEntries = [];
    }
    const kb = new KnowledgeBase(this.host, vaultRoot),
      date = new Date().toISOString().slice(0, 10);
    const vaults = await mapWithConcurrency(
      vaultEntries,
      4,
      async (id): Promise<Record<string, unknown>> => {
        try {
          const metadata = await kb.metadata(id),
            subject = await kb.get(id, "subject"),
            health = await kb.health(id, date, { checkImages: "none" }),
            pendingBatches = await kb.listPendingBatches(id);
          return {
            ...metadata,
            creditCode: subject.fields.creditCode,
            ...summarizeVaultOverview({
              records: health.records,
              materials: health.materials ?? [],
              issues: health.issues,
              subject,
              pendingBatches,
            }),
          };
        } catch (error) {
          return { vaultId: id, error: message(error) };
        }
      },
    );
    const vaultNameById = new Map<string, string>();
    for (const vault of vaults) {
      if (
        typeof vault.vaultId === "string" &&
        typeof vault.name === "string" &&
        !vault.error
      ) {
        vaultNameById.set(vault.vaultId, vault.name);
      }
    }
    for (const project of projects) {
      const meta = project.project as { vaultId?: string | null } | undefined;
      if (meta) {
        project.vaultName =
          typeof meta.vaultId === "string" && meta.vaultId
            ? (vaultNameById.get(meta.vaultId) ?? null)
            : null;
      }
    }
    return { projects, vaults, environment: currentEnvironment() };
  }

  async create(input: Record<string, unknown>) {
    const id = `project-${randomUUID()}`,
      root = path.join(this.home, "projects", id),
      files = fileList(input.files);
    await fs.mkdir(path.dirname(root), { recursive: true });
    assertOutputIsolation({ directories: [root] }, { files });
    const projectName = required(input.name, "项目名称");
    const deadline = required(input.deadline, "截标日");
    const workflowMode =
      input.workflowMode === undefined ? "outline_first" : input.workflowMode;
    if (workflowMode !== "outline_first" && workflowMode !== "direct") {
      throw new Error("编制模式必须为 outline_first 或 direct");
    }
    const kbRoot = knowledgeBasesRoot();
    assertKnowledgeBaseTree(kbRoot);
    return serializedKnowledgeBase(kbRoot, async () => {
      let vaultName: string | null = null;
      let vaultId: string | undefined;
      if (typeof input.vaultId === "string" && input.vaultId) {
        const metadata = await new KnowledgeBase(this.host, kbRoot).metadata(
          input.vaultId,
        );
        vaultName = metadata.name;
        vaultId = input.vaultId;
      }
      const project = await executeProjectCommand(this.host, {
        action: "init",
        root,
        name: projectName,
        deadline,
        workflowMode,
        tenders: files,
        ...(vaultId !== undefined ? { vaultId } : {}),
      });
      return { id, root, project, vaultName };
    });
  }

  async deleteProject(input: Record<string, unknown>) {
    const projectId = identifier(input.projectId);
    const projectsRoot = path.join(this.home, "projects");
    let physicalProjectsRoot: string;
    try {
      const rootStat = await fs.lstat(projectsRoot);
      if (rootStat.isSymbolicLink() || !rootStat.isDirectory()) {
        throw new Error("项目根目录无效");
      }
      physicalProjectsRoot = await fs.realpath(projectsRoot);
    } catch (error) {
      if ((error as NodeJS.ErrnoException).code === "ENOENT") {
        throw new Error("项目不存在");
      }
      throw error;
    }
    const target = path.join(projectsRoot, projectId);
    let targetStat;
    try {
      targetStat = await fs.lstat(target);
    } catch (error) {
      if ((error as NodeJS.ErrnoException).code === "ENOENT") {
        throw new Error("项目不存在");
      }
      throw error;
    }
    if (targetStat.isSymbolicLink() || !targetStat.isDirectory()) {
      throw new Error("项目目录无效（不能为符号链接）");
    }
    const physicalRoot = await fs.realpath(target);
    if (physicalRoot !== path.join(physicalProjectsRoot, projectId)) {
      throw new Error("项目路径越界");
    }
    return serializedProject(physicalRoot, async () => {
      if (this.host.ledgerAnchorPath) {
        const anchorCandidates = new Set<string>([
          await this.host.ledgerAnchorPath(physicalRoot, false),
        ]);
        if (target !== physicalRoot) {
          anchorCandidates.add(await this.host.ledgerAnchorPath(target, false));
        }
        for (const anchorPath of anchorCandidates) {
          try {
            const anchorStat = await fs.lstat(anchorPath);
            if (anchorStat.isFile() && !anchorStat.isSymbolicLink()) {
              await fs.unlink(anchorPath);
            }
          } catch (error) {
            if ((error as NodeJS.ErrnoException).code !== "ENOENT") {
              throw error;
            }
          }
        }
      }
      await fs.rm(physicalRoot, { recursive: true, force: false });
      return { deleted: true, projectId };
    });
  }

  async bind(input: Record<string, unknown>) {
    const root = await this.projectRoot(input.projectId);
    const binding = {
      workspaceId: required(input.workspaceId, "工作区"),
      sessionId: required(input.sessionId, "会话"),
    };
    await this.host.writeFiles!([
      {
        path: path.join(root, "ui-binding.json"),
        data: encoder.encode(JSON.stringify(binding)),
      },
    ]);
    invalidateProjectSnapshotCache(root);
    return binding;
  }

  async review(input: Record<string, unknown>) {
    const selected = input.projectId ?? (await this.projectForCwd(input.cwd));
    if (!selected) return { kind: "not_project" as const };
    const id = required(selected, "项目");
    const root = await this.projectRoot(id);
    return serializedProjectRead(root, async () => {
      const snapshot = await readProjectSnapshot(this.host, root),
        items = await itemsFor(snapshot);
      let exported: { revision: string; files: string[] } | null = null;
      try {
        exported = JSON.parse(
          await fs.readFile(
            await regular(path.join(root, "final/export.json")),
            "utf8",
          ),
        );
      } catch (error) {
        if ((error as NodeJS.ErrnoException).code !== "ENOENT") throw error;
      }
      const vaultName = await resolveVaultName(this.host, snapshot.project.vaultId);
      const projectStamp = await this.computeProjectStamp(root);
      return {
        kind: "project" as const,
        projectId: id,
        project: snapshot.project,
        vaultName,
        revision: snapshot.revision,
        projectStamp,
        ready: snapshot.ready,
        complete: snapshot.complete,
        counts: snapshot.counts,
        blockingCounts: snapshot.blockingCounts,
        outlineSummary: outlineSummaryFor(snapshot),
        typography: snapshot.typography,
        groups: reviewPage(
          items,
          input.pages as Record<string, number> | undefined,
          undefined,
          input.sections as Record<string, string> | undefined,
        ),
        limitations: snapshot.reports.flatMap((report) => report.limitations),
        exported: exported
          ? { ...exported, stale: exported.revision !== snapshot.revision }
          : null,
      };
    });
  }

  async requirements(input: Record<string, unknown>) {
    const selected = input.projectId ?? (await this.projectForCwd(input.cwd));
    if (!selected) return { kind: "not_project" as const };
    const id = required(selected, "项目");
    const root = await this.projectRoot(id);
    const offset = input.offset === undefined ? 0 : Number(input.offset);
    const limit = input.limit === undefined ? 25 : Number(input.limit);
    return serializedProjectRead(root, async () => {
      const snapshot = await readProjectSnapshot(this.host, root);
      const view = buildRequirementsView({
        state: snapshot.requirements,
        c12: snapshot.requirementResults.C12,
        c14: snapshot.requirementResults.C14,
        validMarks: snapshot.coverageSummary.validMarks,
        expiredIds: snapshot.coverageSummary.expiredIds,
        drafts: snapshot.project.drafts,
        offset,
        limit,
      });
      return {
        projectKind: "project" as const,
        projectId: id,
        project: snapshot.project,
        revision: snapshot.revision,
        ...view,
      };
    });
  }

  async cover(input: Record<string, unknown>) {
    if (
      [
        "requirement",
        "response",
        "authorization",
        "covered",
        "fingerprint",
      ].some((key) => Object.hasOwn(input, key))
    ) {
      throw new Error(
        "人工覆盖只能由宿主重读实际内容签名，客户端不得传入内容或签名",
      );
    }
    const root = await this.projectRoot(input.projectId);
    const expectedRevision = required(
      input.expectedRevision ?? input.revision,
      "修订版本",
    );
    const id = required(input.id, "要求编号");
    const draft = required(input.draft, "分册");
    const address = required(input.address, "响应地址");
    return serializedProject(root, async () => {
      const snapshot = await readProjectSnapshot(this.host, root, { cache: false });
      if (snapshot.revision !== expectedRevision) {
        throw new Error(
          "版本冲突：草稿、要求清单或资料已变化。输入已保留，请刷新后重新核对。",
        );
      }
      if (!snapshot.secret || !snapshot.ledger.integrity) {
        throw new Error("台账或授权密钥无法核验");
      }
      if (snapshot.requirements.kind !== "value") {
        throw new Error("要求清单尚未建立或无法读取");
      }
      const requirement = snapshot.requirements.items.find(
        (item) => item.id === id,
      );
      if (!requirement) throw new Error("要求不存在，请刷新后重试");
      const volume = snapshot.volumes.find((item) => item.name === draft);
      if (!volume) throw new Error("分册不存在");
      if (snapshot.ledger.drafts[draft] !== nativeSha256Hex(volume.draft)) {
        throw new Error("草稿在 Seal 之外发生变化，不能签发覆盖标记");
      }
      const xml = decode(
        (await validatePackageStructure(volume.draft)).get(
          "word/document.xml",
        )!,
      );
      const responseText = editableText(resolveAddress(xml, address).xml);
      if (!responseText.trim()) {
        throw new Error(
          "所选响应位置没有可见文本内容，请选择包含响应文字的段落或单元格",
        );
      }
      const ledger = structuredClone(snapshot.ledger);
      await markCoverage(
        ledger,
        {
          id: requirement.id,
          draft,
          address,
          requirement: requirementCoverageDigest(requirement),
          response: responseText,
        },
        {
          root,
          vaultId: snapshot.project.vaultId,
          deadline: snapshot.project.deadline,
        },
        snapshot.secret,
      );
      await persistSealedLedger(this.host, root, snapshot.anchor.path, ledger, snapshot.secret);
      return { saved: true, id: requirement.id, draft, address };
    });
  }

  async act(input: Record<string, unknown>) {
    const root = await this.projectRoot(input.projectId);
    return serializedProject(root, async () => {
      const snapshot = await readProjectSnapshot(this.host, root, { cache: false });
      if (snapshot.revision !== input.revision)
        throw new Error(
          "版本冲突：草稿或资料已变化。输入已保留，请刷新后重新核对。",
        );
      const section =
        input.section === undefined
          ? undefined
          : required(input.section, "分节");
      if (section !== undefined && typeof input.group !== "string")
        throw new Error("分节批量操作需要指定类别");
      const action = required(input.action, "操作");
      if (
        typeof input.group === "string" &&
        ((action === "accept" && input.group !== "bracketText") ||
          (action === "review" && input.group !== "C03") ||
          (action === "confirm" && !input.group.startsWith("pending:")) ||
          !["confirm", "accept", "review"].includes(action))
      )
        throw new Error("该类别不支持批量操作");
      const rows = await itemsFor(snapshot),
        keys =
          typeof input.group === "string"
            ? rows
                .filter(
                  (row) =>
                    row.group === input.group &&
                    (section === undefined || row.sectionKey === section),
                )
                .map((row) => row.key)
            : input.keys;
      if (
        !Array.isArray(keys) ||
        !keys.length ||
        keys.some((key) => typeof key !== "string") ||
        new Set(keys).size !== keys.length
      )
        throw new Error("请选中有效审阅项");
      const selected = keys.map((key) => {
        const row = rows.find((item) => item.key === key);
        if (!row) throw new Error("审阅项已失效，请刷新");
        return row;
      });
      if (
        ![
          "confirm",
          "accept",
          "review",
          "confirm_accept",
          "modify",
          "finalize",
        ].includes(action)
      )
        throw new Error("不支持的人工操作");
      if (action === "modify") {
        if (selected.length !== 1 || !selected[0].actions.includes("modify"))
          throw new Error("该审阅项不支持直接修改");
        const row = selected[0],
          value =
            typeof input.value === "string"
              ? input.value
              : required(input.value, "修改内容");
        await executeProjectCommandUnlocked(this.host, {
          action: "edit",
          project: root,
          draft: row.draft,
          ops: [{ op: "replace", at: row.address, find: row.value, value }],
        });
        return { saved: true };
      }
      if (action === "finalize") throw new Error("请使用独立的项目定稿操作");
      const context = {
        root,
        vaultId: snapshot.project.vaultId,
        deadline: snapshot.project.deadline,
      };
      if (!snapshot.secret || !snapshot.ledger.integrity)
        throw new Error("台账或授权密钥无法核验");
      const ledger = structuredClone(snapshot.ledger);
      const xmlByDraft = new Map<string, string>();
      const reviewCacheByDraft = new Map<string, DraftReviewCache>();
      const volumeByDraft = new Map(
        snapshot.volumes.map((volume) => [volume.name, volume]),
      );
      const reportByDraft = new Map(
        snapshot.reports.map((report) => [report.draft, report]),
      );
      const draftXml = async (
        draft: string,
      ): Promise<{ xml: string; cache: DraftReviewCache }> => {
        const cached = xmlByDraft.get(draft);
        if (cached !== undefined) {
          return { xml: cached, cache: reviewCacheByDraft.get(draft)! };
        }
        const volume = volumeByDraft.get(draft);
        if (!volume) throw new Error("分册不存在");
        const parts =
          volume.draftParts ?? (await validatePackageStructure(volume.draft));
        const xml = decode(parts.get("word/document.xml")!);
        const cache: DraftReviewCache = { parts };
        xmlByDraft.set(draft, xml);
        reviewCacheByDraft.set(draft, cache);
        return { xml, cache };
      };
      for (const row of selected) {
        const wantsConfirm =
            action === "confirm" || action === "confirm_accept",
          wantsAccept = action === "accept" || action === "confirm_accept";
        if (
          (wantsConfirm && !row.actions.includes("confirm")) ||
          (wantsAccept && !row.actions.includes("accept")) ||
          (action === "review" && !row.actions.includes("review"))
        )
          throw new Error("此项不支持所选人工操作");
        const { xml, cache } = await draftXml(row.draft);
        if (wantsConfirm)
          for (const id of row.pendingIds)
            await confirmPending(
              ledger,
              row.draft,
              id,
              xml,
              context,
              snapshot.secret,
              cache,
            );
        if (wantsAccept)
          for (const id of row.differenceIds) {
            const report = reportByDraft.get(row.draft)!;
            const difference = [
              ...report.results.C06,
              ...report.results.C07,
            ].find((value) => (value as Difference).id === id) as
              | Difference
              | undefined;
            if (!difference) throw new Error("原文改动已失效");
            await acceptChange(
              ledger,
              row.draft,
              difference,
              context,
              snapshot.secret,
            );
          }
        if (action === "review")
          for (const id of row.hintIds)
            await reviewHint(
              ledger,
              row.draft,
              id,
              xml,
              context,
              snapshot.secret,
              typeof input.reason === "string"
                ? input.reason
                : "人工确认无需填写",
              cache,
            );
      }
      await persistSealedLedger(this.host, root, snapshot.anchor.path, ledger, snapshot.secret);
      return { saved: true, processed: selected.length };
    });
  }

  async finalize(input: Record<string, unknown>) {
    const root = await this.projectRoot(input.projectId);
    return serializedProject(root, async () => {
      const snapshot = await readProjectSnapshot(this.host, root, { cache: false });
      if (snapshot.revision !== input.revision)
        throw new Error("版本冲突，请重新检查后导出");
      if (!snapshot.ready || !snapshot.secret)
        throw new Error("定稿闸门未通过，请先处理全部分册的阻断项");
      const files = [];
      for (const volume of snapshot.volumes) {
        const data = await finalizeDraftMarkers(this.host, {
          name: volume.name,
          root,
          draft: volume.draft,
          base: volume.base,
          project: snapshot.project,
          ledger: snapshot.ledger,
          secret: snapshot.secret,
          anchor: snapshot.anchor.value,
        });
        const parts = await validatePackageStructure(data),
          xml = decode(parts.get("word/document.xml")!);
        const blocks = readableParagraphs(parts);
        const postcheck = {
          C01: await validatePackageImages(parts, this.host),
          C09: snapshot.identity
            ? checkIdentity(blocks, snapshot.identity)
            : [],
          C10: [...sealRanges(xml), ...sealCopyRanges(xml)].filter((range) =>
            range.name.startsWith("_Seal_"),
          ),
          C11: blocks.flatMap((block) => invalidDates(block.text)),
          C16: auditImageLayout(
            xml,
            decode(parts.get("word/styles.xml") ?? new Uint8Array()),
          ),
        };
        for (const [code, issues] of Object.entries(postcheck))
          if (issues.length)
            throw new Error(`终稿复检失败：${volume.name} ${code}`);
        files.push({
          path: path.join(root, "final", `${volume.name}.docx`),
          data,
        });
      }
      assertOutputIsolation(
        { files: files.map((file) => file.path) },
        {
          files: snapshot.volumes.flatMap((volume) => [
            volume.file,
            volume.file.replace(/\.docx$/, ".base.docx"),
          ]),
          directories: [path.join(root, "tender")],
        },
      );
      const exported = {
        revision: snapshot.revision,
        files: snapshot.volumes.map((volume) => volume.name),
        exportedAt: new Date().toISOString(),
      };
      files.push({
        path: path.join(root, "final/export.json"),
        data: encoder.encode(JSON.stringify(exported)),
      });
      await this.host.writeFiles!(files);
      return exported;
    });
  }

  async preview(input: Record<string, unknown>) {
    const root = await this.projectRoot(input.projectId),
      name = identifier(input.draft);
    const snapshot = await serializedProjectRead(root, () =>
      readProjectSnapshot(this.host, root),
    );
    const volume = snapshot.volumes.find((volume) => volume.name === name);
    if (!volume || !this.host.renderDocxPages)
      throw new Error("分册或宿主渲染能力不可用");
    const digest = nativeSha256Hex(volume.draft),
      directory = path.join(root, "review", `${name}-${digest}`);
    await fs.mkdir(directory, { recursive: true });
    const copied = path.join(directory, "preview.docx");
    await this.host.writeBytes(copied, volume.draft);
    const pages = await this.host.renderDocxPages(
      copied,
      path.join(directory, "pages"),
    );
    const current = await serializedProjectRead(root, () =>
      readProjectSnapshot(this.host, root),
    );
    if (current.revision !== snapshot.revision)
      throw new Error("渲染期间草稿已变化，请重新预览");
    return {
      digest,
      pages: pages.map((_, index) => ({
        page: index + 1,
        file: path.relative(root, pages[index]),
      })),
      revision: snapshot.revision,
    };
  }

  async file(
    input: Record<string, unknown>,
  ): Promise<{ bytes: Uint8Array; name: string; type: string }> {
    const root = await this.projectRoot(input.projectId);
    if (typeof input.preview === "string") {
      if (
        !/^review\/[\p{L}\p{N}_ -]+-[a-f0-9]{64}\/pages\/page-\d+\.png$/u.test(
          input.preview,
        )
      )
        throw new Error("预览页路径无效");
      return {
        bytes: await fs.readFile(await regular(path.join(root, input.preview))),
        name: path.basename(input.preview),
        type: "image/png",
      };
    }
    if (typeof input.material === "string") {
      if (!isSafeMaterialPath(input.material)) {
        throw new Error("项目材料路径无效");
      }
      const materialsDir = path.join(root, "materials");
      const dirStat = await fs.lstat(materialsDir);
      if (dirStat.isSymbolicLink() || !dirStat.isDirectory()) {
        throw new Error("项目材料目录无效");
      }
      const materialsRoot = await fs.realpath(materialsDir);
      const physical = await regular(path.join(root, input.material));
      const rel = path.relative(materialsRoot, physical);
      if (
        !rel ||
        rel === ".." ||
        rel.startsWith(`..${path.sep}`) ||
        path.isAbsolute(rel)
      ) {
        throw new Error("项目材料路径越界");
      }
      const ext = path.extname(physical).toLowerCase();
      return {
        bytes: await fs.readFile(physical),
        name: path.basename(physical),
        type: OUTLINE_MATERIAL_MIMES[ext] ?? "application/octet-stream",
      };
    }
    const draft = identifier(input.draft),
      snapshot = await serializedProjectRead(root, () =>
        readProjectSnapshot(this.host, root),
      );
    if (!snapshot.project.drafts.includes(draft)) throw new Error("分册不存在");
    const directory = input.final === "true" ? "final" : "draft";
    if (directory === "final") {
      const exported = JSON.parse(
        await fs.readFile(
          await regular(path.join(root, "final/export.json")),
          "utf8",
        ),
      );
      if (exported.revision !== snapshot.revision)
        throw new Error("终稿已过时，请重新导出");
    }
    return {
      bytes: await fs.readFile(
        await regular(path.join(root, directory, `${draft}.docx`)),
      ),
      name: `${draft}.docx`,
      type: "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
    };
  }

  async outlineGet(input: Record<string, unknown>) {
    return outlineGetOp(this, input);
  }

  async outlineSave(input: Record<string, unknown>) {
    return outlineSaveOp(this, input);
  }

  async outlineUploadMaterial(input: Record<string, unknown>) {
    return outlineUploadMaterialOp(this, input);
  }

  async outlineVerifyKb(input: Record<string, unknown>) {
    return outlineVerifyKbOp(this, input);
  }

  async outlinePromoteMaterialToKb(input: Record<string, unknown>) {
    return outlinePromoteMaterialToKbOp(this, input);
  }

  async outlineConfirm(input: Record<string, unknown>) {
    return outlineConfirmOp(this, input);
  }

  async typographyClear(input: Record<string, unknown>) {
    return typographyClearOp(this, input);
  }

  async outlineExcludeKb(input: Record<string, unknown>) {
    return outlineExcludeKbOp(this, input);
  }

  async outlineRestoreKb(input: Record<string, unknown>) {
    return outlineRestoreKbOp(this, input);
  }

  async kb(input: Record<string, unknown>) {
    return kbOp(this, input);
  }

  async kbFile(input: Record<string, unknown>) {
    return kbFileOp(this, input);
  }
}

export interface OwnerConnection {
  fetch: {
    register(route: {
      path: string;
      methods: string[];
      requestBody?: "buffered";
      fetch(request: Request): Promise<Response>;
    }): () => Promise<void>;
  };
}
export function registerWorkbenchRoutes(
  connection: OwnerConnection,
  service: WorkbenchHost,
): Array<() => Promise<void>> {
  const json = (value: unknown, status = 200) =>
    new Response(JSON.stringify(value), {
      status,
      headers: {
        "Content-Type": "application/json",
        "Cache-Control": "no-store",
      },
    });
  const safely =
    (operation: (request: Request) => Promise<Response>) =>
    async (request: Request) => {
      try {
        return await operation(request);
      } catch (error) {
        const reason = message(error);
        return json({ error: reason }, reason.includes("版本冲突") ? 409 : 400);
      }
    };
  return [
    connection.fetch.register({
      path: "/api/seal/status",
      methods: ["GET"],
      requestBody: "buffered",
      fetch: safely(async () => json(await service.status())),
    }),
    connection.fetch.register({
      path: "/api/seal/action",
      methods: ["POST"],
      requestBody: "buffered",
      fetch: safely(async (request) => {
        const body = (await request.json()) as Record<string, unknown>;
        if (!body || typeof body !== "object" || Array.isArray(body))
          throw new Error("请求格式无效");
        const operation = required(body.operation, "操作");
        const handlers: Record<
          string,
          (input: Record<string, unknown>) => Promise<unknown>
        > = {
          overview: () => service.overview(),
          create: (input) => service.create(input),
          delete_project: (input) => service.deleteProject(input),
          bind: (input) => service.bind(input),
          project_stamp: (input) => service.projectStamp(input),
          review: (input) => service.review(input),
          act: (input) => service.act(input),
          finalize: (input) => service.finalize(input),
          preview: (input) => service.preview(input),
          kb: (input) => service.kb(input),
          requirements: (input) => service.requirements(input),
          cover: (input) => service.cover(input),
          outline_get: (input) => service.outlineGet(input),
          outline_save: (input) => service.outlineSave(input),
          outline_upload_material: (input) =>
            service.outlineUploadMaterial(input),
          outline_verify_kb: (input) => service.outlineVerifyKb(input),
          outline_promote_material_to_kb: (input) =>
            service.outlinePromoteMaterialToKb(input),
          outline_exclude_kb: (input) => service.outlineExcludeKb(input),
          outline_restore_kb: (input) => service.outlineRestoreKb(input),
          outline_confirm: (input) => service.outlineConfirm(input),
          typography_clear: (input) => service.typographyClear(input),
        };
        if (!handlers[operation]) throw new Error("操作不存在");
        return json(await handlers[operation](body));
      }),
    }),
    connection.fetch.register({
      path: "/api/seal/file",
      methods: ["GET"],
      requestBody: "buffered",
      fetch: safely(async (request) => {
        const file = await service.file(
          Object.fromEntries(new URL(request.url).searchParams),
        );
        return new Response(Buffer.from(file.bytes), {
          headers: {
            "Content-Type": file.type,
            "Cache-Control": "no-store",
            "Content-Disposition": `inline; filename*=UTF-8''${encodeURIComponent(file.name)}`,
          },
        });
      }),
    }),
    connection.fetch.register({
      path: "/api/seal/kb-file",
      methods: ["GET"],
      requestBody: "buffered",
      fetch: safely(async (request) => {
        const file = await service.kbFile(
          Object.fromEntries(new URL(request.url).searchParams),
        );
        return new Response(Buffer.from(file.bytes), {
          headers: {
            "Content-Type": file.type,
            "Cache-Control": "no-store",
            "Content-Disposition": `inline; filename*=UTF-8''${encodeURIComponent(file.name)}`,
          },
        });
      }),
    }),
  ];
}
