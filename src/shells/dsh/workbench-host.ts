import fs from "node:fs/promises";
import path from "node:path";
import { homedir } from "node:os";
import { randomUUID } from "node:crypto";
import type { HostPort } from "../../core/host.js";
import {
  clearTypographyFile,
  readProjectSnapshot,
  runProject,
  runProjectUnlocked,
  writeOutlineFile,
} from "../cli/project-v2.js";
import { serializedProject } from "../cli/project-operations.js";
import { runKnowledgeBase } from "../cli/kb.js";
import { KnowledgeBase } from "../../core/kb/index.js";
import type {
  KbInclusionPolicy,
  KbKind,
  KbReuseMode,
} from "../../core/kb/types.js";
import {
  assertKnowledgeBaseTree,
  knowledgeBasesRoot,
  serializedKnowledgeBase,
} from "../knowledge-base-service.js";
import { assertOutputIsolation } from "../output-isolation.js";
import {
  detectLibreOfficeStatus,
  isPopplerPdfEngine,
} from "../node-host.js";
import {
  confirmPending,
  acceptChange,
  markCoverage,
  reviewHint,
  type DraftReviewCache,
} from "../../core/bid/human-review.js";
import { requirementCoverageDigest } from "../../core/bid/requirements.js";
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
import { sealLedger } from "../../core/bid/ledger-integrity.js";
import { finalizeDraftMarkers } from "../../core/bid/finalize.js";
import { checkIdentity } from "../../core/bid/check.js";
import { invalidDates } from "../../core/bid/dates.js";
import { readableParagraphs } from "../../core/docx/read-document.js";
import { outline, xmlAttributes } from "../../core/docx/outline.js";
import {
  resolveRelationshipTarget,
  validatePackageStructure,
} from "../../core/docx/package-structure.js";
import { parseDocumentBody, xmlElements } from "../../core/docx/xml.js";
import { validatePackageImages } from "../../core/docx/package-images.js";
import { auditImageLayout } from "../../core/docx/layout.js";
import { sealCopyRanges, sealRanges } from "../../core/docx/seal-ranges.js";
import { resolveAddress } from "../../core/docx/addresses.js";
import { editableText } from "../../core/docx/visible-surgery.js";
import { sha256Hex } from "../../core/docx/zip.js";
import type { Difference } from "../../core/docx/compare.js";
import {
  reviewItems,
  reviewPage,
  type DraftOutlineHint,
  type ReviewItem,
} from "../../workbench/review.js";
import { buildRequirementsView } from "../../workbench/requirements.js";
import {
  bindEvidenceToNode,
  buildOutlineExecutionPrompt,
  buildOutlineView,
} from "../../workbench/outline.js";
import {
  buildKnowledgeCatalog,
  summarizeVaultOverview,
} from "../../workbench/knowledge.js";

type Snapshot = Awaited<ReturnType<typeof readProjectSnapshot>>;
const encoder = new TextEncoder();
const decode = (bytes: Uint8Array) =>
  new TextDecoder("utf-8", { fatal: true }).decode(bytes);
const message = (error: unknown) =>
  error instanceof Error ? error.message : String(error);
function required(value: unknown, label: string): string {
  if (typeof value !== "string" || !value.trim())
    throw new Error(`${label}不能为空`);
  return value;
}
function identifier(value: unknown): string {
  const id = required(value, "编号");
  if (!/^[\p{L}\p{N}_ -]{1,120}$/u.test(id))
    throw new Error("编号包含非法字符");
  return id;
}
function fileList(value: unknown): string[] {
  if (
    !Array.isArray(value) ||
    !value.length ||
    value.some((file) => typeof file !== "string" || !path.isAbsolute(file))
  )
    throw new Error("请选择本机文件");
  return value as string[];
}
async function regular(file: string): Promise<string> {
  const physical = await fs.realpath(file),
    stat = await fs.lstat(file);
  if (
    physical !== path.resolve(file) ||
    stat.isSymbolicLink() ||
    !stat.isFile() ||
    stat.nlink !== 1
  )
    throw new Error("文件必须是隔离目录中的普通文件");
  return physical;
}
async function itemsFor(snapshot: Snapshot): Promise<ReviewItem[]> {
  const blocks = new Map<string, string>();
  const outlines: DraftOutlineHint[] = [];
  for (const volume of snapshot.volumes) {
    try {
      const parts = await validatePackageStructure(volume.draft);
      for (const block of readableParagraphs(parts))
        blocks.set(`${volume.name}:${block.address}`, block.text);
      try {
        const docXml = decode(parts.get("word/document.xml")!);
        const relsXml = parts.has("word/_rels/document.xml.rels")
          ? decode(parts.get("word/_rels/document.xml.rels")!)
          : "";
        const stylesTarget = relsXml
          ? xmlElements(relsXml)
              .filter((el) => el.name.split(":").pop() === "Relationship")
              .map((el) => xmlAttributes(relsXml, el))
              .find(
                (attrs) =>
                  attrs.get("Type")?.split("/").pop() === "styles" &&
                  attrs.get("TargetMode") !== "External",
              )
              ?.get("Target")
          : undefined;
        const stylesPath = stylesTarget
          ? resolveRelationshipTarget("word/", stylesTarget)
          : "word/styles.xml";
        const stylesXml = parts.has(stylesPath)
          ? decode(parts.get(stylesPath)!)
          : "";
        const bodyBlocks = parseDocumentBody(docXml).blocks.filter(
          (block) => block.kind === "paragraph" || block.kind === "table",
        );
        outlines.push({
          draft: volume.name,
          blockOrder: bodyBlocks.map(
            (block) =>
              `${block.kind === "paragraph" ? "p" : "t"}:${block.index}`,
          ),
          sections: outline(docXml, stylesXml).map((section) => ({
            address: section.from,
            from: section.from,
            to: section.to,
            level: section.level,
            title: section.title,
          })),
        });
      } catch {
        /* Missing or invalid styles fall back to default draft/table sectioning. */
      }
    } catch {
      /* The original C01 failure remains visible in the review report. */
    }
  }
  return reviewItems(
    snapshot.reports,
    blocks,
    outlines,
    snapshot.requirements.kind === "value" ? snapshot.requirements.items : [],
  );
}

function outlineSummaryFor(snapshot: Snapshot) {
  const confirmedAt = snapshot.outlineConfirmation.valid
    ? (snapshot.ledger.outlineConfirmation?.confirmedAt ?? null)
    : null;
  return {
    kind: snapshot.outline.kind,
    ...(snapshot.outline.kind === "error"
      ? { reason: snapshot.outline.reason }
      : {}),
    confirmationStatus: snapshot.outlineConfirmation.status,
    confirmedAt,
    ...snapshot.outlineSummary,
  };
}

async function readBinding(root: string): Promise<unknown> {
  try {
    return JSON.parse(
      await fs.readFile(
        await regular(path.join(root, "ui-binding.json")),
        "utf8",
      ),
    );
  } catch (error) {
    if ((error as NodeJS.ErrnoException).code === "ENOENT") return null;
    return { error: "会话关联文件无法读取，请重新关联" };
  }
}

const OUTLINE_MATERIAL_MIMES: Record<string, string> = {
  ".png": "image/png",
  ".jpg": "image/jpeg",
  ".jpeg": "image/jpeg",
  ".webp": "image/webp",
  ".bmp": "image/bmp",
  ".tif": "image/tiff",
  ".tiff": "image/tiff",
  ".gif": "image/gif",
  ".svg": "image/svg+xml",
  ".pdf": "application/pdf",
  ".docx":
    "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
  ".txt": "text/plain; charset=utf-8",
  ".md": "text/markdown; charset=utf-8",
};

const ALLOWED_OUTLINE_MATERIAL_EXTS = new Set([
  ".png",
  ".jpg",
  ".jpeg",
  ".webp",
  ".bmp",
  ".tif",
  ".tiff",
  ".gif",
  ".pdf",
  ".docx",
  ".txt",
  ".md",
]);

const OUTLINE_IMAGE_EXTS = new Set([
  ".png",
  ".jpg",
  ".jpeg",
  ".webp",
  ".bmp",
  ".tif",
  ".tiff",
  ".gif",
]);

export const OUTLINE_PDF_MAX_PAGES = 200;

function outlinePdfMaxPages(): number {
  const raw = process.env.SEAL_OUTLINE_PDF_MAX_PAGES;
  if (raw !== undefined && raw.trim() !== "") {
    const parsed = Number(raw);
    if (Number.isInteger(parsed) && parsed >= 1) {
      return parsed;
    }
  }
  return OUTLINE_PDF_MAX_PAGES;
}

/** Verify and create directory segments one by one under physicalRoot without crossing any symlink. */
export async function ensureContainedDirectory(
  root: string,
  ...segments: string[]
): Promise<string> {
  if (
    segments.length === 0 ||
    segments.some(
      (seg) =>
        !seg ||
        seg === "." ||
        seg === ".." ||
        seg.includes("/") ||
        seg.includes("\\") ||
        seg.includes("\0"),
    )
  ) {
    throw new Error("项目目录段名称无效");
  }
  const physicalRoot = await fs.realpath(root);
  let current = physicalRoot;
  for (const segment of segments) {
    const candidate = path.join(current, segment);
    let stat;
    try {
      stat = await fs.lstat(candidate);
    } catch (error) {
      if ((error as NodeJS.ErrnoException).code !== "ENOENT") throw error;
      await fs.mkdir(candidate);
      stat = await fs.lstat(candidate);
    }
    if (stat.isSymbolicLink() || !stat.isDirectory()) {
      throw new Error(`项目材料目录无效（不能为符号链接或非目录）：${segment}`);
    }
    const physical = await fs.realpath(candidate);
    const rel = path.relative(physicalRoot, physical);
    if (
      physical !== path.join(current, segment) ||
      !rel ||
      rel === ".." ||
      rel.startsWith(`..${path.sep}`) ||
      path.isAbsolute(rel)
    ) {
      throw new Error(`项目材料目录越界：${segment}`);
    }
    current = physical;
  }
  return current;
}

function currentEnvironment() {
  return {
    platform: process.platform,
    pdfEngine: isPopplerPdfEngine()
      ? ("poppler" as const)
      : ("builtin-pdfium" as const),
    libreOffice: detectLibreOfficeStatus(),
  };
}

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
    const statTag = async (label: string, target: string): Promise<string> => {
      try {
        const st = await fs.stat(target);
        return `${label}:${st.size}:${Math.trunc(st.mtimeMs)}`;
      } catch (error) {
        if ((error as NodeJS.ErrnoException).code === "ENOENT")
          return `${label}:-`;
        return `${label}:err`;
      }
    };
    const dirTag = async (label: string, dir: string): Promise<string> => {
      let names: string[];
      try {
        names = (await fs.readdir(dir)).sort();
      } catch (error) {
        if ((error as NodeJS.ErrnoException).code === "ENOENT")
          return `${label}:-`;
        return `${label}:err`;
      }
      const tags = await Promise.all(
        names.map((name) => statTag(`${label}/${name}`, path.join(dir, name))),
      );
      return `${label}[${tags.join(",")}]`;
    };
    const anchorPath = await this.host.ledgerAnchorPath?.(root, false);
    let linkedVaultId: string | null = null;
    try {
      const rawProject = JSON.parse(
        await fs.readFile(path.join(root, "seal-project.json"), "utf8"),
      ) as { vaultId?: unknown };
      if (typeof rawProject?.vaultId === "string" && rawProject.vaultId.trim()) {
        linkedVaultId = rawProject.vaultId.trim();
      }
    } catch {
      /* Ignore unreadable project metadata; project statTag captures changes. */
    }
    let kbTags: Promise<string>[] = [];
    if (linkedVaultId && /^[\p{L}\p{N}-]+$/u.test(linkedVaultId)) {
      try {
        const kbRoot = knowledgeBasesRoot();
        const vaultDir = path.join(kbRoot, linkedVaultId);
        kbTags = [
          statTag("kb-meta", path.join(vaultDir, "vault.json")),
          statTag("kb-subject", path.join(vaultDir, "subject.md")),
          statTag("kb-log", path.join(vaultDir, "log.jsonl")),
        ];
      } catch {
        kbTags = [Promise.resolve("kb:err")];
      }
    }
    const parts = await Promise.all([
      statTag("project", path.join(root, "seal-project.json")),
      statTag("ledger", path.join(root, "ledger.json")),
      statTag("outline", path.join(root, "outline.json")),
      statTag("typography", path.join(root, "typography.json")),
      statTag("requirements", path.join(root, "requirements.json")),
      statTag("binding", path.join(root, "ui-binding.json")),
      statTag("export", path.join(root, "final", "export.json")),
      anchorPath ? statTag("anchor", anchorPath) : Promise.resolve("anchor:-"),
      dirTag("draft", path.join(root, "draft")),
      dirTag("materials", path.join(root, "materials")),
      dirTag("final", path.join(root, "final")),
      ...kbTags,
    ]);
    return sha256Hex(encoder.encode(parts.join("|")));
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

  private async resolveVaultName(
    vaultId: string | null | undefined,
  ): Promise<string | null> {
    if (typeof vaultId !== "string" || !vaultId.trim()) return null;
    try {
      const vaultRoot = knowledgeBasesRoot();
      assertKnowledgeBaseTree(vaultRoot);
      const metadata = await new KnowledgeBase(this.host, vaultRoot).metadata(
        vaultId,
      );
      return metadata.name;
    } catch {
      return null;
    }
  }

  async overview() {
    const projects: Array<Record<string, unknown>> = [],
      vaults: Array<Record<string, unknown>> = [];
    let entries: string[];
    try {
      entries = await fs.readdir(path.join(this.home, "projects"));
    } catch (error) {
      if ((error as NodeJS.ErrnoException).code !== "ENOENT") throw error;
      entries = [];
    }
    for (const id of entries) {
      try {
        const root = await this.projectRoot(id);
        const snapshot = await serializedProject(root, () =>
          readProjectSnapshot(this.host, root),
        );
        const binding = await readBinding(root);
        projects.push({
          id,
          root,
          project: snapshot.project,
          ready: snapshot.ready,
          counts: snapshot.counts,
          outlineSummary: outlineSummaryFor(snapshot),
          binding,
        });
      } catch (error) {
        projects.push({ id, error: message(error) });
      }
    }
    const vaultRoot = knowledgeBasesRoot();
    assertKnowledgeBaseTree(vaultRoot);
    try {
      entries = await fs.readdir(vaultRoot);
    } catch (error) {
      if ((error as NodeJS.ErrnoException).code !== "ENOENT") throw error;
      entries = [];
    }
    const kb = new KnowledgeBase(this.host, vaultRoot),
      date = new Date().toISOString().slice(0, 10);
    for (const id of entries) {
      try {
        const metadata = await kb.metadata(id),
          subject = await kb.get(id, "subject"),
          health = await kb.health(id, date, { checkImages: "none" }),
          materials = await this.listVaultMaterials(kb, id),
          pendingBatches = await kb.listPendingBatches(id);
        vaults.push({
          ...metadata,
          creditCode: subject.fields.creditCode,
          ...summarizeVaultOverview({
            records: health.records,
            materials,
            issues: health.issues,
            subject,
            pendingBatches,
          }),
        });
      } catch (error) {
        vaults.push({ vaultId: id, error: message(error) });
      }
    }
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
      const args = [
        "init",
        "--root",
        root,
        "--name",
        projectName,
        "--deadline",
        deadline,
        "--workflow-mode",
        workflowMode,
        ...files.flatMap((file) => ["--tender", file]),
      ];
      let vaultName: string | null = null;
      if (typeof input.vaultId === "string" && input.vaultId) {
        const metadata = await new KnowledgeBase(this.host, kbRoot).metadata(
          input.vaultId,
        );
        vaultName = metadata.name;
        args.push("--vault", input.vaultId);
      }
      const project = await runProject(this.host, args);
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
    return binding;
  }

  async review(input: Record<string, unknown>) {
    const selected = input.projectId ?? (await this.projectForCwd(input.cwd));
    if (!selected) return { kind: "not_project" as const };
    const id = required(selected, "项目");
    const root = await this.projectRoot(id);
    return serializedProject(root, async () => {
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
      const vaultName = await this.resolveVaultName(snapshot.project.vaultId);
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
    return serializedProject(root, async () => {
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
      const snapshot = await readProjectSnapshot(this.host, root);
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
      if (snapshot.ledger.drafts[draft] !== sha256Hex(volume.draft)) {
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
      await sealLedger(ledger, root, snapshot.secret);
      await this.host.writeFiles!([
        {
          path: path.join(root, "ledger.json"),
          data: encoder.encode(JSON.stringify(ledger, null, 2)),
        },
        {
          path: snapshot.anchor.path,
          data: encoder.encode(JSON.stringify(ledger.integrity)),
        },
      ]);
      return { saved: true, id: requirement.id, draft, address };
    });
  }

  async act(input: Record<string, unknown>) {
    const root = await this.projectRoot(input.projectId);
    return serializedProject(root, async () => {
      const snapshot = await readProjectSnapshot(this.host, root);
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
        await runProjectUnlocked(this.host, [
          "edit",
          "--project",
          root,
          "--draft",
          row.draft,
          "--ops",
          JSON.stringify([
            { op: "replace", at: row.address, find: row.value, value },
          ]),
        ]);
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
        const xml = decode(
          (await validatePackageStructure(volume.draft)).get(
            "word/document.xml",
          )!,
        );
        const cache: DraftReviewCache = {};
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
      await sealLedger(ledger, root, snapshot.secret);
      await this.host.writeFiles!([
        {
          path: path.join(root, "ledger.json"),
          data: encoder.encode(JSON.stringify(ledger, null, 2)),
        },
        {
          path: snapshot.anchor.path,
          data: encoder.encode(JSON.stringify(ledger.integrity)),
        },
      ]);
      return { saved: true, processed: selected.length };
    });
  }

  async finalize(input: Record<string, unknown>) {
    const root = await this.projectRoot(input.projectId);
    return serializedProject(root, async () => {
      const snapshot = await readProjectSnapshot(this.host, root);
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
    const snapshot = await serializedProject(root, () =>
      readProjectSnapshot(this.host, root),
    );
    const volume = snapshot.volumes.find((volume) => volume.name === name);
    if (!volume || !this.host.renderDocxPages)
      throw new Error("分册或宿主渲染能力不可用");
    const digest = sha256Hex(volume.draft),
      directory = path.join(root, "review", `${name}-${digest}`);
    await fs.mkdir(directory, { recursive: true });
    const copied = path.join(directory, "preview.docx");
    await this.host.writeBytes(copied, volume.draft);
    const pages = await this.host.renderDocxPages(
      copied,
      path.join(directory, "pages"),
    );
    const current = await serializedProject(root, () =>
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
      snapshot = await serializedProject(root, () =>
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

  private async readOutlineGetUnlocked(root: string, projectId: string) {
    const snapshot = await readProjectSnapshot(this.host, root);
    const binding = await readBinding(root);
    const vaultName = await this.resolveVaultName(snapshot.project.vaultId);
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
    const projectStamp = await this.computeProjectStamp(root);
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

  async outlineGet(input: Record<string, unknown>) {
    const selected = input.projectId ?? (await this.projectForCwd(input.cwd));
    if (!selected) return { kind: "not_project" as const };
    const id = required(selected, "项目");
    const root = await this.projectRoot(id);
    return serializedProject(root, () => this.readOutlineGetUnlocked(root, id));
  }

  async outlineSave(input: Record<string, unknown>) {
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
    const root = await this.projectRoot(id);
    const expectedRevision = required(
      input.expectedRevision ?? input.revision,
      "修订版本",
    );
    if (input.volumes === undefined || input.nodes === undefined) {
      throw new Error("保存大纲必须提供 volumes 与 nodes");
    }
    return serializedProject(root, async () => {
      const snapshot = await readProjectSnapshot(this.host, root);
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
        this.host,
        root,
        snapshot.project,
        validated.outline,
      );
      return this.readOutlineGetUnlocked(root, id);
    });
  }

  async outlineUploadMaterial(input: Record<string, unknown>) {
    const id = identifier(input.projectId);
    const root = await this.projectRoot(id);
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
      const snapshot = await readProjectSnapshot(this.host, root);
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
      const base =
        path
          .basename(rawFilePath, ext)
          .replace(/[^\p{L}\p{N}_-]+/gu, "_")
          .replace(/^_+|_+$/g, "")
          .slice(0, 60) || "material";
      const relRef = `materials/outline/${uuid}-${base}${ext}`;
      const copiedPath = path.join(outlineDir, `${uuid}-${base}${ext}`);
      const pagesDirName = `${uuid}-pages`;
      const pagesDir = path.join(outlineDir, pagesDirName);
      const sourceBytes = new Uint8Array(await fs.readFile(physicalSource));

      await this.host.writeBytes(copiedPath, sourceBytes);

      let renderedPages: string[] | undefined;
      try {
        if (OUTLINE_IMAGE_EXTS.has(ext)) {
          if (!this.host.validateImage) {
            throw new Error("宿主不支持图片校验能力");
          }
          await this.host.validateImage(
            sourceBytes,
            OUTLINE_MATERIAL_MIMES[ext],
          );
        } else if (ext === ".pdf") {
          if (!this.host.extractPdf) {
            throw new Error("宿主不支持 PDF 渲染能力");
          }
          const verifiedPagesDir = await ensureContainedDirectory(
            physicalRoot,
            "materials",
            "outline",
            pagesDirName,
          );
          const maxPages = outlinePdfMaxPages();
          const pdfResult = await this.host.extractPdf(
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
          const kbRoot = knowledgeBasesRoot();
          assertKnowledgeBaseTree(kbRoot);
          const kbTitle =
            typeof input.kbTitle === "string" && input.kbTitle.trim()
              ? input.kbTitle.trim()
              : label;
          const kbType =
            typeof input.kbType === "string" && input.kbType.trim()
              ? input.kbType.trim()
              : "其他";
          const kbValidUntil =
            typeof input.kbValidUntil === "string"
              ? input.kbValidUntil.trim()
              : "";
          const kbHolderInput =
            typeof input.kbHolder === "string" && input.kbHolder.trim()
              ? input.kbHolder.trim()
              : "";
          const kbTextBody =
            ext === ".txt" || ext === ".md"
              ? new TextDecoder("utf-8", { fatal: true }).decode(sourceBytes)
              : "";

          const createdRecord = await serializedKnowledgeBase(
            kbRoot,
            async () => {
              const kb = new KnowledgeBase(this.host, kbRoot);
              const subject = await kb.get(vaultId, "subject");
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
              const created = await kb.save(vaultId, {
                action: "create",
                kind: "record",
                fields,
                body: kbTextBody,
              });
              try {
                if (renderedPages && renderedPages.length > 0) {
                  for (let i = 0; i < renderedPages.length; i++) {
                    const pageAbs = path.join(physicalRoot, renderedPages[i]);
                    const pageBytes = new Uint8Array(
                      await fs.readFile(pageAbs),
                    );
                    await kb.save(vaultId, {
                      action: "attach_file",
                      kind: "record",
                      id: created.id,
                      file: {
                        fileName: `${base}-p${i + 1}.png`,
                        bytes: pageBytes,
                      },
                    });
                  }
                }
                await kb.save(vaultId, {
                  action: "attach_file",
                  kind: "record",
                  id: created.id,
                  file: {
                    fileName: `${base}${ext}`,
                    bytes: sourceBytes,
                  },
                });
                return await kb.verify(vaultId, "record", created.id, []);
              } catch (kbError) {
                await kb
                  .deleteEntry(vaultId, "record", created.id, "human")
                  .catch(() => {});
                throw kbError;
              }
            },
          );
          syncedKbId = createdRecord.id;
          syncedKbRoot = kbRoot;
          syncedVaultId = vaultId;
          binding = {
            source: "kb",
            ref: createdRecord.id,
            label: kbTitle,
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
              this.host,
              root,
              snapshot.project,
              nextOutline,
            );
          } catch (outlineError) {
            if (syncedKbId && syncedKbRoot && syncedVaultId) {
              await serializedKnowledgeBase(syncedKbRoot, async () => {
                await new KnowledgeBase(this.host, syncedKbRoot!).deleteEntry(
                  syncedVaultId!,
                  "record",
                  syncedKbId!,
                  "human",
                );
              }).catch(() => {});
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

        const refreshed = await this.readOutlineGetUnlocked(root, id);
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

  async outlineVerifyKb(input: Record<string, unknown>) {
    const id = identifier(input.projectId);
    const root = await this.projectRoot(id);
    const kbId = required(input.kbId, "知识库记录编号");
    const expectedKbRevision = required(input.expectedKbRevision, "记录修订版本");
    return serializedProject(root, async () => {
      const snapshot = await readProjectSnapshot(this.host, root);
      const vaultId = snapshot.project.vaultId;
      if (!vaultId) {
        throw new Error("当前项目未关联企业知识库");
      }
      const kbRoot = knowledgeBasesRoot();
      assertKnowledgeBaseTree(kbRoot);
      await serializedKnowledgeBase(kbRoot, async () => {
        const kb = new KnowledgeBase(this.host, kbRoot);
        const current = await kb.get(vaultId, "record", kbId);
        if (sha256Hex(JSON.stringify(current)) !== expectedKbRevision) {
          throw new Error("版本冲突：知识库记录已变化，请刷新后重新核实");
        }
        await kb.verify(vaultId, "record", kbId, []);
      });
      return this.readOutlineGetUnlocked(root, id);
    });
  }

  async outlinePromoteMaterialToKb(input: Record<string, unknown>) {
    const id = identifier(input.projectId);
    const root = await this.projectRoot(id);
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
      const snapshot = await readProjectSnapshot(this.host, root);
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
      const base =
        path
          .basename(materialRef, ext)
          .replace(/^[0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{12}-/i, "")
          .replace(/[^\p{L}\p{N}_-]+/gu, "_")
          .replace(/^_+|_+$/g, "")
          .slice(0, 60) || "material";
      const kbTitle =
        typeof input.kbTitle === "string" && input.kbTitle.trim()
          ? input.kbTitle.trim()
          : existingBinding.label || node.title || path.basename(materialRef);
      const kbType =
        typeof input.kbType === "string" && input.kbType.trim()
          ? input.kbType.trim()
          : "其他";
      const kbValidUntil =
        typeof input.kbValidUntil === "string" ? input.kbValidUntil.trim() : "";
      const kbHolderInput =
        typeof input.kbHolder === "string" && input.kbHolder.trim()
          ? input.kbHolder.trim()
          : "";
      const kbTextBody =
        ext === ".txt" || ext === ".md"
          ? new TextDecoder("utf-8", { fatal: true }).decode(sourceBytes)
          : "";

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

      const kbRoot = knowledgeBasesRoot();
      assertKnowledgeBaseTree(kbRoot);
      const createdRecord = await serializedKnowledgeBase(kbRoot, async () => {
        const kb = new KnowledgeBase(this.host, kbRoot);
        const subject = await kb.get(vaultId, "subject");
        const holder =
          kbHolderInput ||
          (typeof subject.fields.legalName === "string"
            ? subject.fields.legalName.trim()
            : "");
        const created = await kb.save(vaultId, {
          action: "create",
          kind: "record",
          fields: {
            type: kbType,
            title: kbTitle,
            ...(kbValidUntil ? { validUntil: kbValidUntil } : {}),
            ...(holder ? { holder } : {}),
          },
          body: kbTextBody,
        });
        try {
          for (let i = 0; i < pageBuffers.length; i++) {
            await kb.save(vaultId, {
              action: "attach_file",
              kind: "record",
              id: created.id,
              file: {
                fileName: `${base}-p${i + 1}.png`,
                bytes: pageBuffers[i],
              },
            });
          }
          await kb.save(vaultId, {
            action: "attach_file",
            kind: "record",
            id: created.id,
            file: {
              fileName: `${base}${ext}`,
              bytes: sourceBytes,
            },
          });
          return await kb.verify(vaultId, "record", created.id, []);
        } catch (kbError) {
          await kb
            .deleteEntry(vaultId, "record", created.id, "human")
            .catch(() => {});
          throw kbError;
        }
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
        await writeOutlineFile(this.host, root, snapshot.project, {
          ...snapshot.outline.outline,
          nodes: nextNodes,
          updatedAt: new Date().toISOString(),
          updatedBy: "human",
        });
      } catch (outlineError) {
        await serializedKnowledgeBase(kbRoot, async () => {
          await new KnowledgeBase(this.host, kbRoot).deleteEntry(
            vaultId,
            "record",
            createdRecord.id,
            "human",
          );
        }).catch(() => {});
        throw outlineError;
      }
      const refreshed = await this.readOutlineGetUnlocked(root, id);
      return { ...refreshed, syncedKbId: createdRecord.id };
    });
  }

  async outlineConfirm(input: Record<string, unknown>) {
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
    const root = await this.projectRoot(id);
    const expectedRevision = required(
      input.expectedRevision ?? input.revision,
      "修订版本",
    );
    return serializedProject(root, async () => {
      const snapshot = await readProjectSnapshot(this.host, root);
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
      await sealLedger(ledger, root, snapshot.secret);
      await this.host.writeFiles!([
        {
          path: path.join(root, "ledger.json"),
          data: encoder.encode(JSON.stringify(ledger, null, 2)),
        },
        {
          path: snapshot.anchor.path,
          data: encoder.encode(JSON.stringify(ledger.integrity)),
        },
      ]);
      const vaultName = await this.resolveVaultName(snapshot.project.vaultId);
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

  async typographyClear(input: Record<string, unknown>) {
    const id = identifier(input.projectId);
    const root = await this.projectRoot(id);
    const expectedRevision = required(
      input.expectedRevision ?? input.revision,
      "修订版本",
    );
    return serializedProject(root, async () => {
      const snapshot = await readProjectSnapshot(this.host, root);
      if (snapshot.revision !== expectedRevision) {
        throw new Error(
          "版本冲突：项目排版规范、草稿或资料已变化。请刷新后再试。",
        );
      }
      return await clearTypographyFile(this.host, root, snapshot.project);
    });
  }

  async outlineExcludeKb(input: Record<string, unknown>) {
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
    const root = await this.projectRoot(id);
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
      const snapshot = await readProjectSnapshot(this.host, root);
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
      await sealLedger(ledger, root, snapshot.secret);
      await this.host.writeFiles!([
        ...(serializedOutline !== null
          ? [
              {
                path: outlineTarget,
                data: encoder.encode(serializedOutline),
              },
            ]
          : []),
        {
          path: path.join(root, "ledger.json"),
          data: encoder.encode(JSON.stringify(ledger, null, 2)),
        },
        {
          path: snapshot.anchor.path,
          data: encoder.encode(JSON.stringify(ledger.integrity)),
        },
      ]);
      return this.readOutlineGetUnlocked(root, id);
    });
  }

  async outlineRestoreKb(input: Record<string, unknown>) {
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
    const root = await this.projectRoot(id);
    const expectedRevision = required(
      input.expectedRevision ?? input.revision,
      "修订版本",
    );
    const kbId = required(input.kbId, "知识库条目编号").trim();
    return serializedProject(root, async () => {
      const snapshot = await readProjectSnapshot(this.host, root);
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
      await sealLedger(ledger, root, snapshot.secret);
      await this.host.writeFiles!([
        {
          path: path.join(root, "ledger.json"),
          data: encoder.encode(JSON.stringify(ledger, null, 2)),
        },
        {
          path: snapshot.anchor.path,
          data: encoder.encode(JSON.stringify(ledger.integrity)),
        },
      ]);
      return this.readOutlineGetUnlocked(root, id);
    });
  }

  private async listVaultMaterials(kb: KnowledgeBase, vaultId: string) {
    if (!this.host.listFiles) throw new Error("宿主资料枚举能力不可用");
    const materialsDir = path.join(kb.vaultRoot(vaultId), "materials");
    if (!(await this.host.stat(materialsDir)).isDirectory) return [];
    const files = (await this.host.listFiles(materialsDir))
      .filter((file) => /^[^/]+\.md$/.test(file))
      .sort();
    const materials = [];
    for (const file of files) {
      const id = file.slice(0, -3);
      try {
        materials.push(await kb.get(vaultId, "material", id));
      } catch {
        /* Malformed material entries are reported in health.issues as entry_malformed. */
      }
    }
    return materials;
  }

  async kb(input: Record<string, unknown>) {
    const action = required(input.action, "知识库操作");
    if (action === "create")
      return runKnowledgeBase(this.host, [
        "init",
        "--name",
        required(input.name, "知识库名称"),
      ]);
    const vaultId = required(input.vaultId, "知识库"),
      root = knowledgeBasesRoot();
    assertKnowledgeBaseTree(root);
    if (action === "catalog") {
      const kb = new KnowledgeBase(this.host, root),
        health = await kb.health(
          vaultId,
          new Date().toISOString().slice(0, 10),
          { checkImages: "existence" },
        ),
        materials = await this.listVaultMaterials(kb, vaultId),
        pendingBatches = await kb.listPendingBatches(vaultId);
      return {
        root: kb.vaultRoot(vaultId),
        ...buildKnowledgeCatalog({
          records: health.records,
          materials,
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
      return new KnowledgeBase(this.host, root).listCandidates(
        vaultId,
        required(input.batchId, "批次"),
        25,
        typeof input.after === "string" ? input.after : undefined,
      );
    if (action === "candidate")
      return new KnowledgeBase(this.host, root).getCandidate(
        vaultId,
        required(input.id, "候选编号"),
      );
    if (action === "verify")
      return serializedKnowledgeBase(root, async () => {
        const kb = new KnowledgeBase(this.host, root),
          kind = required(input.kind, "资料类型") as KbKind,
          id = required(input.id, "资料编号");
        if (!["subject", "record"].includes(kind))
          throw new Error("该资料不能核实");
        const current = await kb.get(vaultId, kind, id);
        if (sha256Hex(JSON.stringify(current)) !== input.revision)
          throw new Error("资料已变化，请重新核对后核实");
        const fields = input.fields;
        if (
          !Array.isArray(fields) ||
          fields.some((field) => typeof field !== "string")
        )
          throw new Error("核实字段无效");
        return kb.verify(vaultId, kind, id, fields as string[]);
      });
    if (action === "detail") {
      const kind = required(input.kind, "资料类型") as KbKind;
      if (!["subject", "record", "material"].includes(kind))
        throw new Error("资料类型无效");
      const entry = await new KnowledgeBase(this.host, root).get(
        vaultId,
        kind,
        required(input.id, "资料编号"),
      );
      return { entry, revision: sha256Hex(JSON.stringify(entry)) };
    }
    if (action === "ingest")
      return runKnowledgeBase(this.host, [
        "ingest",
        "--vault",
        vaultId,
        "--files",
        JSON.stringify(fileList(input.files)),
      ]);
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
        const kb = new KnowledgeBase(this.host, root),
          current = await kb.get(vaultId, data.kind, data.id);
        if (sha256Hex(JSON.stringify(current)) !== input.revision)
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
        return kb.save(vaultId, { ...data, fields: sanitizedFields }, "human");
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
          const kb = new KnowledgeBase(this.host, root);
          const current = await kb.get(vaultId, kind, id);
          if (sha256Hex(JSON.stringify(current)) !== revision) {
            throw new Error("版本冲突：资料已变化，请刷新后重试");
          }
          const updated = await kb.setPolicy(vaultId, kind, id, nextPolicy);
          return { entry: updated, revision: sha256Hex(JSON.stringify(updated)) };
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
      return serializedKnowledgeBase(root, () =>
        new KnowledgeBase(this.host, root).batchSetPolicy(vaultId, items, nextPolicy),
      );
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
      return serializedKnowledgeBase(root, () =>
        new KnowledgeBase(this.host, root).batchVerify(vaultId, ids),
      );
    }
    if (action === "delete_batch") {
      const batchId = required(input.batchId, "批次");
      return serializedKnowledgeBase(root, async () =>
        new KnowledgeBase(this.host, root).deleteBatch(vaultId, batchId),
      );
    }
    if (action === "delete_entry") {
      const kind = required(input.kind, "资料类型");
      if (kind !== "record" && kind !== "material") {
        throw new Error("只能删除证据记录或写作素材");
      }
      const id = required(input.id, "资料编号");
      const revision = required(input.revision, "修订版本");
      return serializedKnowledgeBase(root, async () => {
        const kb = new KnowledgeBase(this.host, root);
        const current = await kb.get(vaultId, kind, id);
        if (sha256Hex(JSON.stringify(current)) !== revision) {
          throw new Error("版本冲突：资料已变化，请刷新后重试");
        }
        return kb.deleteEntry(vaultId, kind, id, "human");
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

        const projectsDir = path.join(this.home, "projects");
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
        return { deleted: true, vaultId };
      });
    }
    if (action === "search")
      return runKnowledgeBase(this.host, [
        "search",
        "--vault",
        vaultId,
        "--reference-date",
        new Date().toISOString().slice(0, 10),
        "--query",
        typeof input.query === "string" ? input.query : "",
        "--limit",
        "100",
        ...(typeof input.type === "string" && input.type
          ? ["--type", input.type]
          : []),
        ...(typeof input.validity === "string" && input.validity
          ? ["--validity", input.validity]
          : []),
      ]);
    throw new Error("知识库操作无效");
  }

  async kbFile(input: Record<string, unknown>) {
    const root = knowledgeBasesRoot();
    assertKnowledgeBaseTree(root);
    const vaultId = required(input.vaultId, "知识库"),
      kb = new KnowledgeBase(this.host, root);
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
    const types: Record<string, string> = {
      ".png": "image/png",
      ".jpg": "image/jpeg",
      ".jpeg": "image/jpeg",
      ".gif": "image/gif",
      ".bmp": "image/bmp",
      ".tif": "image/tiff",
      ".tiff": "image/tiff",
      ".svg": "image/svg+xml",
      ".webp": "image/webp",
      ".pdf": "application/pdf",
    };
    return {
      bytes: await fs.readFile(file),
      name: path.basename(file),
      type:
        types[path.extname(file).toLowerCase()] ?? "application/octet-stream",
    };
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
