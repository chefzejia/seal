import fs from "node:fs/promises";
import path from "node:path";
import { createHash } from "node:crypto";
import type { HostPort } from "../../core/host.js";
import { readProjectSnapshot } from "../project-service.js";
import { KnowledgeBase } from "../../core/kb/index.js";
import type { BidLedger } from "../../core/bid/project.js";
import {
  assertKnowledgeBaseTree,
  knowledgeBasesRoot,
} from "../knowledge-base-service.js";
import {
  detectLibreOfficeStatus,
  isPopplerPdfEngine,
} from "../node-host.js";
import { sealLedger } from "../../core/bid/ledger-integrity.js";
import { readableParagraphs } from "../../core/docx/read-document.js";
import { outline } from "../../core/docx/outline.js";
import { resolveStylesPartXml } from "../../core/docx/styles.js";
import { validatePackageStructure } from "../../core/docx/package-structure.js";
import { parseDocumentBody } from "../../core/docx/xml.js";
import {
  reviewItems,
  type DraftOutlineHint,
  type ReviewItem,
} from "../../workbench/review.js";

export interface WorkbenchHostContext {
  readonly host: HostPort;
  readonly home: string;
  projectRoot(id: unknown): Promise<string>;
  projectForCwd(cwd: unknown): Promise<string | null>;
}

export type Snapshot = Awaited<ReturnType<typeof readProjectSnapshot>>;
export const encoder = new TextEncoder();
export const nativeSha256Hex = (data: Uint8Array | string) =>
  createHash("sha256").update(data).digest("hex");
export const decode = (bytes: Uint8Array) =>
  new TextDecoder("utf-8", { fatal: true }).decode(bytes);
export const message = (error: unknown) =>
  error instanceof Error ? error.message : String(error);
export function required(value: unknown, label: string): string {
  if (typeof value !== "string" || !value.trim())
    throw new Error(`${label}不能为空`);
  return value;
}
export function identifier(value: unknown): string {
  const id = required(value, "编号");
  if (!/^[\p{L}\p{N}_ -]{1,120}$/u.test(id))
    throw new Error("编号包含非法字符");
  return id;
}
export function fileList(value: unknown): string[] {
  if (
    !Array.isArray(value) ||
    !value.length ||
    value.some((file) => typeof file !== "string" || !path.isAbsolute(file))
  )
    throw new Error("请选择本机文件");
  return value as string[];
}
export async function regular(file: string): Promise<string> {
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
export async function itemsFor(snapshot: Snapshot): Promise<ReviewItem[]> {
  const blocks = new Map<string, string>();
  const outlines: DraftOutlineHint[] = [];
  for (const volume of snapshot.volumes) {
    try {
      const parts =
        volume.draftParts ?? (await validatePackageStructure(volume.draft));
      for (const block of readableParagraphs(parts))
        blocks.set(`${volume.name}:${block.address}`, block.text);
      try {
        const docXml = decode(parts.get("word/document.xml")!);
        const stylesXml = resolveStylesPartXml(parts);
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
    snapshot.kbRecords,
  );
}

export function outlineSummaryFor(snapshot: Snapshot) {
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

export async function readBinding(root: string): Promise<unknown> {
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

export const OUTLINE_PDF_MAX_PAGES = 200;

export function outlinePdfMaxPages(): number {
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

export function currentEnvironment() {
  return {
    platform: process.platform,
    pdfEngine: isPopplerPdfEngine()
      ? ("poppler" as const)
      : ("builtin-pdfium" as const),
    libreOffice: detectLibreOfficeStatus(),
  };
}

export async function resolveVaultName(
  host: HostPort,
  vaultId: string | null | undefined,
): Promise<string | null> {
  if (typeof vaultId !== "string" || !vaultId.trim()) return null;
  try {
    const vaultRoot = knowledgeBasesRoot();
    assertKnowledgeBaseTree(vaultRoot);
    const metadata = await new KnowledgeBase(host, vaultRoot).metadata(
      vaultId,
    );
    return metadata.name;
  } catch {
    return null;
  }
}

export async function persistSealedLedger(
  host: HostPort,
  root: string,
  anchorPath: string,
  ledger: BidLedger,
  secret: Uint8Array,
  extraFiles: Array<{ path: string; data: Uint8Array }> = [],
): Promise<void> {
  await sealLedger(ledger, root, secret);
  await host.writeFiles!([
    ...extraFiles,
    {
      path: path.join(root, "ledger.json"),
      data: encoder.encode(JSON.stringify(ledger, null, 2)),
    },
    {
      path: anchorPath,
      data: encoder.encode(JSON.stringify(ledger.integrity)),
    },
  ]);
}

export function sanitizeMaterialBaseName(name: string, stripUuidPrefix = false): string {
  const ext = path.extname(name);
  let stem = path.basename(name, ext);
  if (stripUuidPrefix) {
    stem = stem.replace(
      /^[0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{12}-/i,
      "",
    );
  }
  return (
    stem
      .replace(/[^\p{L}\p{N}_-]+/gu, "_")
      .replace(/^_+|_+$/g, "")
      .slice(0, 60) || "material"
  );
}
