import { lstat, readFile, realpath } from "node:fs/promises";
import * as path from "node:path";
import type { HostPort } from "../core/host.js";
import type { readProject } from "../core/bid/project.js";
import type { AgentEdit, ResolvedKbCopy } from "../core/bid/edit.js";
import type { FactCheckState } from "../core/bid/check.js";
import {
  resolveFactReferences,
  recordFactSource,
  type FactContext,
  type FactRecord,
  type FactResolution,
  type FactSource,
} from "../core/bid/facts.js";
import {
  computeMandatoryKbDigest,
  type MandatoryKbPolicyItem,
  type OutlineDocument,
  type OutlineKbMediaState,
} from "../core/bid/outline.js";
import { markdownImageTokens } from "../core/docx/markdown.js";
import { validatePackageStructure } from "../core/docx/package-structure.js";
import { readableParagraphs } from "../core/docx/read-document.js";
import {
  entryPolicy,
  isValidSourceDocxPath,
  isValidSourceRange,
  kbEntryContentDigest,
  KnowledgeBase,
  parseSourceRange,
} from "../core/kb/index.js";
import type { KbEntry, KbPolicy } from "../core/kb/types.js";
import type { OutlineKbRecordSummary } from "../workbench/outline.js";
import { assertKnowledgeBaseTree, knowledgeBasesRoot } from "./knowledge-base-service.js";
import { BASIC_IMAGE_EXTS } from "./shell-shared.js";
import { asStringList, existing, inside, nativeSha256Hex } from "./project-paths.js";

export async function readQuoteSource(
  root: string,
  relative: string,
): Promise<string> {
  const segments = relative.split("/");
  if (
    path.isAbsolute(relative) ||
    relative.includes("\\") ||
    segments.some((part) => !part || part === "." || part === "..") ||
    !["tender", "materials"].includes(segments[0])
  ) {
    throw new Error("原文引用只能指向项目内 tender/ 或 materials/ 文件");
  }
  const file = await existing(root, relative),
    bytes = await readFile(file),
    extension = path.extname(file).toLocaleLowerCase("en-US");
  if (extension === ".docx") {
    const parts = await validatePackageStructure(bytes);
    return readableParagraphs(parts)
      .map((block) => block.text)
      .join("\n");
  }
  if (extension === ".txt" || extension === ".md")
    return new TextDecoder("utf-8", { fatal: true }).decode(bytes);
  throw new Error("原文引用暂只支持 DOCX、TXT 或 Markdown 文件");
}

export function isSafeVaultRelativeFile(relative: string): boolean {
  return (
    /^files\/(?:[\p{L}\p{N}_.() -]+\/)*[\p{L}\p{N}_.() -]+$/u.test(relative) &&
    !relative.split("/").some((part) => part === "." || part === "..")
  );
}

export type KbMediaReferenceParse =
  | { ok: true; decoded: string; id: string; relative: string }
  | { ok: false; code: "bad_encoding" }
  | { ok: false; code: "bad_format" }
  | { ok: false; code: "bad_path"; decoded: string; id: string; relative: string };

export function parseKbMediaReference(reference: string): KbMediaReferenceParse {
  let decoded: string;
  try {
    decoded = decodeURIComponent(reference);
  } catch {
    return { ok: false, code: "bad_encoding" };
  }
  const match = /^kb:([\p{L}\p{N}-]+)\/(.+)$/u.exec(decoded);
  if (!match) {
    return { ok: false, code: "bad_format" };
  }
  const [, id, relative] = match;
  if (!isSafeVaultRelativeFile(relative)) {
    return { ok: false, code: "bad_path", decoded, id, relative };
  }
  return { ok: true, decoded, id, relative };
}

export async function readSafeVaultSourceDocx(
  host: HostPort,
  physicalVaultRoot: string,
  rawSourceDocx: string,
  kbId?: string,
): Promise<Uint8Array> {
  const label = kbId ? `「${kbId}」` : "";
  if (!isValidSourceDocxPath(rawSourceDocx)) {
    throw new Error(`知识库写作素材${label}的 sourceDocx 路径无效：${rawSourceDocx}`);
  }
  const candidate = path.resolve(physicalVaultRoot, rawSourceDocx);
  let statInfo;
  try {
    statInfo = await lstat(candidate);
  } catch {
    throw new Error(`知识库素材关联的原 Word 源文件缺失：${rawSourceDocx}`);
  }
  if (!statInfo.isFile() || statInfo.isSymbolicLink() || statInfo.size === 0) {
    throw new Error(`知识库素材关联的原 Word 源文件无效或不可读：${rawSourceDocx}`);
  }
  const physical = await realpath(candidate);
  if (!inside(physicalVaultRoot, physical)) {
    throw new Error(`知识库素材关联的原 Word 源文件路径越界：${rawSourceDocx}`);
  }
  return host.readBytes(physical);
}

export async function computeMaterialContentDigest(
  host: HostPort,
  physicalVaultRoot: string | null,
  material: KbEntry,
  cache?: Map<string, string>,
): Promise<string> {
  const rawSourceDocx = material.fields.sourceDocx;
  if (typeof rawSourceDocx !== "string" || !rawSourceDocx.trim()) {
    return kbEntryContentDigest(material);
  }
  let sourceDocxSha256 = cache?.get(rawSourceDocx);
  if (sourceDocxSha256 === undefined) {
    if (!physicalVaultRoot) {
      sourceDocxSha256 = "missing_or_unreadable";
    } else {
      try {
        const bytes = await readSafeVaultSourceDocx(host, physicalVaultRoot, rawSourceDocx, material.id);
        sourceDocxSha256 = nativeSha256Hex(bytes);
      } catch {
        sourceDocxSha256 = "missing_or_unreadable";
      }
    }
    cache?.set(rawSourceDocx, sourceDocxSha256);
  }
  return kbEntryContentDigest(material, { sourceDocxSha256 });
}

export async function loadFactContext(
  host: HostPort,
  root: string,
  project: Awaited<ReturnType<typeof readProject>>,
  references: readonly string[],
  strict: boolean,
): Promise<{
  context: FactContext;
  identity?: {
    creditCode?: string;
    forbiddenAffiliates: string[];
    thirdPartyCreditCodes: string[];
  };
  knowledgeError?: string;
  kbPolicyErrors: Array<{ kbId?: string; reason: string }>;
  quoteErrors: Map<string, string>;
  kbMediaFileErrors: Map<string, string>;
  kbRecords: OutlineKbRecordSummary[];
  kbRecordHasFiles: Map<string, boolean>;
  kbMaterials: Map<string, KbEntry>;
  kbPolicies: Map<string, KbPolicy>;
  kbEntryDigests: Map<string, string>;
  mandatoryKbEntries: MandatoryKbPolicyItem[];
  mandatoryKbDigest: string;
}> {
  const records = new Map<string, FactRecord>(),
    quotes = new Map<string, string>(),
    quoteErrors = new Map<string, string>(),
    kbMediaFileErrors = new Map<string, string>(),
    kbRecords: OutlineKbRecordSummary[] = [],
    kbRecordHasFiles = new Map<string, boolean>(),
    kbMaterials = new Map<string, KbEntry>(),
    kbPolicies = new Map<string, KbPolicy>(),
    kbEntryDigests = new Map<string, string>(),
    mandatoryKbEntries: MandatoryKbPolicyItem[] = [],
    kbPolicyErrors: Array<{ kbId?: string; reason: string }> = [],
    policyItemsForDigest: Array<
      Pick<MandatoryKbPolicyItem, "id" | "kind" | "policy" | "entryDigest">
    > = [];
  let subject: KbEntry | undefined,
    identity:
      | {
          creditCode?: string;
          forbiddenAffiliates: string[];
          thirdPartyCreditCodes: string[];
        }
      | undefined,
    knowledgeError: string | undefined;
  if (project.vaultId) {
    try {
      const kbRoot = knowledgeBasesRoot();
      assertKnowledgeBaseTree(kbRoot);
      const kb = new KnowledgeBase(host, kbRoot),
        [currentSubject, health] = await Promise.all([
          kb.get(project.vaultId, "subject"),
          kb.health(project.vaultId, project.deadline, { checkImages: "none" }),
        ]);
      let vaultPhysicalRoot: string | null = null;
      try {
        vaultPhysicalRoot = await realpath(kb.vaultRoot(project.vaultId));
      } catch {
        vaultPhysicalRoot = null;
      }
      const sourceDocxHashCache = new Map<string, string>();
      subject = currentSubject;
      for (const record of health.records) {
        records.set(record.id, record);
        const policy = entryPolicy(record.fields);
        const digest = kbEntryContentDigest(record);
        kbPolicies.set(record.id, policy);
        kbEntryDigests.set(record.id, digest);
        policyItemsForDigest.push({
          id: record.id,
          kind: "record",
          policy,
          entryDigest: digest,
        });
        if (policy.inclusion === "always") {
          let ineligibleReason: string | undefined;
          if (record.validity === "expired") ineligibleReason = "证据在截标日已过期";
          else if (record.subject === "forbidden") ineligibleReason = "证据持证方属于禁用主体";
          else if (record.subject === "mismatch") ineligibleReason = "证据持证方与本企业或允许的第三方不符";
          mandatoryKbEntries.push({
            id: record.id,
            kind: "record",
            title: String(record.fields.title ?? record.id),
            policy,
            entryDigest: digest,
            eligible: ineligibleReason === undefined,
            ...(ineligibleReason ? { ineligibleReason } : {}),
          });
        }
        const files = asStringList(record.fields.files);
        const hasFiles = files.length > 0;
        kbRecordHasFiles.set(record.id, hasFiles);
        const entryForRevision = {
          id: record.id,
          kind: record.kind,
          fields: record.fields,
          body: record.body,
          verified: record.verified,
          verifiedFields: record.verifiedFields,
          issues: record.issues,
        };
        const holderVal =
          record.fields.type === "人员证书"
            ? record.fields.employer
            : record.fields.holder;
        kbRecords.push({
          id: record.id,
          kbKind: "record",
          ...(typeof record.fields.title === "string"
            ? { title: record.fields.title }
            : {}),
          ...(typeof record.fields.type === "string"
            ? { type: record.fields.type }
            : {}),
          verified: record.verified,
          validity: record.validity,
          subject: record.subject,
          hasFiles,
          ...(files.length > 0 ? { files } : {}),
          ...(typeof holderVal === "string" && holderVal
            ? { holder: holderVal }
            : {}),
          ...(typeof record.fields.validUntil === "string" &&
          record.fields.validUntil
            ? { validUntil: record.fields.validUntil }
            : {}),
          ...(typeof record.fields.number === "string" && record.fields.number
            ? { number: record.fields.number }
            : {}),
          policy,
          revision: nativeSha256Hex(JSON.stringify(entryForRevision)),
        });
      }
      for (const material of health.materials ?? []) {
        kbMaterials.set(material.id, material);
        const policy = entryPolicy(material.fields);
        const digest = await computeMaterialContentDigest(
          host,
          vaultPhysicalRoot,
          material,
          sourceDocxHashCache,
        );
        kbPolicies.set(material.id, policy);
        kbEntryDigests.set(material.id, digest);
        policyItemsForDigest.push({
          id: material.id,
          kind: "material",
          policy,
          entryDigest: digest,
        });
        if (policy.inclusion === "always") {
          mandatoryKbEntries.push({
            id: material.id,
            kind: "material",
            title: String(material.fields.title ?? material.id),
            policy,
            entryDigest: digest,
            eligible: true,
          });
        }
        const files = asStringList(material.fields.files);
        const hasFiles = files.length > 0;
        kbRecordHasFiles.set(material.id, hasFiles);
        kbRecords.push({
          id: material.id,
          kbKind: "material",
          ...(typeof material.fields.title === "string"
            ? { title: material.fields.title }
            : {}),
          ...(typeof material.fields.type === "string"
            ? { type: material.fields.type }
            : {}),
          verified: true,
          policy,
          hasFiles,
          ...(files.length > 0 ? { files } : {}),
        });
      }
      const citedIds = new Set(
        references.flatMap(
          (reference) =>
            /^\{\{record:([\p{L}\p{N}-]+)\./u.exec(reference)?.[1] ?? [],
        ),
      );
      const thirdPartyCreditCodes = health.records
        .filter(
          (record) =>
            record.subject === "third_party" && citedIds.has(record.id),
        )
        .map((record) => record.fields.creditCode)
        .filter(
          (value): value is string => typeof value === "string" && !!value,
        );
      identity = {
        ...(typeof currentSubject.fields.creditCode === "string"
          ? { creditCode: currentSubject.fields.creditCode }
          : {}),
        forbiddenAffiliates: asStringList(
          currentSubject.fields.forbiddenAffiliates,
        ),
        thirdPartyCreditCodes,
      };
      for (const issue of health.issues) {
        if (issue.code === "policy_invalid" || issue.code === "entry_malformed") {
          kbPolicyErrors.push({
            ...(issue.id ? { kbId: issue.id } : {}),
            reason: issue.message,
          });
        }
      }
      const physicalVaultRoot = await realpath(kb.vaultRoot(project.vaultId));
      const checkedMediaRefs = new Set<string>();
      for (const reference of references) {
        if (!reference.startsWith("kb:")) continue;
        const parsed = parseKbMediaReference(reference);
        if (!parsed.ok) {
          if (parsed.code === "bad_path" && !checkedMediaRefs.has(parsed.decoded)) {
            checkedMediaRefs.add(parsed.decoded);
            kbMediaFileErrors.set(parsed.decoded, `KB 图片路径无效：${parsed.relative}`);
          }
          continue;
        }
        if (checkedMediaRefs.has(parsed.decoded)) continue;
        checkedMediaRefs.add(parsed.decoded);
        const { decoded, relative } = parsed;
        try {
          const candidate = path.resolve(physicalVaultRoot, relative);
          const stat = await lstat(candidate);
          if (!stat.isFile() || stat.isSymbolicLink() || stat.size === 0) {
            kbMediaFileErrors.set(decoded, `KB 原图缺失、为空或不是普通文件：${relative}`);
            continue;
          }
          const physical = await realpath(candidate);
          if (!inside(physicalVaultRoot, physical)) {
            kbMediaFileErrors.set(decoded, `KB 图片路径越出知识库目录：${relative}`);
            continue;
          }
          await host.readBytes(physical);
        } catch {
          kbMediaFileErrors.set(decoded, `KB 原图文件缺失或不可读：${relative}`);
        }
      }
    } catch (error) {
      knowledgeError = error instanceof Error ? error.message : String(error);
      kbPolicyErrors.push({ reason: `关联知识库无法读取：${knowledgeError}` });
      if (strict)
        throw new Error(`无法读取投标关联的知识库：${knowledgeError}`);
    }
  }
  const quotePaths = new Set<string>();
  for (const reference of references)
    for (const match of reference.matchAll(/\{\{quote:([^|{}]+)\|/g))
      quotePaths.add(match[1]);
  for (const relative of quotePaths) {
    try {
      quotes.set(relative, await readQuoteSource(root, relative));
    } catch (error) {
      const reason = error instanceof Error ? error.message : String(error);
      quoteErrors.set(relative, reason);
      if (strict) throw error;
    }
  }
  const mandatoryKbDigest = computeMandatoryKbDigest(policyItemsForDigest);
  return {
    context: {
      deadline: project.deadline,
      ...(subject ? { subject } : {}),
      records,
      materials: kbMaterials,
      quotes,
    },
    ...(identity ? { identity } : {}),
    ...(knowledgeError ? { knowledgeError } : {}),
    kbPolicyErrors,
    quoteErrors,
    kbMediaFileErrors,
    kbRecords,
    kbRecordHasFiles,
    kbMaterials,
    kbPolicies,
    kbEntryDigests,
    mandatoryKbEntries,
    mandatoryKbDigest,
  };
}

export type InputAgentEdit =
  | Exclude<AgentEdit, { op: "insert_image" }>
  | (Omit<Extract<AgentEdit, { op: "insert_image" }>, "image"> & {
      image?: string;
      images?: string[];
      kbId?: string;
    });

export function factValues(operations: readonly InputAgentEdit[]): string[] {
  const values: string[] = [];
  for (const operation of operations) {
    if (!operation || typeof operation !== "object") continue;
    if (
      (operation.op === "replace" ||
        operation.op === "set_cell" ||
        operation.op === "mark_pending") &&
      typeof (operation as { value?: unknown }).value === "string"
    )
      values.push((operation as { value: string }).value);
    else if (
      operation.op === "insert" &&
      typeof operation.markdown === "string"
    )
      values.push(operation.markdown);
    else if (
      operation.op === "insert_rows" &&
      Array.isArray(operation.rows)
    ) {
      for (const row of operation.rows) {
        if (!Array.isArray(row)) continue;
        for (const cell of row) {
          if (typeof cell === "string") values.push(cell);
        }
      }
    }
  }
  return values;
}

export function combineFacts(
  left: FactResolution | undefined,
  right: FactResolution,
): FactResolution {
  const shift = left?.value.length ?? 0;
  const sources = [...(left?.sources ?? []), ...right.sources];
  return {
    value: left ? `${left.value}\n${right.value}` : right.value,
    sources,
    spans: [
      ...(left?.spans ?? []),
      ...right.spans.map((span) => ({
        ...span,
        start: span.start + shift + (left ? 1 : 0),
        end: span.end + shift + (left ? 1 : 0),
      })),
    ],
    verified: sources.length > 0 && sources.every((source) => source.verified),
    markdownLiterals: left?.markdownLiterals ?? right.markdownLiterals,
  };
}

export async function kbImage(
  host: HostPort,
  project: Awaited<ReturnType<typeof readProject>>,
  context: FactContext,
  reference: string,
  thirdPartyHolder?: string,
  imageIndex?: number,
): Promise<{ bytes: Uint8Array; source: FactSource }> {
  if (!project.vaultId) throw new Error("KB 图片引用需要关联知识库");
  const parsed = parseKbMediaReference(reference);
  if (!parsed.ok) {
    if (parsed.code === "bad_encoding") throw new Error("KB 图片引用包含无效百分号编码");
    if (parsed.code === "bad_format") throw new Error("KB 图片引用格式应为 kb:<record-id>/<file>");
    const entry = context.records.get(parsed.id) ?? context.materials?.get(parsed.id);
    if (!entry) throw new Error(`KB 图片证据记录或素材不存在：${parsed.id}`);
    throw new Error("KB 图片路径无效");
  }
  const { decoded, id, relative } = parsed,
    record = context.records.get(id),
    material = !record ? context.materials?.get(id) : undefined,
    entry = record ?? material;
  if (!entry) throw new Error(`KB 图片证据记录或素材不存在：${id}`);
  if (!asStringList(entry.fields.files).includes(relative))
    throw new Error(`图片未登记在知识库记录或素材中：${id}`);
  const extension = path.extname(relative).toLocaleLowerCase("en-US");
  if (!BASIC_IMAGE_EXTS.has(extension))
    throw new Error("KB 引用文件不是支持的图片类型");
  const kb = new KnowledgeBase(host, knowledgeBasesRoot()),
    vaultRoot = kb.vaultRoot(project.vaultId);
  const full = path.resolve(vaultRoot, relative),
    rel = path.relative(vaultRoot, full);
  if (
    !rel ||
    rel === ".." ||
    rel.startsWith(`..${path.sep}`) ||
    path.isAbsolute(rel)
  )
    throw new Error("KB 图片路径越出知识库目录");
  const stored = await host.readBytes(full);
  if (material && thirdPartyHolder) {
    throw new Error(`写作素材无持证主体，不能声明第三方持证方：${id}`);
  }
  const source: FactSource = record
    ? {
        ...recordFactSource(record, decoded, thirdPartyHolder, ""),
        media: true,
        ...(imageIndex === undefined ? {} : { imageIndex }),
      }
    : {
        reference: decoded,
        resolvedValue: "",
        verified: true,
        materialId: material!.id,
        media: true,
        ...(imageIndex === undefined ? {} : { imageIndex }),
      };
  return {
    bytes: host.normalizeImage
      ? await host.normalizeImage(stored, relative)
      : stored,
    source,
  };
}

export async function resolveOperations(
  host: HostPort,
  root: string,
  project: Awaited<ReturnType<typeof readProject>>,
  operations: readonly InputAgentEdit[],
  loadedFacts: Awaited<ReturnType<typeof loadFactContext>>,
): Promise<{
  resolvedOperations: AgentEdit[];
  originIndexByResolved: number[];
  facts: Map<AgentEdit, FactResolution>;
  images: Map<AgentEdit, Uint8Array>;
  markdownImages: Map<AgentEdit, Uint8Array[]>;
  kbCopies: Map<AgentEdit, ResolvedKbCopy>;
  resolutionErrors: Map<number, string>;
}> {
  const { context, knowledgeError, quoteErrors } = loadedFacts;
  const resolvedOperations: AgentEdit[] = [];
  const originIndexByResolved: number[] = [];
  const facts = new Map<AgentEdit, FactResolution>(),
    images = new Map<AgentEdit, Uint8Array>(),
    markdownImages = new Map<AgentEdit, Uint8Array[]>(),
    kbCopies = new Map<AgentEdit, ResolvedKbCopy>();
  const resolutionErrors = new Map<number, string>();
  const add = (operation: AgentEdit, value: FactResolution) => {
    if (value.sources.length)
      facts.set(operation, combineFacts(facts.get(operation), value));
  };
  const thirdPartyHolder = (operation: AgentEdit): string | undefined =>
    "thirdPartyHolder" in operation ? operation.thirdPartyHolder : undefined;
  const resolveText = (
    operation: AgentEdit,
    text: string,
    markdown = false,
    cellCoords?: { row: number; col: number },
  ): string => {
    if (knowledgeError && /\{\{(?:subject\.|record:)/.test(text)) {
      throw new Error(`无法读取投标关联的知识库：${knowledgeError}`);
    }
    for (const match of text.matchAll(/\{\{quote:([^|{}]+)\|/g)) {
      const quoteErr = quoteErrors.get(match[1]);
      if (quoteErr) throw new Error(quoteErr);
    }
    const resolved = resolveFactReferences(
      text,
      context,
      thirdPartyHolder(operation),
      markdown,
    );
    if (resolved.sources.length) {
      if (cellCoords) {
        for (const span of resolved.spans) {
          const start = resolved.value.slice(0, span.start).replace(/\r\n/g, "\n").length;
          const length = resolved.value.slice(span.start, span.end).replace(/\r\n/g, "\n").length;
          span.source.cell = {
            row: cellCoords.row,
            col: cellCoords.col,
            start,
            end: start + length,
          };
        }
      }
      add(operation, resolved);
      return resolved.value;
    }
    return text;
  };
  const readImage = async (
    operation: AgentEdit,
    href: string,
    imageIndex?: number,
  ): Promise<Uint8Array> => {
    if (href.startsWith("kb:")) {
      if (knowledgeError) {
        throw new Error(`无法读取投标关联的知识库：${knowledgeError}`);
      }
      const resolved = await kbImage(
        host,
        project,
        context,
        href,
        thirdPartyHolder(operation),
        imageIndex,
      );
      add(operation, {
        value: "",
        sources: [resolved.source],
        spans: [],
        verified: resolved.source.verified,
      });
      return resolved.bytes;
    }
    if (path.isAbsolute(href))
      throw new Error("图片必须使用项目内路径或 kb: 证据引用");
    const bytes = await readFile(await existing(root, href));
    return host.normalizeImage ? host.normalizeImage(bytes, href) : bytes;
  };
  for (const [index, rawOp] of operations.entries()) {
    const operation = structuredClone(rawOp);
    try {
      if (!operation || typeof operation !== "object") {
        throw new Error("编辑操作必须是对象");
      }
      if (operation.op === "dismiss_hint" || operation.op === "dismiss_hints") {
        resolvedOperations.push(operation as AgentEdit);
        originIndexByResolved.push(index);
        continue;
      }
      if (operation.op === "insert_toc") {
        if (operation.pending !== undefined || operation.thirdPartyHolder !== undefined) {
          throw new Error("insert_toc 不支持 pending 或 thirdPartyHolder");
        }
        if (operation.position !== "before" && operation.position !== "after") {
          throw new Error("insert_toc 的 position 必须为 before 或 after");
        }
        if (
          operation.maxLevel !== undefined &&
          (typeof operation.maxLevel !== "number" ||
            !Number.isInteger(operation.maxLevel) ||
            ![1, 2, 3, 4, 5, 6].includes(operation.maxLevel))
        ) {
          throw new Error("insert_toc 的 maxLevel 必须为 1 至 6 的整数");
        }
        if (typeof operation.at !== "string" || !/^(?:p|t):(?:0|[1-9]\d*)$/.test(operation.at)) {
          throw new Error("insert_toc 仅支持正文顶层段落或表格地址（p:N 或 t:N）");
        }
        resolvedOperations.push(operation as AgentEdit);
        originIndexByResolved.push(index);
        continue;
      }
      if (operation.op === "copy_from_kb") {
        if (operation.thirdPartyHolder !== undefined) {
          throw new Error("copy_from_kb 不支持 thirdPartyHolder（写作素材无持证主体）");
        }
        if (operation.position !== "before" && operation.position !== "after") {
          throw new Error("copy_from_kb 的 position 必须为 before 或 after");
        }
        if (
          operation.mode !== undefined &&
          operation.mode !== "auto" &&
          operation.mode !== "docx" &&
          operation.mode !== "markdown"
        ) {
          throw new Error("copy_from_kb 的 mode 必须为 auto、docx 或 markdown");
        }
        if (typeof operation.kbId !== "string" || !/^[\p{L}\p{N}-]+$/u.test(operation.kbId)) {
          throw new Error("copy_from_kb 的 kbId 无效");
        }
        if (!project.vaultId) {
          throw new Error("copy_from_kb 需要项目关联企业知识库");
        }
        if (knowledgeError) {
          throw new Error(`无法读取投标关联的知识库：${knowledgeError}`);
        }
        const material = context.materials?.get(operation.kbId);
        if (!material) {
          if (context.records.has(operation.kbId)) {
            throw new Error(
              `条目 ${operation.kbId} 是证据记录（record），请改用 {{record:${operation.kbId}.<字段>}} 或 insert_image 引用`,
            );
          }
          throw new Error(`知识库写作素材不存在：${operation.kbId}`);
        }
        const requestedMode = operation.mode ?? "auto";
        const rawSourceDocx = material.fields.sourceDocx;
        const rawSourceRange = material.fields.sourceRange;
        const hasSourceDocxField = typeof rawSourceDocx === "string" && rawSourceDocx.trim() !== "";
        const hasSourceRangeField = typeof rawSourceRange === "string" && rawSourceRange.trim() !== "";
        if (
          requestedMode === "docx" ||
          (requestedMode === "auto" && (hasSourceDocxField || hasSourceRangeField || rawSourceDocx !== undefined || rawSourceRange !== undefined))
        ) {
          if (typeof rawSourceDocx !== "string" || typeof rawSourceRange !== "string" || !rawSourceDocx.trim() || !rawSourceRange.trim()) {
            throw new Error(
              `知识库写作素材「${operation.kbId}」缺少完整的 sourceDocx 或 sourceRange，无法按 Word 原样导入；请补齐字段或传入 mode: "markdown"`,
            );
          }
          if (!isValidSourceRange(rawSourceRange)) {
            throw new Error(`知识库写作素材「${operation.kbId}」的 sourceRange 格式无效：${rawSourceRange}`);
          }
          const kbRoot = knowledgeBasesRoot();
          const vaultRoot = new KnowledgeBase(host, kbRoot).vaultRoot(project.vaultId);
          const physicalVaultRoot = await realpath(vaultRoot);
          const sourceDocxBytes = await readSafeVaultSourceDocx(
            host,
            physicalVaultRoot,
            rawSourceDocx,
            operation.kbId,
          );
          const sourceRange = parseSourceRange(rawSourceRange);
          kbCopies.set(operation as AgentEdit, {
            kbId: material.id,
            kbKind: "material",
            sourceDigest: kbEntryContentDigest(material, {
              sourceDocxSha256: nativeSha256Hex(sourceDocxBytes),
            }),
            mode: "docx",
            sourceDocxBytes,
            sourceRange,
            sourceDocxRel: rawSourceDocx,
          });
          resolvedOperations.push(operation as AgentEdit);
          originIndexByResolved.push(index);
          continue;
        }
        let markdown = material.body;
        if (!markdown.trim()) {
          const imageFiles = asStringList(material.fields.files).filter((file) =>
            /\.(png|jpe?g|gif|bmp|tif|tiff|webp)$/i.test(file),
          );
          if (imageFiles.length === 0) {
            throw new Error(`知识库写作素材「${operation.kbId}」正文为空且无可用图片，无法复制`);
          }
          markdown = imageFiles
            .map((rel, idx) => `![附图${idx + 1}](kb:${material.id}/${rel})`)
            .join("\n\n");
        }
        const normalizeCopyImageHref = (rawHref: string): string => {
          const unwrapped = rawHref.trim().replace(/^<|>$/g, "").trim();
          if (unwrapped.startsWith("kb:")) return unwrapped;
          if (/^[a-zA-Z][a-zA-Z0-9+.-]*:/.test(unwrapped) || path.isAbsolute(unwrapped) || unwrapped.includes("\\")) {
            throw new Error(`知识库素材中的图片路径不支持外部或绝对路径：${rawHref}`);
          }
          let decoded: string;
          try {
            decoded = decodeURIComponent(unwrapped);
          } catch {
            throw new Error(`知识库素材中的图片路径包含无效百分号编码：${rawHref}`);
          }
          const cleaned = decoded.replace(/^(?:\.\.?\/)+/, "");
          if (
            !cleaned.startsWith("files/") ||
            cleaned.split("/").some((part) => part === "." || part === "..")
          ) {
            throw new Error(`知识库素材中的图片路径必须指向库内 files/ 目录：${rawHref}`);
          }
          return `kb:${material.id}/${cleaned}`;
        };
        const imageRefs = markdownImageTokens(markdown).images;
        const copyImages: Uint8Array[] = [];
        const mediaSources: FactSource[] = [];
        const mediaHashes: string[] = [];
        for (const [imageIndex, image] of imageRefs.entries()) {
          const kbHref = normalizeCopyImageHref(image.href);
          const resolvedImg = await kbImage(
            host,
            project,
            context,
            kbHref,
            undefined,
            imageIndex,
          );
          copyImages.push(resolvedImg.bytes);
          mediaSources.push(resolvedImg.source);
          mediaHashes.push(nativeSha256Hex(resolvedImg.bytes));
          add(operation as AgentEdit, {
            value: "",
            sources: [resolvedImg.source],
            spans: [],
            verified: resolvedImg.source.verified,
          });
        }
        let mdPhysicalVaultRoot: string | null = null;
        if (typeof material.fields.sourceDocx === "string" && material.fields.sourceDocx.trim()) {
          try {
            mdPhysicalVaultRoot = await realpath(
              new KnowledgeBase(host, knowledgeBasesRoot()).vaultRoot(project.vaultId),
            );
          } catch {
            mdPhysicalVaultRoot = null;
          }
        }
        kbCopies.set(operation as AgentEdit, {
          kbId: material.id,
          kbKind: "material",
          sourceDigest: await computeMaterialContentDigest(host, mdPhysicalVaultRoot, material),
          mode: "markdown",
          markdown,
          images: copyImages,
          mediaSources,
          mediaHashes,
        });
        resolvedOperations.push(operation as AgentEdit);
        originIndexByResolved.push(index);
        continue;
      }
      if (operation.op === "replace" || operation.op === "set_cell") {
        if (typeof operation.value === "string") {
          operation.value = resolveText(operation as AgentEdit, operation.value);
        }
      } else if (operation.op === "mark_pending") {
        if (typeof operation.value === "string") {
          operation.value = resolveText(operation as AgentEdit, operation.value);
        }
      } else if (operation.op === "insert") {
        if (typeof operation.markdown === "string") {
          operation.markdown = resolveText(operation as AgentEdit, operation.markdown, true);
        }
      } else if (operation.op === "insert_rows") {
        if (Array.isArray(operation.rows)) {
          for (let rowIdx = 0; rowIdx < operation.rows.length; rowIdx++) {
            const row = operation.rows[rowIdx];
            if (!Array.isArray(row)) continue;
            for (let col = 0; col < row.length; col++) {
              if (typeof row[col] === "string") {
                row[col] = resolveText(operation as AgentEdit, row[col], false, {
                  row: rowIdx,
                  col,
                });
              }
            }
          }
        }
      }
      if (operation.op === "insert_image") {
        const hasImage = operation.image !== undefined;
        const hasImages = operation.images !== undefined;
        const hasKbId = operation.kbId !== undefined;
        const sourceCount = Number(hasImage) + Number(hasImages) + Number(hasKbId);
        if (sourceCount !== 1) {
          throw new Error(
            sourceCount === 0
              ? "insert_image 必须提供 image、images 或 kbId 之一"
              : "insert_image 的 image、images 与 kbId 不能同时指定",
          );
        }
        if (hasImage) {
          if (typeof operation.image !== "string") {
            throw new Error("insert_image 的 image 必须为字符串路径");
          }
          const resolvedOp = operation as AgentEdit;
          images.set(resolvedOp, await readImage(resolvedOp, operation.image));
          resolvedOperations.push(resolvedOp);
          originIndexByResolved.push(index);
          continue;
        }
        if (operation.replaceText !== undefined) {
          throw new Error("使用 images 或 kbId 批量插图时不支持 replaceText");
        }
        let refs: string[];
        if (hasImages) {
          if (
            !Array.isArray(operation.images) ||
            operation.images.length === 0 ||
            operation.images.some((item) => typeof item !== "string" || !item.trim())
          ) {
            throw new Error("insert_image 的 images 必须是非空图片路径数组");
          }
          refs = operation.images;
        } else {
          if (typeof operation.kbId !== "string" || !/^[\p{L}\p{N}-]+$/u.test(operation.kbId)) {
            throw new Error("insert_image 的 kbId 无效");
          }
          if (!project.vaultId) {
            throw new Error("insert_image 使用 kbId 需要项目关联企业知识库");
          }
          if (knowledgeError) {
            throw new Error(`无法读取投标关联的知识库：${knowledgeError}`);
          }
          const entry = context.records.get(operation.kbId) ?? context.materials?.get(operation.kbId);
          if (!entry) {
            throw new Error(`知识库证据记录或素材不存在：${operation.kbId}`);
          }
          const imageFiles = asStringList(entry.fields.files).filter((rel) =>
            BASIC_IMAGE_EXTS.has(path.extname(rel).toLocaleLowerCase("en-US")),
          );
          if (imageFiles.length === 0) {
            throw new Error(`知识库记录不包含可挂载的图片文件：${operation.kbId}`);
          }
          refs = imageFiles.map((rel) => `kb:${entry.id}/${rel}`);
        }
        const batchExpanded: Array<{ op: AgentEdit; bytes: Uint8Array }> = [];
        for (const [imgIdx, ref] of refs.entries()) {
          const { images: _imgs, kbId: _kb, ...rest } = operation;
          const expanded: AgentEdit = {
            ...rest,
            op: "insert_image",
            image: ref,
          } as AgentEdit;
          if (imgIdx > 0) delete (expanded as { pageBreakBefore?: boolean }).pageBreakBefore;
          batchExpanded.push({ op: expanded, bytes: await readImage(expanded, ref) });
        }
        for (const item of batchExpanded) {
          images.set(item.op, item.bytes);
          resolvedOperations.push(item.op);
          originIndexByResolved.push(index);
        }
        continue;
      } else if (
        operation.op === "insert" &&
        typeof operation.markdown === "string"
      ) {
        const refs = markdownImageTokens(operation.markdown).images,
          contents: Uint8Array[] = [];
        for (const [imageIndex, image] of refs.entries())
          contents.push(await readImage(operation as AgentEdit, image.href, imageIndex));
        markdownImages.set(operation as AgentEdit, contents);
      }
      resolvedOperations.push(operation as AgentEdit);
      originIndexByResolved.push(index);
    } catch (error) {
      const resolvedIndex = resolvedOperations.length;
      resolutionErrors.set(
        resolvedIndex,
        error instanceof Error ? error.message : String(error),
      );
      resolvedOperations.push(operation as AgentEdit);
      originIndexByResolved.push(index);
    }
  }
  return {
    resolvedOperations,
    originIndexByResolved,
    facts,
    images,
    markdownImages,
    kbCopies,
    resolutionErrors,
  };
}

export function factReferences(fills: unknown): string[] {
  if (!Array.isArray(fills)) return [];
  return fills.flatMap((item) =>
    item &&
    typeof item === "object" &&
    (item as { status?: unknown }).status !== "removed" &&
    Array.isArray((item as { sources?: unknown }).sources)
      ? (item as { sources: unknown[] }).sources.flatMap((source) =>
          source &&
          typeof source === "object" &&
          typeof (source as { reference?: unknown }).reference === "string"
            ? [(source as { reference: string }).reference]
            : [],
        )
      : [],
  );
}

export function verifiedSources(
  fills: unknown,
  context: FactContext,
  knowledgeError?: string,
  quoteErrors: ReadonlyMap<string, string> = new Map(),
  kbMediaFileErrors: ReadonlyMap<string, string> = new Map(),
): FactCheckState[] {
  if (!Array.isArray(fills)) return [];
  return fills.flatMap((item) => {
    if (
      !item ||
      typeof item !== "object" ||
      typeof (item as { id?: unknown }).id !== "string" ||
      (item as { status?: unknown }).status === "removed"
    )
      return [];
    const fill = item as {
      id: string;
      sources?: FactSource[];
      thirdPartyHolder?: string;
      verified?: boolean;
    };
    const sources = Array.isArray(fill.sources) ? fill.sources : [];
    const issues: string[] = [],
      reviewableIssues: string[] = [];
    const evidenceDates = new Map<string, "expired" | "expiring_soon">();
    for (const source of sources) {
      const declaredHolder =
        source.thirdPartyHolder ??
        (source.subject === "third_party" ? fill.thirdPartyHolder : undefined);
      if (source.recordId) {
        const record = context.records.get(source.recordId);
        if (record?.issues.length)
          issues.push("引用资料核实签名失效，请重新核实资料");
        if (
          record?.validity === "expired" ||
          record?.validity === "expiring_soon"
        )
          evidenceDates.set(source.recordId, record.validity);
        if (!record && knowledgeError)
          issues.push("无法读取引用证据记录的当前状态");
      }
      if (source.materialId) {
        const material = context.materials?.get(source.materialId);
        if (!material && knowledgeError)
          issues.push("无法读取引用知识库素材的当前状态");
      }
      try {
        if (
          source.reference.startsWith("{{subject.") &&
          context.subject?.issues.length
        )
          issues.push("引用主体核实签名失效，请重新核实资料");
        let current: FactSource;
        if (source.media) {
          const parsed = parseKbMediaReference(source.reference);
          if (!parsed.ok && parsed.code === "bad_encoding") {
            throw new Error("KB 图片引用包含无效百分号编码");
          }
          if (!parsed.ok && parsed.code === "bad_format") {
            throw new Error("KB 图片证据记录或素材不存在");
          }
          const { decoded, id, relative } = parsed;
          const record = context.records.get(id);
          const material = !record ? context.materials?.get(id) : undefined;
          if (!record && !material)
            throw new Error("KB 图片证据记录或素材不存在");
          if (record) {
            if (!asStringList(record.fields.files).includes(relative))
              throw new Error("KB 图片已从证据记录中移除");
            const mediaFileError = kbMediaFileErrors.get(decoded);
            if (mediaFileError) throw new Error(mediaFileError);
            current = {
              ...recordFactSource(record, source.reference, declaredHolder, ""),
              media: true,
              imageIndex: source.imageIndex,
            };
          } else {
            if (!asStringList(material!.fields.files).includes(relative))
              throw new Error("KB 图片已从写作素材中移除");
            const mediaFileError = kbMediaFileErrors.get(decoded);
            if (mediaFileError) throw new Error(mediaFileError);
            current = {
              reference: source.reference,
              resolvedValue: "",
              verified: true,
              materialId: material!.id,
              media: true,
              imageIndex: source.imageIndex,
            };
          }
        } else {
          const resolved = resolveFactReferences(
            source.reference,
            context,
            declaredHolder,
          );
          current = resolved.sources[0];
          if (!current) throw new Error("事实引用来源无效");
        }
        if (current.resolvedValue !== source.resolvedValue)
          issues.push("引用资料字段内容已变化");
        if (!current.verified)
          reviewableIssues.push("引用资料未核实或效期、主体未知");
      } catch (error) {
        issues.push(error instanceof Error ? error.message : String(error));
        if (source.reference.startsWith("{{quote:")) {
          const relative = /^\{\{quote:([^|{}]+)\|/.exec(source.reference)?.[1];
          if (relative && quoteErrors.has(relative))
            issues.push(quoteErrors.get(relative)!);
        }
      }
    }
    return [
      {
        id: fill.id,
        verified: sources.length
          ? issues.length === 0 && reviewableIssues.length === 0
          : fill.verified === true,
        issues: [...new Set(issues)],
        reviewableIssues: [...new Set(reviewableIssues)],
        evidenceDates: [...evidenceDates].map(([recordId, validity]) => ({
          recordId,
          validity,
        })),
      },
    ];
  });
}

export async function resolveOutlineKbMediaStates(
  host: HostPort,
  vaultId: string | null,
  outline: OutlineDocument | null,
  records: ReadonlyMap<string, FactRecord>,
  materials?: ReadonlyMap<string, KbEntry>,
  extraKbIds?: Iterable<string>,
): Promise<Map<string, OutlineKbMediaState>> {
  const result = new Map<string, OutlineKbMediaState>();
  const boundIds = new Set<string>(extraKbIds ?? []);
  for (const node of outline?.nodes ?? []) {
    for (const binding of node.evidence ?? []) {
      if (binding.source === "kb") boundIds.add(binding.ref);
    }
  }
  if (boundIds.size === 0) return result;
  if (!vaultId) {
    for (const recordId of boundIds) {
      result.set(recordId, { kind: "error", reason: "项目未关联知识库" });
    }
    return result;
  }

  const kbRoot = knowledgeBasesRoot();
  const kb = new KnowledgeBase(host, kbRoot);
  const vaultRoot = kb.vaultRoot(vaultId);
  let physicalVaultRoot: string;
  try {
    physicalVaultRoot = await realpath(vaultRoot);
  } catch (error) {
    const reason =
      error instanceof Error ? error.message : "关联知识库目录不可读";
    for (const recordId of boundIds) {
      result.set(recordId, { kind: "error", reason });
    }
    return result;
  }

  for (const recordId of boundIds) {
    const record = records.get(recordId) ?? materials?.get(recordId);
    if (!record) {
      result.set(recordId, {
        kind: "error",
        reason: "知识库记录不存在或不可读",
      });
      continue;
    }
    const files = asStringList(record.fields.files);
    if (files.length === 0) {
      result.set(recordId, { kind: "no_images" });
      continue;
    }
    const hashes: string[] = [];
    let imageCandidateCount = 0;
    let lastError: string | null = null;
    for (const relative of files) {
      if (!isSafeVaultRelativeFile(relative)) {
        lastError = `附件路径无效：${relative}`;
        continue;
      }
      const extension = path.extname(relative).toLocaleLowerCase("en-US");
      if (!BASIC_IMAGE_EXTS.has(extension)) {
        continue;
      }
      imageCandidateCount++;
      try {
        const candidate = path.resolve(physicalVaultRoot, relative);
        const stat = await lstat(candidate);
        if (!stat.isFile() || stat.isSymbolicLink()) {
          lastError = `附件不是普通文件：${relative}`;
          continue;
        }
        const physical = await realpath(candidate);
        if (!inside(physicalVaultRoot, physical)) {
          lastError = `附件路径越界：${relative}`;
          continue;
        }
        const stored = await host.readBytes(physical);
        const normalized = host.normalizeImage
          ? await host.normalizeImage(stored, relative)
          : stored;
        hashes.push(nativeSha256Hex(normalized));
      } catch (error) {
        lastError =
          error instanceof Error ? error.message : `附件读取失败：${relative}`;
      }
    }
    if (lastError) {
      result.set(recordId, {
        kind: "error",
        reason: lastError,
      });
    } else if (hashes.length > 0) {
      result.set(recordId, { kind: "ok", hashes });
    } else if (imageCandidateCount === 0) {
      result.set(recordId, { kind: "no_images" });
    } else {
      result.set(recordId, {
        kind: "error",
        reason: "知识库证照图片不可读或已损坏",
      });
    }
  }
  return result;
}
