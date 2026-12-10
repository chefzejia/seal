import { createHash, randomUUID } from "node:crypto";
import { lstat, readdir, readFile, realpath, stat } from "node:fs/promises";
import * as path from "node:path";
import type { HostPort } from "../core/host.js";
import { readProject } from "../core/bid/project.js";
import { checkDraft, evaluateCoverageMarks } from "../core/bid/check.js";
import { isCurrentAuthorization } from "../core/bid/authorization.js";
import { pendingFingerprint } from "../core/bid/pending-fingerprint.js";
import type { CoverageMark } from "../core/bid/human-review.js";
import { hasUnresolvedLedgerIncident, resolveLedger } from "../core/bid/ledger-integrity.js";
import { CHECK_CODES, completeProjectCheck, type DraftCheckReport } from "../core/bid/report.js";
import { checkRequirements } from "../core/bid/requirements.js";
import {
  checkOutlineConsistency,
  evaluateKbExclusions,
  evaluateOutlineConfirmation,
  isSafeMaterialPath,
  type OutlineDocument,
  type OutlineKbMediaState,
  type OutlineMaterialState,
} from "../core/bid/outline.js";
import { bodyViewNodes } from "../core/docx/document-view.js";
import { validatePackageStructure } from "../core/docx/package-structure.js";
import type { PendingReadMark } from "../core/docx/read-document.js";
import { sealRanges } from "../core/docx/seal-ranges.js";
import { visibleOffsetBefore } from "../core/docx/visible-surgery.js";
import { buildOutlineView } from "../workbench/outline.js";
import { knowledgeBasesRoot } from "./knowledge-base-service.js";
import { OUTLINE_IMAGE_EXTENSIONS } from "./shell-shared.js";
import {
  anchorAt,
  draftPath,
  inside,
  ledgerAt,
  nativeSha256Hex,
  physicalProjectPath,
  readBase,
  readOutlineState,
  readRequirementsState,
  readTypographyState,
  registeredTenderSources,
} from "./project-paths.js";
import {
  factReferences,
  loadFactContext,
  resolveOutlineKbMediaStates,
  verifiedSources,
} from "./project-facts.js";

export async function listProjectMaterials(root: string): Promise<string[]> {
  const physicalRoot = await realpath(root);
  const materialsRoot = path.join(physicalRoot, "materials");
  try {
    const rootStat = await lstat(materialsRoot);
    if (rootStat.isSymbolicLink() || !rootStat.isDirectory()) return [];
    const physicalMaterials = await realpath(materialsRoot);
    if (physicalMaterials !== materialsRoot) return [];
  } catch (error) {
    if ((error as NodeJS.ErrnoException).code === "ENOENT") return [];
    throw error;
  }

  const collected: string[] = [];
  const walk = async (dir: string): Promise<void> => {
    const entries = await readdir(dir, { withFileTypes: true });
    for (const entry of entries) {
      const full = path.join(dir, entry.name);
      const stat = await lstat(full);
      if (stat.isSymbolicLink()) continue;
      const physical = await realpath(full);
      if (!inside(materialsRoot, physical)) continue;
      if (stat.isDirectory()) {
        await walk(physical);
      } else if (stat.isFile()) {
        const rel = path.relative(physicalRoot, physical).split(path.sep).join("/");
        collected.push(rel);
      }
    }
  };
  await walk(materialsRoot);
  return collected.sort();
}

export async function resolveOutlineMaterialStates(
  host: HostPort,
  root: string,
  outline: OutlineDocument,
): Promise<Map<string, OutlineMaterialState>> {
  const states = new Map<string, OutlineMaterialState>();
  const physicalRoot = await realpath(root);

  const checkMaterialFile = async (relative: string): Promise<string | null> => {
    if (!isSafeMaterialPath(relative)) return null;
    try {
      const full = path.resolve(physicalRoot, relative);
      const stat = await lstat(full);
      if (!stat.isFile() || stat.isSymbolicLink()) return null;
      const physical = await realpath(full);
      if (!inside(path.join(physicalRoot, "materials"), physical)) return null;
      return physical;
    } catch {
      return null;
    }
  };

  for (const node of outline.nodes) {
    for (const binding of node.evidence ?? []) {
      if (binding.source !== "material") continue;
      if (states.has(binding.ref) && !binding.renderedPages?.length) continue;

      const refPhysical = await checkMaterialFile(binding.ref);
      if (!refPhysical) {
        states.set(binding.ref, {
          exists: false,
          readable: false,
          kind: "other",
          error: `绑定的材料文件不存在或不可读：${binding.ref}`,
        });
        continue;
      }

      const ext = path.extname(binding.ref).toLocaleLowerCase("en-US");
      if (binding.renderedPages && binding.renderedPages.length > 0) {
        const missingPages: string[] = [];
        const expectedImageHashes: string[] = [];
        for (const page of binding.renderedPages) {
          const pagePhysical = await checkMaterialFile(page);
          if (!pagePhysical) {
            missingPages.push(page);
            continue;
          }
          try {
            const rawBytes = await readFile(pagePhysical);
            const normalized = host.normalizeImage
              ? await host.normalizeImage(rawBytes, page)
              : rawBytes;
            expectedImageHashes.push(nativeSha256Hex(normalized));
          } catch {
            missingPages.push(page);
          }
        }
        states.set(binding.ref, {
          exists: true,
          readable: missingPages.length === 0,
          kind: ext === ".pdf" ? "pdf" : "image",
          expectedImageHashes,
          ...(missingPages.length > 0 ? { missingPages } : {}),
        });
        continue;
      }

      if (OUTLINE_IMAGE_EXTENSIONS.has(ext)) {
        try {
          const rawBytes = await readFile(refPhysical);
          const normalized = host.normalizeImage
            ? await host.normalizeImage(rawBytes, binding.ref)
            : rawBytes;
          states.set(binding.ref, {
            exists: true,
            readable: true,
            kind: "image",
            expectedImageHashes: [nativeSha256Hex(normalized)],
          });
        } catch (error) {
          states.set(binding.ref, {
            exists: true,
            readable: false,
            kind: "image",
            error: `材料图片无法解码（${binding.ref}）：${error instanceof Error ? error.message : String(error)}`,
          });
        }
        continue;
      }

      if (ext === ".pdf") {
        try {
          await readFile(refPhysical);
          states.set(binding.ref, {
            exists: true,
            readable: true,
            kind: "pdf",
            expectedImageHashes: [],
          });
        } catch (error) {
          states.set(binding.ref, {
            exists: true,
            readable: false,
            kind: "pdf",
            error: error instanceof Error ? error.message : String(error),
          });
        }
        continue;
      }

      if (ext === ".docx") {
        try {
          await readFile(refPhysical);
          states.set(binding.ref, {
            exists: true,
            readable: true,
            kind: "docx",
            expectedImageHashes: [],
          });
        } catch (error) {
          states.set(binding.ref, {
            exists: true,
            readable: false,
            kind: "docx",
            error: error instanceof Error ? error.message : String(error),
          });
        }
        continue;
      }

      if (ext === ".txt" || ext === ".md") {
        try {
          new TextDecoder("utf-8", { fatal: true }).decode(
            await readFile(refPhysical),
          );
          states.set(binding.ref, {
            exists: true,
            readable: true,
            kind: "text",
            expectedImageHashes: [],
          });
        } catch (error) {
          states.set(binding.ref, {
            exists: true,
            readable: false,
            kind: "text",
            error: error instanceof Error ? error.message : String(error),
          });
        }
        continue;
      }

      try {
        await readFile(refPhysical);
        states.set(binding.ref, {
          exists: true,
          readable: true,
          kind: "other",
          expectedImageHashes: [],
        });
      } catch (error) {
        states.set(binding.ref, {
          exists: true,
          readable: false,
          kind: "other",
          error: error instanceof Error ? error.message : String(error),
        });
      }
    }
  }
  return states;
}

const MAX_SNAPSHOT_CACHE = 8;
const hostCacheIds = new WeakMap<HostPort, number>();
let nextHostCacheId = 1;
let snapshotCacheEpoch = 0;
const rootAliasToPhysical = new Map<string, string>();
export type ProjectSnapshot = Awaited<ReturnType<typeof computeProjectSnapshot>>;
const snapshotCache = new Map<
  string,
  { physicalRoot: string; snapshot: ProjectSnapshot }
>();
const snapshotInFlight = new Map<
  string,
  { physicalRoot: string; promise: Promise<ProjectSnapshot> }
>();

function getHostCacheId(host: HostPort): number {
  let id = hostCacheIds.get(host);
  if (id === undefined) {
    id = nextHostCacheId++;
    hostCacheIds.set(host, id);
  }
  return id;
}

/** Clear cached snapshots for a project directory (or all projects when root is omitted). */
export function invalidateProjectSnapshotCache(root?: string): void {
  snapshotCacheEpoch++;
  if (root === undefined) {
    snapshotCache.clear();
    snapshotInFlight.clear();
    return;
  }
  const resolved = path.resolve(root);
  const physical = rootAliasToPhysical.get(resolved);
  if (!physical) {
    snapshotCache.clear();
    snapshotInFlight.clear();
    return;
  }
  for (const [key, entry] of snapshotCache) {
    if (entry.physicalRoot === physical || entry.physicalRoot === resolved) {
      snapshotCache.delete(key);
    }
  }
  for (const [key, entry] of snapshotInFlight) {
    if (entry.physicalRoot === physical || entry.physicalRoot === resolved) {
      snapshotInFlight.delete(key);
    }
  }
}

/** Compute a sub-millisecond filesystem fingerprint covering project metadata, drafts, materials, exports, and linked KB state. */
export async function computeProjectStamp(
  host: HostPort,
  root: string,
): Promise<string> {
  const statTag = async (label: string, target: string): Promise<string> => {
    try {
      const st = await stat(target, { bigint: true });
      return `${label}:${st.size}:${st.mtimeNs}:${st.ctimeNs}:${st.ino}`;
    } catch (error) {
      if ((error as NodeJS.ErrnoException).code === "ENOENT") {
        return `${label}:-`;
      }
      return `${label}:err`;
    }
  };
  const MAX_DEPTH = 64;
  const MAX_ENTRIES = 100_000;
  const dirTag = async (label: string, dir: string): Promise<string> => {
    const hasher = createHash("sha256");
    const visitedDirs = new Set<string>();
    let count = 0;
    let truncated = false;
    const pushEntry = (token: string) => {
      hasher.update(token);
      hasher.update("\0");
    };
    const walk = async (
      prefix: string,
      currentDir: string,
      depth: number,
    ): Promise<void> => {
      let dirStat;
      try {
        dirStat = await lstat(currentDir, { bigint: true });
      } catch (error) {
        pushEntry(
          (error as NodeJS.ErrnoException).code === "ENOENT"
            ? `${prefix}:-`
            : `${prefix}:err`,
        );
        return;
      }
      if (dirStat.isSymbolicLink() || !dirStat.isDirectory()) {
        pushEntry(
          `${prefix}:non-dir:${dirStat.size}:${dirStat.mtimeNs}:${dirStat.ctimeNs}:${dirStat.ino}`,
        );
        return;
      }
      const dirKey = `${dirStat.dev}:${dirStat.ino}`;
      if (visitedDirs.has(dirKey)) {
        pushEntry(`${prefix}:cycle`);
        return;
      }
      visitedDirs.add(dirKey);

      let names: string[];
      try {
        names = (await readdir(currentDir)).sort();
      } catch (error) {
        pushEntry(
          (error as NodeJS.ErrnoException).code === "ENOENT"
            ? `${prefix}:-`
            : `${prefix}:err`,
        );
        return;
      }
      for (const name of names) {
        if (count >= MAX_ENTRIES) {
          truncated = true;
          break;
        }
        count++;
        const rel = `${prefix}/${name}`;
        const full = path.join(currentDir, name);
        try {
          const st = await lstat(full, { bigint: true });
          if (st.isSymbolicLink()) {
            pushEntry(`${rel}:link:${st.size}:${st.mtimeNs}:${st.ctimeNs}:${st.ino}`);
          } else if (st.isDirectory()) {
            if (depth >= MAX_DEPTH) {
              truncated = true;
              pushEntry(`${rel}:dir-depth-limit`);
            } else {
              pushEntry(`${rel}:dir`);
              await walk(rel, full, depth + 1);
            }
          } else {
            pushEntry(`${rel}:${st.size}:${st.mtimeNs}:${st.ctimeNs}:${st.ino}`);
          }
        } catch (error) {
          pushEntry(
            (error as NodeJS.ErrnoException).code === "ENOENT"
              ? `${rel}:-`
              : `${rel}:err`,
          );
        }
      }
    };
    await walk(label, dir, 0);
    if (truncated) {
      pushEntry(`${label}:unbounded:${randomUUID()}`);
    }
    return `${label}:${hasher.digest("hex")}`;
  };
  const anchorPath = await host.ledgerAnchorPath?.(root, false);
  let linkedVaultId: string | null = null;
  try {
    const rawProject = JSON.parse(
      await readFile(path.join(root, "seal-project.json"), "utf8"),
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
        Promise.resolve(`kb-root:${kbRoot}`),
        statTag("kb-meta", path.join(vaultDir, "vault.json")),
        statTag("kb-subject", path.join(vaultDir, "subject.md")),
        statTag("kb-log", path.join(vaultDir, "log.jsonl")),
        dirTag("kb-records", path.join(vaultDir, "records")),
        dirTag("kb-materials", path.join(vaultDir, "materials")),
        dirTag("kb-files", path.join(vaultDir, "files")),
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
    dirTag("tender", path.join(root, "tender")),
    ...kbTags,
  ]);
  return nativeSha256Hex(parts.join("|"));
}

export async function readProjectSnapshot(
  host: HostPort,
  root: string,
  options?: { cache?: boolean },
): Promise<ProjectSnapshot> {
  if (options?.cache === false) {
    return computeProjectSnapshot(host, root);
  }
  const resolved = path.resolve(root);
  const physicalRoot = await physicalProjectPath(resolved);
  rootAliasToPhysical.set(resolved, physicalRoot);
  rootAliasToPhysical.set(physicalRoot, physicalRoot);
  const stamp = await computeProjectStamp(host, physicalRoot);
  const key = `${getHostCacheId(host)}|${physicalRoot}|${stamp}`;
  const cached = snapshotCache.get(key);
  if (cached) {
    snapshotCache.delete(key);
    snapshotCache.set(key, cached);
    return cached.snapshot;
  }
  const existingFlight = snapshotInFlight.get(key);
  if (existingFlight) {
    return existingFlight.promise;
  }
  const epochBefore = snapshotCacheEpoch;
  const promise = computeProjectSnapshot(host, root).then((snapshot) => {
    if (snapshotCacheEpoch === epochBefore) {
      if (snapshotCache.has(key)) snapshotCache.delete(key);
      while (snapshotCache.size >= MAX_SNAPSHOT_CACHE) {
        const oldest = snapshotCache.keys().next().value;
        if (oldest === undefined) break;
        snapshotCache.delete(oldest);
      }
      snapshotCache.set(key, { physicalRoot, snapshot });
    }
    return snapshot;
  }).finally(() => {
    const current = snapshotInFlight.get(key);
    if (current?.promise === promise) {
      snapshotInFlight.delete(key);
    }
  });
  snapshotInFlight.set(key, { physicalRoot, promise });
  return promise;
}

async function computeProjectSnapshot(host: HostPort, root: string) {
  const project = await readProject(host, root),
    rawLedger = await ledgerAt(root);
  const secret = (await host.authorizationKey?.(false)) ?? null,
    anchor = await anchorAt(host, root, false);
  const ledger = await resolveLedger(rawLedger, root, secret, anchor.value);
  const references = factReferences(ledger.fills);
  const loaded = await loadFactContext(host, root, project, references, false);
  const facts = verifiedSources(
    ledger.fills,
    loaded.context,
    loaded.knowledgeError,
    loaded.quoteErrors,
    loaded.kbMediaFileErrors,
  );
  const volumes: Array<{
    name: string;
    file: string;
    draft: Uint8Array;
    base: Uint8Array;
    draftParts?: ReadonlyMap<string, Uint8Array>;
    baseParts?: ReadonlyMap<string, Uint8Array>;
  }> = [];
  for (const name of project.drafts) {
    const file = await draftPath(root, name),
      baseFile = await draftPath(root, name, true);
    const draft = await readBase(root, file),
      base = await readBase(root, baseFile);
    let draftParts: ReadonlyMap<string, Uint8Array> | undefined;
    try {
      draftParts = await validatePackageStructure(draft);
    } catch {
      /* Corrupt packages are reported by C01/C17 with exact check diagnostics. */
    }
    let baseParts: ReadonlyMap<string, Uint8Array> | undefined;
    try {
      baseParts = await validatePackageStructure(base);
    } catch {
      /* Corrupt baseline packages are reported by C06/C07/C15. */
    }
    volumes.push({ name, file, draft, base, draftParts, baseParts });
  }
  const draftPartsByName = new Map<string, ReadonlyMap<string, Uint8Array>>();
  const basePartsByName = new Map<string, ReadonlyMap<string, Uint8Array>>();
  for (const volumeItem of volumes) {
    if (volumeItem.draftParts) draftPartsByName.set(volumeItem.name, volumeItem.draftParts);
    if (volumeItem.baseParts) basePartsByName.set(volumeItem.name, volumeItem.baseParts);
  }
  const requirements = await readRequirementsState(root);
  const outline = await readOutlineState(root);
  const typography = await readTypographyState(root);
  const materials = await listProjectMaterials(root);
  const sources = await registeredTenderSources(root, project, ledger);
  const decoder = new TextDecoder("utf-8", { fatal: true });
  const reviewContext = {
    root,
    vaultId: project.vaultId,
    deadline: project.deadline,
    mandatoryKbDigest: loaded.mandatoryKbDigest,
  };
  const outlineConfirmation = await evaluateOutlineConfirmation({
    outlineState: outline,
    confirmation: ledger.outlineConfirmation,
    root,
    secret,
    context: reviewContext,
  });
  const kbExclusions = await evaluateKbExclusions({
    exclusions: ledger.kbExclusions,
    root,
    secret,
    context: {
      vaultId: project.vaultId,
      deadline: project.deadline,
    },
    currentEntryDigests: loaded.kbEntryDigests,
  });
  const materialStates =
    outline.kind === "value"
      ? await resolveOutlineMaterialStates(host, root, outline.outline)
      : new Map<string, OutlineMaterialState>();
  const activeCopyKbIds = (ledger.kbCopies ?? [])
    .filter((item) => item && typeof item === "object" && item.status !== "removed")
    .map((item) => item.kbId);
  const kbRecordMediaStates =
    outline.kind === "value" ||
    loaded.mandatoryKbEntries.length > 0 ||
    activeCopyKbIds.length > 0
      ? await resolveOutlineKbMediaStates(
          host,
          project.vaultId,
          outline.kind === "value" ? outline.outline : null,
          loaded.context.records,
          loaded.kbMaterials,
          [
            ...loaded.mandatoryKbEntries.map((entry) => entry.id),
            ...activeCopyKbIds,
          ],
        )
      : new Map<string, OutlineKbMediaState>();
  const outlineResults = await checkOutlineConsistency({
    outlineState: outline,
    confirmationStatus: outlineConfirmation.status,
    workflowMode: project.workflowMode,
    drafts: new Map(volumes.map((item) => [item.name, item.draft])),
    draftParts: draftPartsByName,
    baseParts: basePartsByName,
    ledger,
    kbRecordHasFiles: loaded.kbRecordHasFiles,
    kbMaterialIds: new Set(loaded.kbMaterials.keys()),
    kbRecordMediaStates,
    materialStates,
    mandatoryKbEntries: loaded.mandatoryKbEntries,
    kbPolicies: loaded.kbPolicies,
    kbEntryDigests: loaded.kbEntryDigests,
    excludedKbIds: kbExclusions.validIds,
    kbPolicyErrors: loaded.kbPolicyErrors,
  });
  const outlineView = buildOutlineView({
    outlineState: outline,
    confirmationStatus: outlineConfirmation.status,
    confirmedAt: outlineConfirmation.valid
      ? (ledger.outlineConfirmation?.confirmedAt ?? null)
      : null,
    requirements,
    kbRecords: loaded.kbRecords,
    materials,
    c17Issues: outlineResults,
    mandatoryKbEntries: loaded.mandatoryKbEntries,
    kbExclusions: ledger.kbExclusions ?? [],
    validExcludedKbIds: kbExclusions.validIds,
  });
  const validCoverageMarks: CoverageMark[] = [];
  const expiredCoverageIds = new Set<string>();
  for (const volumeItem of volumes) {
    if (!volumeItem.draftParts) continue;
    const xml = decoder.decode(volumeItem.draftParts.get("word/document.xml")!);
    const evaluated = await evaluateCoverageMarks({
      marks: ledger.requirements,
      draft: volumeItem.name,
      xml,
      root,
      secret,
      context: reviewContext,
      requirements,
    });
    validCoverageMarks.push(...evaluated.validMarks);
    for (const id of evaluated.expiredIds) expiredCoverageIds.add(id);
  }
  const coveredIds = new Set(validCoverageMarks.map((mark) => mark.id));
  const requirementResults = await checkRequirements(
    requirements,
    sources,
    new Map(volumes.map((item) => [item.name, item.draft])),
    coveredIds,
    draftPartsByName,
  );
  const allOutlineInvalidAuths = [
    ...(outlineConfirmation.invalidAuthorization
      ? [outlineConfirmation.invalidAuthorization]
      : []),
    ...kbExclusions.invalidAuthorizations,
  ];
  const volumeNames = new Set(volumes.map((item) => item.name));
  const reports: DraftCheckReport[] = [];
  for (const [index, item] of volumes.entries()) {
    const c17ForVolume = outlineResults.filter(
      (issue) =>
        issue.draft === item.name ||
        (index === 0 && (!issue.draft || !volumeNames.has(issue.draft))),
    );
    reports.push(
      await checkDraft(host, {
        name: item.name,
        root,
        draft: item.draft,
        base: item.base,
        ...(item.draftParts ? { draftParts: item.draftParts } : {}),
        ...(item.baseParts ? { baseParts: item.baseParts } : {}),
        ledger: rawLedger,
        project,
        secret,
        anchor: anchor.value,
        factStates: facts,
        requirementsState: requirements,
        knownDrafts: project.drafts,
        includeOrphanCoverage: index === 0,
        outline: {
          C17: c17ForVolume,
          ...(index === 0 && allOutlineInvalidAuths.length > 0
            ? { invalidAuthorizations: allOutlineInvalidAuths }
            : {}),
        },
        ...(loaded.identity ? { identity: loaded.identity } : {}),
        ...(project.vaultId && loaded.knowledgeError
          ? { identityError: "关联知识库无法读取，C09 主体检查未知" }
          : {}),
        ...(index === 0 ? { requirements: requirementResults } : {}),
      }),
    );
  }
  const summary = completeProjectCheck(reports);
  if (volumes.length === 0) {
    const orphanCoverage = await evaluateCoverageMarks({
      marks: ledger.requirements,
      draft: "",
      xml: "",
      root,
      secret,
      context: reviewContext,
      knownDrafts: project.drafts,
      includeOrphanCoverage: true,
    });
    const unresolvedIncident = await hasUnresolvedLedgerIncident(
      ledger,
      root,
      secret,
    );
    summary.counts.C12 = requirementResults.C12.length;
    summary.blockingCounts.C12 = requirementResults.C12.length;
    summary.counts.C14 = requirementResults.C14.length;
    summary.blockingCounts.C14 = requirementResults.C14.length;
    summary.counts.C15 =
      orphanCoverage.invalidAuthorizations.length +
      allOutlineInvalidAuths.length +
      (unresolvedIncident ? 1 : 0);
    summary.blockingCounts.C15 = summary.counts.C15;
    summary.counts.C17 = outlineResults.length;
    summary.blockingCounts.C17 = outlineResults.length;
  }
  const revision = nativeSha256Hex(
    JSON.stringify([
      project,
      ledger,
      anchor.value,
      requirements,
      outline,
      typography,
      materials,
      facts,
      loaded.identity,
      loaded.mandatoryKbDigest,
      loaded.kbPolicyErrors,
      volumes.map((item) => [
        item.name,
        nativeSha256Hex(item.draft),
        nativeSha256Hex(item.base),
      ]),
    ]),
  );
  return {
    project,
    ledger,
    secret,
    anchor,
    volumes,
    reports,
    requirements,
    requirementResults,
    outline,
    typography,
    outlineConfirmation,
    outlineResults,
    outlineSummary: outlineView.summary,
    materials,
    kbRecords: loaded.kbRecords,
    mandatoryKbDigest: loaded.mandatoryKbDigest,
    mandatoryKbEntries: loaded.mandatoryKbEntries,
    kbExclusions,
    coverageSummary: {
      validMarks: validCoverageMarks,
      expiredIds: [...expiredCoverageIds],
    },
    revision,
    identity: loaded.identity,
    identityError: loaded.knowledgeError,
    ...summary,
  };
}

export function pageReport(
  report: DraftCheckReport,
  group: string | undefined,
  offset: number,
  limit: number,
) {
  const counts = Object.fromEntries(
    CHECK_CODES.map((code) => [code, report.results[code].length]),
  );
  const results = Object.fromEntries(
    CHECK_CODES.filter((code) => !group || code === group).map((code) => [
      code,
      report.results[code].slice(offset, offset + limit),
    ]),
  );
  const remaining = Object.fromEntries(
    Object.entries(results).map(([code, values]) => [
      code,
      Math.max(0, counts[code] - offset - values.length),
    ]),
  );
  const readonly = report.readonlyHints ?? [];
  const readonlyHints =
    !group || group === "C02"
      ? {
          items: readonly.slice(offset, offset + limit),
          count: readonly.length,
          remaining: Math.max(0, readonly.length - offset - limit),
          truncated: readonly.length > offset + limit,
          ...(readonly.length > offset + limit
            ? {
                continuation: {
                  tool: "seal_doc_read",
                  arguments: { file: report.draft, mode: "blocks", limit: 50 },
                  instruction:
                    "调用 seal_doc_read 并提供 project；使用返回的 next 继续读取，直至 next 为 null。CLI 将 next 中的 mode、limit、maxChars、context 和 cursor 传给对应选项。",
                },
              }
            : {}),
        }
      : undefined;
  return {
    ...report,
    results,
    counts,
    remaining,
    truncated: Object.fromEntries(
      Object.entries(remaining).map(([code, value]) => [code, value > 0]),
    ),
    offset,
    limit,
    nextOffset: Object.values(remaining).some((value) => value > 0)
      ? offset + limit
      : null,
    readonlyHints,
  };
}

export async function lightweightDraftPending(input: {
  draftName: string;
  draftBytes: Uint8Array;
  baseBytes: Uint8Array;
  rawLedger: unknown;
  root: string;
  project: Awaited<ReturnType<typeof readProject>>;
  secret: Uint8Array | null;
  anchorValue: unknown;
}): Promise<{ pending: PendingReadMark[]; baselineWarning?: string }> {
  const {
    draftName,
    draftBytes,
    baseBytes,
    rawLedger,
    root,
    project,
    secret,
    anchorValue,
  } = input;
  const ledger = await resolveLedger(rawLedger, root, secret, anchorValue);
  if (
    ledger.integrityIncident?.recoveryNeeded &&
    (await hasUnresolvedLedgerIncident(ledger, root, secret))
  ) {
    throw new Error("台账无法核验，待定项状态未知");
  }

  let baselineWarning: string | undefined;
  const baseValid =
    typeof ledger.bases?.[draftName] === "string" &&
    ledger.bases[draftName] === nativeSha256Hex(baseBytes);
  if (!baseValid) {
    if (baseBytes.length === 0) {
      baselineWarning = "分册基准缺失或损坏";
    } else {
      try {
        await validatePackageStructure(baseBytes);
        baselineWarning = "分册基准与已封印摘要不一致或摘要缺失";
      } catch {
        baselineWarning = "分册基准缺失或损坏";
      }
    }
  }

  const draftItems = ledger.pending.filter(
    (entry) => entry.draft === draftName && entry.status !== "removed",
  );
  if (draftItems.length === 0) {
    return { pending: [], ...(baselineWarning ? { baselineWarning } : {}) };
  }

  let xml: string;
  try {
    const parts = await validatePackageStructure(draftBytes);
    xml = new TextDecoder("utf-8", { fatal: true }).decode(
      parts.get("word/document.xml")!,
    );
  } catch {
    return { pending: [], ...(baselineWarning ? { baselineWarning } : {}) };
  }

  let ranges: ReturnType<typeof sealRanges> = [];
  try {
    ranges = sealRanges(xml);
  } catch {
    return { pending: [], ...(baselineWarning ? { baselineWarning } : {}) };
  }

  const rangeByName = new Map(
    ranges.map((candidate) => [candidate.name, candidate]),
  );
  let bodyNodes: ReturnType<typeof bodyViewNodes> | undefined;
  const pending: PendingReadMark[] = [];

  for (const item of draftItems) {
    const range = rangeByName.get(`_Seal_P_${item.id}`);
    const confirmed =
      item.status === "confirmed" &&
      !!range &&
      !!secret &&
      (await isCurrentAuthorization(secret, item.confirmation, {
        kind: "confirm",
        project: root,
        item: item.id,
        fingerprint: pendingFingerprint(item, range.text, {
          vaultId: project.vaultId,
          deadline: project.deadline,
        }),
      }));
    if (confirmed || !range || !range.text) continue;

    bodyNodes ??= bodyViewNodes(xml);
    let address: string | undefined;
    let offset: number | undefined;
    const locate = (nodes: ReturnType<typeof bodyViewNodes>) => {
      for (const node of nodes) {
        if (node.start <= range.startXml && node.end >= range.endXml) {
          if (node.kind === "paragraph" || node.kind === "cell") {
            address = node.address;
            offset = visibleOffsetBefore(
              node.xml,
              range.startXml - node.start,
            );
          }
          locate(node.children);
        }
      }
    };
    locate(bodyNodes);
    if (address !== undefined) {
      pending.push({
        address,
        find: range.text,
        category: item.category,
        ...(offset !== undefined ? { offset } : {}),
      });
    }
  }

  return { pending, ...(baselineWarning ? { baselineWarning } : {}) };
}
