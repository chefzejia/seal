import { lstat, readFile, realpath, unlink } from "node:fs/promises";
import * as path from "node:path";
import type { HostPort } from "../core/host.js";
import {
  initializeProject,
  persistExtractedDraft,
  prepareExtractedDraft,
  readProject,
  type WorkflowMode,
} from "../core/bid/project.js";
import { editBidDraft, persistEditedDraft } from "../core/bid/edit.js";
import { resolveLedger, sealLedger } from "../core/bid/ledger-integrity.js";
import { readDocument, type ReadDocumentCursor, type ReadDocumentMode, type PendingReadMark } from "../core/docx/read-document.js";
import type { ExtractionRange } from "../core/docx/range-extraction.js";
import { parseTypographySpec, TYPOGRAPHY_FORMAT, validateTypographySpec, type TypographySpec } from "../core/docx/typography.js";
import { CHECK_CODES } from "../core/bid/report.js";
import { paginateRequirements, parseRequirements, patchRequirements, validateRequirementsBatch, type Requirement } from "../core/bid/requirements.js";
import {
  assertLockedTemplateTransitions,
  canonicalOutlineDigest,
  evaluateKbExclusions,
  evaluateOutlineConfirmation,
  parseOutline,
  patchOutline,
  validateOutlineInput,
  type OutlineDocument,
} from "../core/bid/outline.js";
import { buildOutlineView } from "../workbench/outline.js";
import { assertOutputIsolation } from "./output-isolation.js";
import { createPathRwMutex } from "./shell-shared.js";
import {
  anchorAt,
  draftPath,
  existing,
  inspectProjectJsonFile,
  ledgerAt,
  ledgerKey,
  nativeSha256Hex,
  physicalProjectPath,
  projectMutationIsolationTargets,
  readBase,
  readOutlineState,
  readRequirementsState,
  readTypographyState,
  registeredTenderSources,
  volume,
} from "./project-paths.js";
import { factValues, loadFactContext, resolveOperations, type InputAgentEdit } from "./project-facts.js";
import {
  computeProjectStamp,
  invalidateProjectSnapshotCache,
  listProjectMaterials,
  pageReport,
  readProjectSnapshot,
  lightweightDraftPending,
} from "./project-snapshot.js";
import { diagnoseEditFailure } from "./project-edit-diagnostics.js";

export {
  readOutlineState,
  readTypographyState,
  listProjectMaterials,
  invalidateProjectSnapshotCache,
  computeProjectStamp,
  readProjectSnapshot,
};

/** Tools, CLI, and owner UI share this readers-writer lock per resolved physical project directory. */
const projectRwMutex = createPathRwMutex((root) =>
  physicalProjectPath(path.resolve(root)),
);

/** Shared read lock allows concurrent read-only snapshots, checks, and UI polling without writer starvation. */
export const serializedProjectRead = projectRwMutex.read;

/** Exclusive write lock serializes mutations and clears any cached snapshots around the write boundary. */
export async function serializedProject<T>(
  root: string,
  operation: () => Promise<T>,
): Promise<T> {
  return projectRwMutex.write(root, async () => {
    invalidateProjectSnapshotCache(root);
    try {
      return await operation();
    } finally {
      invalidateProjectSnapshotCache(root);
    }
  });
}

async function writeProjectJsonFile(
  host: HostPort,
  root: string,
  project: Awaited<ReturnType<typeof readProject>>,
  filename: string,
  serialized: string,
): Promise<void> {
  if (!host.writeFiles) throw new Error("宿主不支持原子文件批次");
  const target = path.join(root, filename);
  assertOutputIsolation(
    { files: [target] },
    projectMutationIsolationTargets(root, project),
  );
  const inspected = await inspectProjectJsonFile(root, filename);
  if (inspected.status === "invalid") {
    throw new Error(inspected.reason);
  }
  await host.writeFiles([
    { path: target, data: new TextEncoder().encode(serialized) },
  ]);
}

async function writeRequirementsFile(
  host: HostPort,
  root: string,
  project: Awaited<ReturnType<typeof readProject>>,
  items: readonly Requirement[],
): Promise<void> {
  const serialized = JSON.stringify(
    { format: "seal-requirements-1", items },
    null,
    2,
  );
  if (parseRequirements(serialized).kind !== "value") {
    throw new Error("要求清单序列化校验失败");
  }
  await writeProjectJsonFile(host, root, project, "requirements.json", serialized);
}

export async function writeOutlineFile(
  host: HostPort,
  root: string,
  project: Awaited<ReturnType<typeof readProject>>,
  outline: OutlineDocument,
): Promise<void> {
  const serialized = JSON.stringify(outline, null, 2);
  if (parseOutline(serialized).kind !== "value") {
    throw new Error("编制大纲序列化校验失败");
  }
  const previousState = await readOutlineState(root);
  if (previousState.kind === "value") {
    assertLockedTemplateTransitions(previousState.outline, outline);
  }
  await writeProjectJsonFile(host, root, project, "outline.json", serialized);
}

/** Validate and atomically write typography.json inside the project directory. */
export async function writeTypographyFile(
  host: HostPort,
  root: string,
  project: Awaited<ReturnType<typeof readProject>>,
  rawSpec: unknown,
): Promise<{ spec: TypographySpec; digest: string }> {
  const spec = validateTypographySpec(rawSpec);
  const serialized = JSON.stringify(spec, null, 2);
  const reparsed = parseTypographySpec(serialized);
  if (reparsed.kind !== "value") {
    throw new Error(
      `排版规范序列化校验失败：${reparsed.kind === "error" ? reparsed.reason : reparsed.kind}`,
    );
  }
  await writeProjectJsonFile(host, root, project, "typography.json", serialized);
  return { spec: reparsed.spec, digest: reparsed.digest };
}

/** Safely remove project typography.json when present inside the project directory. */
export async function clearTypographyFile(
  _host: HostPort,
  root: string,
  project: Awaited<ReturnType<typeof readProject>>,
): Promise<{ cleared: boolean }> {
  const target = path.join(root, "typography.json");
  assertOutputIsolation(
    { files: [target] },
    projectMutationIsolationTargets(root, project),
  );
  const inspected = await inspectProjectJsonFile(root, "typography.json");
  if (inspected.status === "missing") {
    return { cleared: false };
  }
  if (inspected.status === "invalid") {
    throw new Error(inspected.reason);
  }
  await unlink(inspected.physicalTarget);
  return { cleared: true };
}

export type ProjectCommand =
  | {
      action: "init";
      root: string;
      name: string;
      deadline: string;
      vaultId?: string;
      workflowMode?: WorkflowMode;
      tenders: string[];
    }
  | {
      action: "read";
      project: string;
      file: string;
      mode?: string;
      from?: string;
      to?: string;
      onlyHints?: boolean;
      query?: string;
      limit?: number;
      maxChars?: number;
      context?: number;
      cursor?: unknown;
    }
  | {
      action: "check";
      project: string;
      draft?: string;
      group?: string;
      offset?: number;
      limit?: number;
    }
  | {
      action: "requirements";
      project: string;
      subAction: string;
      items?: unknown;
      offset?: number;
      limit?: number;
    }
  | {
      action: "outline";
      project: string;
      subAction: string;
      volumes?: unknown;
      nodes?: unknown;
      upsertNodes?: unknown;
      removeNodeIds?: unknown;
      updateVolumes?: unknown;
    }
  | {
      action: "typography";
      project: string;
      subAction?: string;
      spec?: unknown;
    }
  | {
      action: "extract";
      project: string;
      tender: string;
      draft: string;
      ranges: unknown;
    }
  | {
      action: "edit";
      project: string;
      draft: string;
      ops: unknown;
    };

export async function executeProjectCommand(
  host: HostPort,
  command: ProjectCommand,
): Promise<unknown> {
  const target = path.resolve(
    command.action === "init" ? command.root : command.project,
  );
  const isReadOnly =
    command.action === "read" ||
    command.action === "check" ||
    (command.action === "requirements" && command.subAction === "list") ||
    (command.action === "outline" && command.subAction === "get") ||
    (command.action === "typography" && (command.subAction ?? "get") === "get");
  const lock = isReadOnly ? serializedProjectRead : serializedProject;
  return lock(target, () =>
    executeProjectCommandUnlocked(host, command),
  );
}

/** Owner transactions may compose ordinary edits while already holding the project queue. */
export async function executeProjectCommandUnlocked(
  host: HostPort,
  command: ProjectCommand,
): Promise<unknown> {
  if (command.action === "init") {
    const root = path.resolve(command.root);
    const tenders = command.tenders.map((item) => path.resolve(item));
    return initializeProject(host, root, {
      name: command.name,
      deadline: command.deadline,
      ...(command.vaultId !== undefined ? { vaultId: command.vaultId } : {}),
      ...(command.workflowMode !== undefined
        ? { workflowMode: command.workflowMode }
        : {}),
      tenders,
      createdAt: new Date().toISOString(),
    });
  }

  const root = await realpath(path.resolve(command.project));
  const project = await readProject(host, root);

  if (command.action === "read") {
    const requested = command.file;
    const file = await existing(
      root,
      project.drafts.includes(requested)
        ? path.relative(root, await draftPath(root, requested))
        : requested,
    );
    const bytes = await readFile(file);
    const draftName = (
      await Promise.all(
        project.drafts.map(async (name) => ({
          name,
          file: await draftPath(root, name),
        })),
      )
    ).find((item) => item.file === file)?.name;
    let pending: PendingReadMark[] = [];
    let baselineWarning: string | undefined;
    if (draftName) {
      const secret = (await host.authorizationKey?.(false)) ?? null;
      const anchor = await anchorAt(host, root, false);
      const rawLedger = await ledgerAt(root);
      const baseBytes = await readBase(
        root,
        await draftPath(root, draftName, true),
      );
      const loadedPending = await lightweightDraftPending({
        draftName,
        draftBytes: bytes,
        baseBytes,
        rawLedger,
        root,
        project,
        secret,
        anchorValue: anchor.value,
      });
      pending = loadedPending.pending;
      baselineWarning = loadedPending.baselineWarning;
    }
    const mode = (command.mode ?? "blocks") as ReadDocumentMode;
    if (!["outline", "blocks", "search"].includes(mode)) {
      throw new Error(
        "mode 必须为 outline、blocks 或 search；请改用允许值后重试。",
      );
    }
    let parsedCursor: ReadDocumentCursor | undefined;
    if (command.cursor !== undefined) {
      if (
        !command.cursor ||
        typeof command.cursor !== "object" ||
        Array.isArray(command.cursor)
      ) {
        throw new Error(
          "续读参数 cursor 必须是对象；请去掉 cursor 从头重新读取。",
        );
      }
      parsedCursor = command.cursor as ReadDocumentCursor;
    }
    try {
      const result = await readDocument(
        bytes,
        {
          mode,
          from: command.from,
          to: command.to,
          ...(command.onlyHints === undefined
            ? {}
            : { onlyHints: command.onlyHints }),
          query: command.query,
          limit: command.limit === undefined ? undefined : Number(command.limit),
          maxChars:
            command.maxChars === undefined
              ? undefined
              : Number(command.maxChars),
          context:
            command.context === undefined ? undefined : Number(command.context),
          cursor: parsedCursor,
        },
        { pending },
      );
      if (baselineWarning) {
        result.warningCount++;
        if (result.warnings.length < 20) result.warnings.push(baselineWarning);
        else result.warningsTruncated = true;
      }
      return result;
    } catch (error) {
      const text = error instanceof Error ? error.message : String(error);
      if (text === "读取长度或分页参数无效") {
        throw new Error(
          "读取长度或分页参数无效；请确保 limit 为 1–200、maxChars 为 2–50000、context 为 0–200 的整数。",
        );
      }
      if (text === "续读参数无效或文档、读取条件、待定状态已改变") {
        throw new Error(
          "续读参数无效或文档、读取条件、待定状态已改变；请去掉 cursor 并用相同读取条件从头重新读取。",
        );
      }
      throw error;
    }
  }

  if (command.action === "check") {
    const group = command.group;
    if (group && !(CHECK_CODES as readonly string[]).includes(group)) {
      throw new Error(
        `检查分组不支持（${group}）；允许值：${CHECK_CODES.join("、")}，或省略 group 查看全部分组。`,
      );
    }
    const offset = Number(command.offset ?? 0);
    const limit = Number(command.limit ?? 50);
    if (
      !Number.isSafeInteger(offset) ||
      offset < 0 ||
      !Number.isSafeInteger(limit) ||
      limit < 1 ||
      limit > 200
    ) {
      throw new Error(
        "检查分页参数无效；请传 offset >= 0 且 limit 为 1–200 的整数。",
      );
    }
    const snapshot = await readProjectSnapshot(host, root);
    const name =
      command.draft !== undefined ? volume(command.draft) : undefined;
    if (name && !project.drafts.includes(name)) {
      throw new Error(
        `分册不存在（${name}）；可用分册：${project.drafts.join("、") || "暂无（请先用 extract 创建）"}。`,
      );
    }
    const volumes = snapshot.reports
      .filter((item) => !name || item.draft === name)
      .map((item) => pageReport(item, group, offset, limit));
    const summary = {
      ready: snapshot.ready,
      complete: snapshot.complete,
      projectCounts: snapshot.counts,
      blockingCounts: snapshot.blockingCounts,
      revision: snapshot.revision,
    };
    if (name) return { ...volumes[0], ...summary };
    return volumes.length === 0 &&
      (snapshot.counts.C12 > 0 ||
        snapshot.counts.C14 > 0 ||
        snapshot.counts.C15 > 0 ||
        snapshot.counts.C17 > 0)
      ? {
          ...summary,
          counts: snapshot.counts,
          volumes,
          requirements: snapshot.requirementResults,
          ...(snapshot.outlineResults.length > 0
            ? { outline: snapshot.outlineResults }
            : {}),
        }
      : { ...summary, counts: snapshot.counts, volumes };
  }

  if (command.action === "requirements") {
    const subAction = command.subAction;
    if (subAction !== "save" && subAction !== "patch" && subAction !== "list") {
      throw new Error(
        "requirements action 必须为 save、patch 或 list；人工覆盖标记仅限工作台操作。",
      );
    }
    if (subAction === "list") {
      if (command.items !== undefined) {
        throw new Error("requirements list 不接受 items 参数");
      }
      const offset = Number(command.offset ?? 0);
      const limit = Number(command.limit ?? 50);
      if (
        !Number.isSafeInteger(offset) ||
        offset < 0 ||
        !Number.isSafeInteger(limit) ||
        limit < 1 ||
        limit > 200
      ) {
        throw new Error(
          "requirements 分页参数无效；请传 offset >= 0 且 limit 为 1–200 的整数。",
        );
      }
      const state = await readRequirementsState(root);
      if (state.kind === "missing") {
        return {
          kind: "missing",
          total: 0,
          offset,
          limit,
          items: [],
          truncated: false,
          nextOffset: null,
        };
      }
      if (state.kind === "error") {
        return {
          kind: "error",
          reason: state.reason,
          action:
            "requirements.json 损坏或无法读取；请用 requirements save 写入合法清单。",
          total: 0,
          offset,
          limit,
          items: [],
          truncated: false,
          nextOffset: null,
        };
      }
      return {
        kind: "value",
        ...paginateRequirements(state.items, offset, limit),
      };
    }
    if (command.offset !== undefined || command.limit !== undefined) {
      throw new Error(`requirements ${subAction} 不接受 offset 或 limit 参数`);
    }
    if (command.items === undefined) {
      throw new Error("缺少 items；请提供要求条目数组进行保存。");
    }
    const parsedItems = command.items;
    if (subAction === "patch") {
      const state = await readRequirementsState(root);
      if (state.kind === "missing") {
        throw new Error(
          JSON.stringify({
            patched: false,
            reason:
              'requirements.json 尚不存在；请先用 action="save" 保存初始要求清单。',
          }),
        );
      }
      if (state.kind === "error") {
        throw new Error(
          JSON.stringify({
            patched: false,
            reason: `requirements.json 损坏或无法读取：${state.reason}；请先用 action="save" 重建。`,
          }),
        );
      }
      const patched = patchRequirements(state.items, parsedItems);
      if (patched.errors.length > 0) {
        throw new Error(
          JSON.stringify({
            patched: false,
            reason: `要求清单增量更新校验失败（${patched.errors.length} 项错误），整批未写入`,
            errors: patched.errors,
          }),
        );
      }
      await writeRequirementsFile(host, root, project, patched.items);
      return {
        patched: true,
        format: "seal-requirements-1",
        updatedCount: patched.updatedCount,
        total: patched.items.length,
        mustRespondCount: patched.items.filter((item) => item.mustRespond)
          .length,
      };
    }
    const secret = (await host.authorizationKey?.(false)) ?? null;
    const anchor = await anchorAt(host, root, false);
    const ledger = await resolveLedger(
      await ledgerAt(root),
      root,
      secret,
      anchor.value,
    );
    const sources = await registeredTenderSources(root, project, ledger);
    const validated = await validateRequirementsBatch(parsedItems, sources);
    if (validated.errors.length > 0) {
      throw new Error(
        JSON.stringify({
          saved: false,
          reason: `要求清单校验失败（${validated.errors.length} 项错误），整批未写入`,
          errors: validated.errors,
        }),
      );
    }
    await writeRequirementsFile(host, root, project, validated.items);
    return {
      saved: true,
      format: "seal-requirements-1",
      count: validated.items.length,
      mustRespondCount: validated.items.filter((item) => item.mustRespond)
        .length,
    };
  }

  if (command.action === "outline") {
    const subAction = command.subAction;
    if (subAction !== "get" && subAction !== "save" && subAction !== "patch") {
      throw new Error(
        "outline action 必须为 get、save 或 patch；确认大纲仅限工作台人工操作。",
      );
    }
    const loadViewContext = async () => {
      const secret = (await host.authorizationKey?.(false)) ?? null;
      const anchor = await anchorAt(host, root, false);
      const ledger = await resolveLedger(
        await ledgerAt(root),
        root,
        secret,
        anchor.value,
      );
      const requirements = await readRequirementsState(root);
      const loaded = await loadFactContext(host, root, project, [], false);
      const materials = await listProjectMaterials(root);
      return { secret, ledger, requirements, loaded, materials };
    };

    if (subAction === "get") {
      for (const [present, flagName] of [
        [command.volumes !== undefined, "--volumes"],
        [command.nodes !== undefined, "--nodes"],
        [command.upsertNodes !== undefined, "--upsert-nodes"],
        [command.removeNodeIds !== undefined, "--remove-node-ids"],
        [command.updateVolumes !== undefined, "--update-volumes"],
      ] as const) {
        if (present) {
          throw new Error(`outline get 为只读，不接受 ${flagName}`);
        }
      }
      const outlineState = await readOutlineState(root);
      const { secret, ledger, requirements, loaded, materials } =
        await loadViewContext();
      const confirmation = await evaluateOutlineConfirmation({
        outlineState,
        confirmation: ledger.outlineConfirmation,
        root,
        secret,
        context: {
          vaultId: project.vaultId,
          deadline: project.deadline,
          mandatoryKbDigest: loaded.mandatoryKbDigest,
        },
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
      const boundKbIds = new Set<string>();
      if (outlineState.kind === "value") {
        for (const node of outlineState.outline.nodes) {
          if (!node.included) continue;
          for (const binding of node.evidence ?? []) {
            if (binding.source === "kb") boundKbIds.add(binding.ref);
          }
        }
      }
      const mandatoryKb = loaded.mandatoryKbEntries.map((item) => ({
        id: item.id,
        kind: item.kind,
        title: item.title,
        reuseMode: item.policy.reuseMode,
        ...(item.policy.applyWhen ? { applyWhen: item.policy.applyWhen } : {}),
        eligible: item.eligible,
        ...(item.ineligibleReason
          ? { ineligibleReason: item.ineligibleReason }
          : {}),
        excluded: kbExclusions.validIds.has(item.id),
        bound: boundKbIds.has(item.id),
      }));
      const view = buildOutlineView({
        outlineState,
        confirmationStatus: confirmation.status,
        confirmedAt: confirmation.valid
          ? (ledger.outlineConfirmation?.confirmedAt ?? null)
          : null,
        requirements,
        kbRecords: loaded.kbRecords,
        materials,
      });
      return {
        kind: outlineState.kind,
        ...(outlineState.kind === "error"
          ? { reason: outlineState.reason }
          : {}),
        ...(outlineState.kind === "value"
          ? { outline: outlineState.outline }
          : {}),
        confirmationStatus: confirmation.status,
        valid: confirmation.valid,
        summary: view.summary,
        uncoveredRequirementList: view.uncoveredRequirementList,
        materials,
        mandatoryKb,
      };
    }

    if (subAction === "save") {
      for (const [present, flagName] of [
        [command.upsertNodes !== undefined, "--upsert-nodes"],
        [command.removeNodeIds !== undefined, "--remove-node-ids"],
        [command.updateVolumes !== undefined, "--update-volumes"],
      ] as const) {
        if (present) {
          throw new Error(
            `outline save 不接受 ${flagName}；增量更新请改用 action=patch`,
          );
        }
      }
      if (command.volumes === undefined) throw new Error("缺少 --volumes");
      if (command.nodes === undefined) throw new Error("缺少 --nodes");
      const candidate = {
        format: "seal-outline-1",
        volumes: command.volumes,
        nodes: command.nodes,
        updatedAt: new Date().toISOString(),
        updatedBy: "agent",
      };
      const validated = validateOutlineInput(candidate);
      if (!validated.outline) {
        throw new Error(
          JSON.stringify({
            saved: false,
            reason: `编制大纲校验失败（${validated.errors.length} 项错误），未写入`,
            errors: validated.errors,
          }),
        );
      }
      await writeOutlineFile(host, root, project, validated.outline);
      const { requirements, loaded, materials } = await loadViewContext();
      const view = buildOutlineView({
        outlineState: { kind: "value", outline: validated.outline },
        confirmationStatus: "unconfirmed",
        requirements,
        kbRecords: loaded.kbRecords,
        materials,
      });
      return {
        saved: true,
        format: "seal-outline-1",
        digest: canonicalOutlineDigest(validated.outline),
        summary: view.summary,
      };
    }

    for (const [present, flagName] of [
      [command.volumes !== undefined, "--volumes"],
      [command.nodes !== undefined, "--nodes"],
    ] as const) {
      if (present) {
        throw new Error(
          `outline patch 不接受 ${flagName}；全量保存请改用 action=save`,
        );
      }
    }
    const outlineState = await readOutlineState(root);
    if (outlineState.kind === "missing") {
      throw new Error(
        JSON.stringify({
          patched: false,
          reason:
            'outline.json 尚不存在；请先用 action="save" 保存初始编制大纲。',
        }),
      );
    }
    if (outlineState.kind === "error") {
      throw new Error(
        JSON.stringify({
          patched: false,
          reason: `outline.json 损坏或无法读取：${outlineState.reason}；请先用 action="save" 重建。`,
        }),
      );
    }
    if (
      command.upsertNodes === undefined &&
      command.removeNodeIds === undefined &&
      command.updateVolumes === undefined
    ) {
      throw new Error(
        "outline patch 至少需提供 --upsert-nodes、--remove-node-ids 或 --update-volumes 之一",
      );
    }
    const nextOutline = patchOutline(outlineState.outline, {
      ...(command.upsertNodes !== undefined
        ? { upsertNodes: command.upsertNodes as OutlineDocument["nodes"] }
        : {}),
      ...(command.removeNodeIds !== undefined
        ? { removeNodeIds: command.removeNodeIds as string[] }
        : {}),
      ...(command.updateVolumes !== undefined
        ? { updateVolumes: command.updateVolumes as OutlineDocument["volumes"] }
        : {}),
      updatedAt: new Date().toISOString(),
      updatedBy: "agent",
    });
    await writeOutlineFile(host, root, project, nextOutline);
    const { requirements, loaded, materials } = await loadViewContext();
    const view = buildOutlineView({
      outlineState: { kind: "value", outline: nextOutline },
      confirmationStatus: "unconfirmed",
      requirements,
      kbRecords: loaded.kbRecords,
      materials,
    });
    return {
      patched: true,
      format: "seal-outline-1",
      digest: canonicalOutlineDigest(nextOutline),
      summary: view.summary,
    };
  }

  if (command.action === "typography") {
    const subAction = command.subAction ?? "get";
    if (subAction !== "get" && subAction !== "save" && subAction !== "clear") {
      throw new Error("typography 的 action 必须为 get、save 或 clear");
    }
    if (subAction === "get") {
      if (command.spec !== undefined) {
        throw new Error("typography get 不接受 --spec 参数");
      }
      const state = await readTypographyState(root);
      if (state.kind === "missing") return { kind: "missing" };
      if (state.kind === "error") {
        return {
          kind: "error",
          reason: state.reason,
          action:
            'typography.json 损坏或格式无效；请用 seal_typography(action="save" | "clear") 修复或清除。',
        };
      }
      return {
        kind: "value",
        digest: state.digest,
        spec: state.spec,
      };
    }
    if (subAction === "clear") {
      if (command.spec !== undefined) {
        throw new Error("typography clear 不接受 --spec 参数");
      }
      return await clearTypographyFile(host, root, project);
    }
    if (command.spec === undefined) {
      throw new Error("缺少 --spec；请提供排版规范 JSON 对象进行保存。");
    }
    const saved = await writeTypographyFile(host, root, project, command.spec);
    return {
      saved: true,
      format: TYPOGRAPHY_FORMAT,
      digest: saved.digest,
      spec: saved.spec,
    };
  }

  if (command.action === "extract" || command.action === "edit") {
    const name = volume(command.draft);
    const draft = await draftPath(root, name),
      base = await draftPath(root, name, true);
    if (command.action === "extract") {
      for (const file of [base, draft]) {
        try {
          await lstat(file);
          throw new Error(
            `分册已存在（${name}）；请改用新分册名或直接用 read/edit 操作该分册。`,
          );
        } catch (error) {
          if ((error as NodeJS.ErrnoException).code !== "ENOENT") throw error;
        }
      }
      const source = await existing(root, command.tender);
      if (
        !project.tenders.some(
          (item) => path.resolve(root, item.copy) === source,
        )
      ) {
        throw new Error(
          `请选择项目登记的招标文件副本；可用值：${project.tenders.map((item) => item.copy).join("、") || "无"}。`,
        );
      }
      const ranges = command.ranges as ExtractionRange[];
      if (!Array.isArray(ranges)) throw new Error("ranges 必须是列表");
      const key = await ledgerKey(host),
        anchor = await anchorAt(host, root, true);
      const ledger = await resolveLedger(
        await ledgerAt(root),
        root,
        key,
        anchor.value,
      );
      const sourceBytes = await readFile(source);
      const relativeSource = path.relative(root, source);
      if (
        !ledger.tenders?.[relativeSource] ||
        ledger.tenders[relativeSource] !== nativeSha256Hex(sourceBytes)
      ) {
        throw new Error("招标副本与已封印摘要不一致或摘要缺失");
      }
      const result = await prepareExtractedDraft(
        project,
        ledger,
        name,
        sourceBytes,
        ranges,
        host,
      );
      await sealLedger(ledger, root, key);
      await persistExtractedDraft(host, {
        basePath: base,
        draftPath: draft,
        projectPath: path.join(root, "seal-project.json"),
        ledgerPath: path.join(root, "ledger.json"),
        anchorPath: anchor.path,
        base: result.base,
        draft: result.draft,
        project,
        ledger,
      });
      return {
        draft: name,
        hints: result.hints,
        removedMarkers: result.removedMarkers,
        renamedMarkers: result.renamedMarkers,
      };
    }

    const actualDraft = await existing(root, path.relative(root, draft));
    if (actualDraft !== draft || (await lstat(draft)).isSymbolicLink()) {
      throw new Error("分册路径不是项目内的普通文件");
    }
    const operations = command.ops as InputAgentEdit[];
    if (!Array.isArray(operations)) throw new Error("ops 必须是列表");
    const old = await readFile(actualDraft),
      key = await ledgerKey(host),
      anchor = await anchorAt(host, root, true);
    const ledger = await resolveLedger(
      await ledgerAt(root),
      root,
      key,
      anchor.value,
    );
    if (ledger.drafts[name] !== nativeSha256Hex(old) && !ledger.integrityIncident) {
      const untrusted = JSON.stringify({
        draft: name,
        expected: ledger.drafts[name] ?? null,
        actual: nativeSha256Hex(old),
      });
      ledger.integrityIncident = {
        reason: "草稿在 Seal 之外发生变化",
        untrusted,
        untrustedHash: nativeSha256Hex(untrusted),
        recoveryNeeded: false,
      };
    }
    const loadedFacts = await loadFactContext(
      host,
      root,
      project,
      factValues(operations),
      false,
    );
    const {
      resolvedOperations,
      originIndexByResolved,
      facts,
      images,
      markdownImages,
      kbCopies,
      resolutionErrors,
    } = await resolveOperations(host, root, project, operations, loadedFacts);
    const typographyState = await readTypographyState(root);
    if (typographyState.kind === "error") {
      throw new Error(
        `项目排版规范 typography.json 损坏或格式无效：${typographyState.reason}；请先用 seal_typography(action="save" | "clear") 修复后再编辑草稿。`,
      );
    }
    const typography =
      typographyState.kind === "value" ? typographyState.spec : undefined;
    const baseBytes = await readBase(root, base);
    let result: Awaited<ReturnType<typeof editBidDraft>>;
    const diagnosticLedger = structuredClone(ledger);
    try {
      if (resolutionErrors.size > 0) {
        const firstReason = resolutionErrors.values().next().value!;
        throw new Error(firstReason);
      }
      result = await editBidDraft({
        name,
        old,
        base: baseBytes,
        host,
        ledger,
        operations: resolvedOperations,
        images,
        markdownImages,
        kbCopies,
        facts,
        ...(typography ? { typography } : {}),
      });
    } catch (error) {
      const rawReason = error instanceof Error ? error.message : String(error);
      const reason = rawReason.replace(/^操作 (\d+)：/, (_m, num) => {
        const callerIdx = originIndexByResolved[Number(num) - 1];
        return callerIdx === undefined ? _m : `操作 ${callerIdx + 1}：`;
      });
      const rawDiagnostic = await diagnoseEditFailure({
        name,
        old,
        base: baseBytes,
        host,
        ledger: diagnosticLedger,
        operations: resolvedOperations,
        images,
        markdownImages,
        kbCopies,
        facts,
        resolutionErrors,
        reason,
        ...(typography ? { typography } : {}),
      });
      const diagnosticByCaller = new Map<number, (typeof rawDiagnostic.results)[number]>();
      for (const item of rawDiagnostic.results) {
        const callerIdx = originIndexByResolved[item.index] ?? item.index;
        const prev = diagnosticByCaller.get(callerIdx);
        if (!prev || (prev.status !== "rejected" && item.status === "rejected")) {
          diagnosticByCaller.set(callerIdx, {
            ...item,
            index: callerIdx,
            op: operations[callerIdx]?.op ?? item.op,
          });
        }
      }
      const collapsedDiagResults = operations.map((op, callerIdx) => {
        const item = diagnosticByCaller.get(callerIdx);
        if (item) return item;
        return {
          index: callerIdx,
          op: op?.op,
          status: "rolled_back" as const,
          suggestion: "整批未写入；请修正被拒绝的操作后重新提交。",
        };
      });
      throw new Error(
        JSON.stringify({
          ...rawDiagnostic,
          results: collapsedDiagResults,
        }),
      );
    }
    await sealLedger(result.ledger, root, key);
    await persistEditedDraft(
      host,
      actualDraft,
      path.join(root, "ledger.json"),
      anchor.path,
      result.output,
      result.ledger,
    );
    const groupedViews = operations.map(
      () => [] as Array<{ address: string; kind: string; text: string }>,
    );
    for (const [resolvedIdx, item] of result.results.entries()) {
      const callerIdx = originIndexByResolved[resolvedIdx] ?? resolvedIdx;
      groupedViews[callerIdx].push(...item.views);
    }
    const collapsedResults = operations.map((op, callerIdx) => ({
      op: op.op,
      status: "applied" as const,
      views: groupedViews[callerIdx],
    }));
    return {
      draft: name,
      operations: collapsedResults.length,
      results: collapsedResults,
      pending: result.pending.map(
        ({ originalHighlights: _originalHighlights, ...item }) => item,
      ),
    };
  }

  throw new Error(
    "支持的 project 命令：init、read、extract、edit、check、requirements、outline、typography",
  );
}
