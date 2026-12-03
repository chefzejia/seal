import { sha256Hex } from "../docx/zip.js";
import { isCurrentAuthorization, signAuthorization } from "./authorization.js";
import { assertValidOutline, isPlainObject, KB_ID_RE } from "./outline-schema.js";
import type {
  KbExclusionEvaluation,
  MandatoryKbPolicyItem,
  OutlineConfirmation,
  OutlineConfirmationEvaluation,
  OutlineDocument,
  OutlineState,
} from "./outline-types.js";
import type { BidLedger, KbExclusionRecord } from "./project.js";

function canonicalNormalize(value: unknown): unknown {
  if (Array.isArray(value)) return value.map(canonicalNormalize);
  if (value && typeof value === "object") {
    return Object.fromEntries(
      Object.entries(value)
        .filter(([, child]) => child !== undefined)
        .sort(([a], [b]) => a.localeCompare(b))
        .map(([key, child]) => [key, canonicalNormalize(child)]),
    );
  }
  return value;
}

/** Canonical SHA256 digest of outline structure and content, ignoring updatedAt/updatedBy. */
export function canonicalOutlineDigest(
  outline: Pick<OutlineDocument, "volumes" | "nodes"> &
    Partial<Pick<OutlineDocument, "updatedAt" | "updatedBy">>,
): string {
  return sha256Hex(
    JSON.stringify(
      canonicalNormalize({ volumes: outline.volumes, nodes: outline.nodes }),
    ),
  );
}

/** Canonical SHA256 digest of KB entries carrying inclusion='always' or reuseMode='verbatim'; empty string when none. */
export function computeMandatoryKbDigest(
  entries: ReadonlyArray<
    Pick<MandatoryKbPolicyItem, "id" | "kind" | "policy" | "entryDigest">
  >,
): string {
  const relevant = entries
    .filter(
      (entry) =>
        entry.policy.inclusion === "always" ||
        entry.policy.reuseMode === "verbatim",
    )
    .map((entry) => ({
      id: entry.id,
      kind: entry.kind,
      inclusion: entry.policy.inclusion,
      reuseMode: entry.policy.reuseMode,
      ...(entry.policy.applyWhen ? { applyWhen: entry.policy.applyWhen } : {}),
      entryDigest: entry.entryDigest,
    }))
    .sort((a, b) => a.kind.localeCompare(b.kind) || a.id.localeCompare(b.id));
  if (relevant.length === 0) return "";
  return sha256Hex(JSON.stringify(relevant));
}

export function outlineConfirmationFingerprint(
  digest: string,
  context: { vaultId: string | null; deadline: string; mandatoryKbDigest?: string },
): string {
  return sha256Hex(
    JSON.stringify([
      digest,
      context.vaultId,
      context.deadline,
      ...(context.mandatoryKbDigest ? [context.mandatoryKbDigest] : []),
    ]),
  );
}

/** Sign human confirmation for the current outline blueprint and store it in the ledger. */
export async function confirmOutline(
  ledger: BidLedger,
  outline: OutlineDocument,
  context: {
    root: string;
    vaultId: string | null;
    deadline: string;
    mandatoryKbDigest?: string;
  },
  secret: Uint8Array,
  confirmedAt: string,
): Promise<OutlineConfirmation> {
  const validated = assertValidOutline(outline);
  const digest = canonicalOutlineDigest(validated);
  const fingerprint = outlineConfirmationFingerprint(digest, {
    vaultId: context.vaultId,
    deadline: context.deadline,
    mandatoryKbDigest: context.mandatoryKbDigest,
  });
  const authorization = await signAuthorization(secret, {
    kind: "outline_confirm",
    project: context.root,
    item: "outline",
    fingerprint,
  });
  const confirmation: OutlineConfirmation = {
    digest,
    confirmedAt,
    vaultId: context.vaultId,
    deadline: context.deadline,
    ...(context.mandatoryKbDigest
      ? { mandatoryKbDigest: context.mandatoryKbDigest }
      : {}),
    authorization,
  };
  ledger.outlineConfirmation = confirmation;
  return confirmation;
}

/** Verify outline confirmation signature and freshness against outline, vaultId, deadline, and mandatory KB policies. */
export async function evaluateOutlineConfirmation(input: {
  outlineState: OutlineState;
  confirmation: unknown;
  root: string;
  secret: Uint8Array | null;
  context: { vaultId: string | null; deadline: string; mandatoryKbDigest?: string };
}): Promise<OutlineConfirmationEvaluation> {
  const { outlineState, confirmation, root, secret, context } = input;
  const hasConfirmation = confirmation !== undefined && confirmation !== null;
  let signatureValid = false;
  let confirmedDigest: string | undefined;
  let confirmedVaultId: string | null | undefined;
  let confirmedDeadline: string | undefined;
  let confirmedMandatoryKbDigest: string | undefined;

  if (hasConfirmation) {
    if (isPlainObject(confirmation)) {
      const digest = confirmation.digest;
      const confirmedAt = confirmation.confirmedAt;
      const vaultId = confirmation.vaultId;
      const deadline = confirmation.deadline;
      const mandatoryKbDigest = confirmation.mandatoryKbDigest;
      const validOptionalKbDigest =
        mandatoryKbDigest === undefined ||
        (typeof mandatoryKbDigest === "string" && mandatoryKbDigest.length > 0);
      if (
        typeof digest === "string" &&
        digest.length > 0 &&
        typeof confirmedAt === "string" &&
        confirmedAt.length > 0 &&
        (vaultId === null || typeof vaultId === "string") &&
        typeof deadline === "string" &&
        deadline.length > 0 &&
        validOptionalKbDigest &&
        !!secret
      ) {
        const expectedFingerprint = outlineConfirmationFingerprint(digest, {
          vaultId,
          deadline,
          mandatoryKbDigest: mandatoryKbDigest as string | undefined,
        });
        signatureValid = await isCurrentAuthorization(
          secret,
          confirmation.authorization,
          {
            kind: "outline_confirm",
            project: root,
            item: "outline",
            fingerprint: expectedFingerprint,
          },
        );
        if (signatureValid) {
          confirmedDigest = digest;
          confirmedVaultId = vaultId;
          confirmedDeadline = deadline;
          confirmedMandatoryKbDigest = mandatoryKbDigest as string | undefined;
        }
      }
    }
    if (!signatureValid) {
      return {
        status: "invalid_signature",
        valid: false,
        invalidAuthorization: {
          item: "outline",
          reason: "大纲确认授权签名无效",
        },
      };
    }
  }

  if (outlineState.kind === "missing") {
    return { status: "missing", valid: false };
  }
  if (outlineState.kind === "error") {
    return { status: "unconfirmed", valid: false };
  }

  const currentDigest = canonicalOutlineDigest(outlineState.outline);
  if (!hasConfirmation) {
    return { status: "unconfirmed", valid: false, digest: currentDigest };
  }

  if (
    confirmedDigest === currentDigest &&
    confirmedVaultId === context.vaultId &&
    confirmedDeadline === context.deadline &&
    (confirmedMandatoryKbDigest ?? "") === (context.mandatoryKbDigest ?? "")
  ) {
    return {
      status: "confirmed",
      valid: true,
      digest: currentDigest,
      confirmedDigest,
    };
  }

  return {
    status: "stale",
    valid: false,
    digest: currentDigest,
    ...(confirmedDigest ? { confirmedDigest } : {}),
  };
}

export function kbExclusionFingerprint(input: {
  kbId: string;
  kind: "record" | "material";
  reason: string;
  entryDigest: string;
  vaultId: string | null;
  deadline: string;
}): string {
  return sha256Hex(
    JSON.stringify([
      input.kbId,
      input.kind,
      input.reason,
      input.entryDigest,
      input.vaultId,
      input.deadline,
    ]),
  );
}

/** Sign a per-project human exclusion for a mandatory KB entry and store it in the ledger. */
export async function excludeMandatoryKbEntry(
  ledger: BidLedger,
  entry: {
    kbId: string;
    kind: "record" | "material";
    reason: string;
    entryDigest: string;
  },
  context: { root: string; vaultId: string | null; deadline: string },
  secret: Uint8Array,
  excludedAt: string,
): Promise<KbExclusionRecord> {
  if (!KB_ID_RE.test(entry.kbId)) {
    throw new Error("排除的知识库条目 ID 无效");
  }
  if (entry.kind !== "record" && entry.kind !== "material") {
    throw new Error("只能排除知识库证据记录或写作素材");
  }
  const reason = entry.reason.trim();
  if (!reason) throw new Error("必须填写不适用该项的原因说明");
  if (reason.length > 300) throw new Error("排除原因说明不能超过 300 字");
  if (!entry.entryDigest.trim()) throw new Error("缺少知识库条目摘要");
  if (!excludedAt.trim()) throw new Error("缺少排除时间");

  const authorization = await signAuthorization(secret, {
    kind: "kb_exclude",
    project: context.root,
    item: entry.kbId,
    fingerprint: kbExclusionFingerprint({
      kbId: entry.kbId,
      kind: entry.kind,
      reason,
      entryDigest: entry.entryDigest,
      vaultId: context.vaultId,
      deadline: context.deadline,
    }),
  });
  const record: KbExclusionRecord = {
    kbId: entry.kbId,
    kind: entry.kind,
    reason,
    excludedAt,
    entryDigest: entry.entryDigest,
    vaultId: context.vaultId,
    deadline: context.deadline,
    authorization,
  };
  const next = (ledger.kbExclusions ?? []).filter(
    (item) => item.kbId !== entry.kbId,
  );
  next.push(record);
  ledger.kbExclusions = next;
  return record;
}

/** Remove a per-project exclusion for a mandatory KB entry. */
export function restoreMandatoryKbEntry(
  ledger: BidLedger,
  kbId: string,
): boolean {
  const before = ledger.kbExclusions?.length ?? 0;
  if (!before) return false;
  const next = ledger.kbExclusions!.filter((item) => item.kbId !== kbId);
  if (next.length === before) return false;
  if (next.length === 0) delete ledger.kbExclusions;
  else ledger.kbExclusions = next;
  return true;
}

/** Verify HMAC signatures and current freshness of per-project mandatory-KB exclusions. */
export async function evaluateKbExclusions(input: {
  exclusions: unknown;
  root: string;
  secret: Uint8Array | null;
  context: { vaultId: string | null; deadline: string };
  currentEntryDigests?: ReadonlyMap<string, string>;
}): Promise<KbExclusionEvaluation> {
  const validIds = new Set<string>();
  const staleIds = new Set<string>();
  const invalidAuthorizations: Array<{ item: string; reason: string }> = [];
  const validRecords = new Map<string, KbExclusionRecord>();
  const { exclusions, root, secret, context, currentEntryDigests } = input;
  if (exclusions === undefined) {
    return { validIds, staleIds, invalidAuthorizations, validRecords };
  }
  if (!Array.isArray(exclusions)) {
    invalidAuthorizations.push({
      item: "kb_exclude",
      reason: "知识库排除授权列表格式无效",
    });
    return { validIds, staleIds, invalidAuthorizations, validRecords };
  }
  const seenIds = new Set<string>();
  for (const raw of exclusions) {
    if (!isPlainObject(raw)) {
      invalidAuthorizations.push({
        item: "kb_exclude",
        reason: "知识库排除授权记录格式无效",
      });
      continue;
    }
    const kbId = typeof raw.kbId === "string" ? raw.kbId : "";
    const kind = raw.kind;
    const reason = typeof raw.reason === "string" ? raw.reason : "";
    const excludedAt = typeof raw.excludedAt === "string" ? raw.excludedAt : "";
    const entryDigest =
      typeof raw.entryDigest === "string" ? raw.entryDigest : "";
    const vaultId = raw.vaultId;
    const deadline = typeof raw.deadline === "string" ? raw.deadline : "";
    if (
      !kbId ||
      !KB_ID_RE.test(kbId) ||
      (kind !== "record" && kind !== "material") ||
      !reason.trim() ||
      !excludedAt.trim() ||
      !entryDigest.trim() ||
      (vaultId !== null && typeof vaultId !== "string") ||
      !deadline.trim() ||
      seenIds.has(kbId)
    ) {
      invalidAuthorizations.push({
        item: kbId || "kb_exclude",
        reason: seenIds.has(kbId)
          ? `重复的知识库排除授权记录：${kbId}`
          : "知识库排除授权记录字段无效",
      });
      continue;
    }
    seenIds.add(kbId);
    const sigValid =
      !!secret &&
      (await isCurrentAuthorization(secret, raw.authorization, {
        kind: "kb_exclude",
        project: root,
        item: kbId,
        fingerprint: kbExclusionFingerprint({
          kbId,
          kind,
          reason,
          entryDigest,
          vaultId,
          deadline,
        }),
      }));
    if (!sigValid) {
      invalidAuthorizations.push({
        item: kbId,
        reason: `知识库条目「${kbId}」排除授权签名无效`,
      });
      continue;
    }
    const currentDigest = currentEntryDigests?.get(kbId);
    const isFresh =
      vaultId === context.vaultId &&
      deadline === context.deadline &&
      (currentDigest === undefined || currentDigest === entryDigest);
    if (!isFresh) {
      staleIds.add(kbId);
      continue;
    }
    validIds.add(kbId);
    validRecords.set(kbId, raw as unknown as KbExclusionRecord);
  }
  return { validIds, staleIds, invalidAuthorizations, validRecords };
}
