import type { HostPort } from "../core/host.js";
import { editBidDraft, type AgentEdit, type ResolvedKbCopy } from "../core/bid/edit.js";
import type { FactResolution } from "../core/bid/facts.js";
import type { BidLedger } from "../core/bid/project.js";
import { resolveAddress } from "../core/docx/addresses.js";
import { bodyHintBlocks } from "../core/docx/document-view.js";
import { validatePackageImages } from "../core/docx/package-images.js";
import { validatePackageStructure } from "../core/docx/package-structure.js";
import type { TypographySpec } from "../core/docx/typography.js";
import { editableText } from "../core/docx/visible-surgery.js";

export function safeTruncateText(value: string, maxChars = 600): string {
  if (value.length <= maxChars) return value;
  let end = maxChars;
  if (/[\uD800-\uDBFF]/.test(value[end - 1] ?? "")) end--;
  return `${value.slice(0, end)}…`;
}

export async function diagnoseEditFailure(input: {
  name: string;
  old: Uint8Array;
  base: Uint8Array;
  host: HostPort;
  ledger: BidLedger;
  operations: AgentEdit[];
  images: Map<AgentEdit, Uint8Array>;
  markdownImages: Map<AgentEdit, Uint8Array[]>;
  kbCopies?: ReadonlyMap<AgentEdit, ResolvedKbCopy>;
  facts: ReadonlyMap<AgentEdit, FactResolution>;
  resolutionErrors?: ReadonlyMap<number, string>;
  reason: string;
  typography?: TypographySpec;
}) {
  const {
    name,
    old,
    base,
    host,
    ledger,
    operations,
    images,
    markdownImages,
    kbCopies,
    facts,
    resolutionErrors,
    reason,
    typography,
  } = input;
  let prevalidatedOldParts: ReadonlyMap<string, Uint8Array> | undefined;
  try {
    prevalidatedOldParts = await validatePackageStructure(old);
  } catch {
    prevalidatedOldParts = undefined;
  }
  let assumePrevalidatedImagesValid = false;
  if (prevalidatedOldParts && operations.length > 1) {
    try {
      const oldImageIssues = await validatePackageImages(prevalidatedOldParts, host);
      assumePrevalidatedImagesValid = oldImageIssues.length === 0;
    } catch {
      assumePrevalidatedImagesValid = false;
    }
  }
  let cachedXml: string | null | undefined;
  let cachedHintBlocks: ReturnType<typeof bodyHintBlocks> | undefined;
  const readCurrentBlock = async (at: string | undefined) => {
    if (!at) return undefined;
    try {
      if (cachedXml === undefined) {
        try {
          cachedXml = prevalidatedOldParts
            ? new TextDecoder("utf-8", { fatal: true }).decode(
                prevalidatedOldParts.get("word/document.xml")!,
              )
            : null;
        } catch {
          cachedXml = null;
        }
      }
      if (!cachedXml) return undefined;
      cachedHintBlocks ??= bodyHintBlocks(cachedXml);
      const block = cachedHintBlocks.get(at);
      if (block) {
        return {
          address: at,
          text: safeTruncateText(block.text, 600),
          hints: block.hints.slice(0, 30).map((hint, blank) => ({
            blank,
            kind: hint.kind,
            text: safeTruncateText(hint.text, 120),
          })),
        };
      }
      const resolved = resolveAddress(cachedXml, at);
      return {
        address: at,
        text: safeTruncateText(editableText(resolved.xml), 600),
        hints: [],
      };
    } catch {
      return undefined;
    }
  };
  const operationAddress = (
    operation: AgentEdit | undefined,
  ): string | undefined => {
    if (!operation || typeof operation !== "object") return undefined;
    if ("at" in operation && typeof operation.at === "string")
      return operation.at;
    if (
      operation.op === "dismiss_hints" &&
      "targets" in operation &&
      Array.isArray(operation.targets) &&
      operation.targets.length === 1 &&
      typeof operation.targets[0]?.at === "string"
    ) {
      return operation.targets[0].at;
    }
    return undefined;
  };

  const results: Array<{
    index: number;
    op: unknown;
    at?: string;
    status: "rolled_back" | "rejected";
    suggestion: string;
    currentBlock?: {
      address: string;
      text: string;
      hints: Array<{ blank: number; kind: string; text: string }>;
    };
  }> = [];

  if (operations.length === 1) {
    const operation = operations[0];
    const at = operationAddress(operation);
    const currentBlock = await readCurrentBlock(at);
    results.push({
      index: 0,
      op: operation?.op,
      ...(at !== undefined ? { at } : {}),
      status: "rejected",
      suggestion: `${reason}；建议重新读取目标并核对操作参数。`,
      ...(currentBlock ? { currentBlock } : {}),
    });
    return { committed: false, reason, results };
  }

  for (const [index, operation] of operations.entries()) {
    const at = operationAddress(operation);
    const resolutionError = resolutionErrors?.get(index);
    if (resolutionError !== undefined) {
      const currentBlock = await readCurrentBlock(at);
      results.push({
        index,
        op: operation?.op,
        ...(at !== undefined ? { at } : {}),
        status: "rejected",
        suggestion: `${resolutionError}；建议重新读取目标并核对操作参数。`,
        ...(currentBlock ? { currentBlock } : {}),
      });
      continue;
    }
    const kbCopy = operation?.op === "copy_from_kb" ? kbCopies?.get(operation) : undefined;
    const hasNewImage =
      operation?.op === "insert_image" ||
      (operation?.op === "insert" &&
        (markdownImages.get(operation)?.length ?? 0) > 0) ||
      (kbCopy !== undefined &&
        (kbCopy.mode === "docx" || kbCopy.images.length > 0));
    try {
      await editBidDraft({
        name,
        old,
        base,
        ...(hasNewImage || !assumePrevalidatedImagesValid ? { host } : {}),
        ledger: structuredClone(ledger),
        operations: [operation],
        images,
        markdownImages,
        kbCopies,
        facts,
        ...(typography ? { typography } : {}),
        ...(prevalidatedOldParts ? { prevalidatedOldParts } : {}),
        dryRun: true,
        assumePrevalidatedImagesValid,
      });
      results.push({
        index,
        op: operation?.op,
        ...(at !== undefined ? { at } : {}),
        status: "rolled_back",
        suggestion: "整批未写入；请修正被拒绝的操作后重新提交。",
      });
    } catch (individual) {
      const detail =
        individual instanceof Error ? individual.message : String(individual);
      const currentBlock = await readCurrentBlock(at);
      results.push({
        index,
        op: operation?.op,
        ...(at !== undefined ? { at } : {}),
        status: "rejected",
        suggestion: `${detail}；建议重新读取目标并核对操作参数。`,
        ...(currentBlock ? { currentBlock } : {}),
      });
    }
  }
  if (
    operations.length > 0 &&
    results.every((item) => item.status === "rolled_back")
  ) {
    for (const item of results) {
      item.suggestion = `整批未写入；操作之间可能存在冲突：${reason}；建议拆分或调整后重新提交。`;
    }
  }
  return { committed: false, reason, results };
}
