import { matchesVerbatimTemplateUnit } from "../docx/compare.js";
import {
  activeDocumentMediaItems,
  alternateContentProfiles,
  isOffsetExcluded,
  parseStyleVisibility,
  visibleBodyNonTocParagraphInfos,
  type ActiveMediaItem,
  type ActiveTextFragment,
  type StyleVisibilityResult,
  type VisibleBodyParagraphInfo,
  type XmlSpan,
} from "../docx/document-visibility.js";
import { validatePackageStructure } from "../docx/package-structure.js";
import { sealCopyRanges, sealRanges, type SealRange } from "../docx/seal-ranges.js";
import { resolveStylesPartXml } from "../docx/styles.js";
import { visibleTextPositions } from "../docx/visible-surgery.js";
import type { KbPolicy } from "../kb/types.js";
import { displayedFactValue, type FactSource } from "./facts.js";
import type {
  MandatoryKbPolicyItem,
  OutlineConfirmationStatus,
  OutlineConsistencyIssue,
  OutlineKbMediaState,
  OutlineMaterialState,
  OutlineNode,
  OutlineState,
} from "./outline-types.js";
import type { BidLedger, KbCopyReceipt, WorkflowMode } from "./project.js";

const NUMBER_PREFIX_PATTERNS = [
  /^第[一二三四五六七八九十百千0-9]+[章节部分篇条款项]/u,
  /^\([0-9一二三四五六七八九十]+\)/u,
  /^[0-9]+(?:\.[0-9]+)+[、.．:：)）]?/u,
  /^[0-9一二三四五六七八九十]+[、.．:：)）]/u,
  /^[a-z][.．、)]/u,
];

function normalizeHeadingRaw(text: string): string {
  return text.normalize("NFKC").replace(/\s+/gu, "").toLowerCase();
}

function stripNumberPrefix(normalized: string): string {
  let current = normalized;
  for (let pass = 0; pass < 3; pass++) {
    let changed = false;
    for (const pattern of NUMBER_PREFIX_PATTERNS) {
      const stripped = current.replace(pattern, "");
      if (stripped !== current && stripped.length > 0) {
        current = stripped;
        changed = true;
        break;
      }
    }
    if (!changed) break;
  }
  return current;
}

const LABEL_PREFIX_PATTERN =
  /^(?:附件|格式|附表|表)(?:[0-9a-z一二三四五六七八九十]+(?:\.[0-9]+)*[:、.\-]?|[:、.\-])/u;

function headingVariants(rawHeading: string): string[] {
  const full = normalizeHeadingRaw(rawHeading);
  if (!full) return [];
  const stripped = stripNumberPrefix(full);
  return stripped && stripped !== full ? [full, stripped] : [full];
}

function headingMatchesParagraph(
  para: VisibleBodyParagraphInfo,
  variants: readonly string[],
): boolean {
  if (variants.length === 0) return false;
  const pNorm = normalizeHeadingRaw(para.text);
  if (!pNorm) return false;
  const pStripped = stripNumberPrefix(pNorm);
  const pLabelStripped = pStripped.replace(LABEL_PREFIX_PATTERN, "");

  for (const variant of variants) {
    if (!variant) continue;
    if (pNorm === variant || pStripped === variant) {
      return true;
    }
    // Allow deterministic numbering-like form prefixes (e.g. "格式一：投标函" matching "投标函")
    // ONLY when the expected variant itself does not carry an explicit form/attachment label.
    if (
      pLabelStripped.length > 0 &&
      !LABEL_PREFIX_PATTERN.test(variant) &&
      pLabelStripped === variant
    ) {
      return true;
    }
  }
  return false;
}

function countMissingExpectedHashes(
  expectedHashes: readonly string[],
  presentHashes: readonly string[],
): number {
  const available = new Map<string, number>();
  for (const hash of presentHashes) {
    available.set(hash, (available.get(hash) ?? 0) + 1);
  }
  let missing = 0;
  for (const hash of expectedHashes) {
    const count = available.get(hash) ?? 0;
    if (count > 0) {
      available.set(hash, count - 1);
    } else {
      missing++;
    }
  }
  return missing;
}

interface DraftProfileSnapshot {
  excludedSpans: readonly XmlSpan[];
  paragraphInfos: VisibleBodyParagraphInfo[];
  normalizedParagraphTexts: string[];
  activeFragmentByStart: ReadonlyMap<number, ActiveTextFragment>;
  activeMediaItems: ActiveMediaItem[];
  activeMediaHashes: string[];
  activeVolumeFills: BidLedger["fills"][number][];
  sourceTextSatisfiedInRange: (
    range: SealRange,
    src: FactSource,
    inSection?: (pos: number) => boolean,
  ) => boolean;
}

type LoadDraftVolumeResult =
  | {
      kind: "ok";
      docXml: string;
      activeRangeByName: Map<string, SealRange>;
      activeCopyRangeByName: Map<string, SealRange>;
      profiles: DraftProfileSnapshot[];
      corruptIssues: OutlineConsistencyIssue[];
    }
  | {
      kind: "corrupt";
      corruptIssues: OutlineConsistencyIssue[];
    };

function normalizeVerbatimParagraphText(text: string): string {
  return text.replace(/\r\n/g, "\n");
}

function isCopyRangeActiveInProfile(
  copyRange: SealRange | undefined,
  excludedSpans: readonly XmlSpan[],
  inSection?: (pos: number) => boolean,
): copyRange is SealRange {
  if (!copyRange) return false;
  if (
    isOffsetExcluded(copyRange.startXml, excludedSpans) ||
    isOffsetExcluded(copyRange.endXml, excludedSpans)
  ) {
    return false;
  }
  if (
    inSection &&
    (!inSection(copyRange.startXml) ||
      !inSection(Math.max(copyRange.startXml, copyRange.endXml - 1)))
  ) {
    return false;
  }
  return true;
}

function copyRangeHasContentInProfile(
  copyRange: SealRange,
  profile: DraftProfileSnapshot,
  inSection?: (pos: number) => boolean,
): boolean {
  const hasPara = profile.paragraphInfos.some(
    (para) =>
      para.start >= copyRange.startXml &&
      para.start < copyRange.endXml &&
      (!inSection || inSection(para.start)) &&
      para.text.trim().length > 0,
  );
  if (hasPara) return true;
  return profile.activeMediaItems.some(
    (item) =>
      item.start >= copyRange.startXml &&
      item.end <= copyRange.endXml &&
      (!inSection || inSection(item.start)),
  );
}

function collectKbMediaHashesForFills(
  fills: readonly BidLedger["fills"][number][],
  activeRangeByName: ReadonlyMap<string, SealRange>,
  activeMediaItems: readonly ActiveMediaItem[],
  inNodeSection?: (pos: number) => boolean,
): { volume: string[]; section: string[]; volumeByIdx: Map<number, string>; sectionByIdx: Map<number, string> } {
  const volumeByIdx = new Map<number, string>();
  const sectionByIdx = new Map<number, string>();
  for (const fill of fills) {
    const bookmarkName =
      fill.sealKind === "pending"
        ? `_Seal_P_${fill.id}`
        : `_Seal_F_${fill.id}`;
    const range = activeRangeByName.get(bookmarkName);
    if (!range) continue;
    for (let idx = 0; idx < activeMediaItems.length; idx++) {
      const item = activeMediaItems[idx];
      if (item.start >= range.startXml && item.end <= range.endXml) {
        volumeByIdx.set(idx, item.hash);
        if (!inNodeSection || inNodeSection(item.start)) {
          sectionByIdx.set(idx, item.hash);
        }
      }
    }
  }
  return {
    volume: [...volumeByIdx.values()],
    section: [...sectionByIdx.values()],
    volumeByIdx,
    sectionByIdx,
  };
}

function collectKbMediaHashesForCopyReceipts(
  receipts: readonly KbCopyReceipt[],
  volumeName: string,
  kbId: string,
  expectedDigest: string | undefined,
  activeCopyRangeByName: ReadonlyMap<string, SealRange>,
  activeMediaItems: readonly ActiveMediaItem[],
  excludedSpans: readonly XmlSpan[],
  inNodeSection?: (pos: number) => boolean,
): { volumeByIdx: Map<number, string>; sectionByIdx: Map<number, string> } {
  const volumeByIdx = new Map<number, string>();
  const sectionByIdx = new Map<number, string>();
  for (const receipt of receipts) {
    if (
      !receipt ||
      typeof receipt !== "object" ||
      receipt.draft !== volumeName ||
      receipt.kbId !== kbId ||
      receipt.status === "removed" ||
      (expectedDigest !== undefined && receipt.sourceDigest !== expectedDigest)
    ) {
      continue;
    }
    const copyRange = activeCopyRangeByName.get(`_Seal_C_${receipt.id}`);
    if (!copyRange) continue;
    if (
      isOffsetExcluded(copyRange.startXml, excludedSpans) ||
      isOffsetExcluded(copyRange.endXml, excludedSpans)
    ) {
      continue;
    }
    for (let idx = 0; idx < activeMediaItems.length; idx++) {
      const item = activeMediaItems[idx];
      if (item.start >= copyRange.startXml && item.end <= copyRange.endXml) {
        volumeByIdx.set(idx, item.hash);
        if (!inNodeSection || inNodeSection(item.start)) {
          sectionByIdx.set(idx, item.hash);
        }
      }
    }
  }
  return {
    volumeByIdx,
    sectionByIdx,
  };
}

function mergeMediaHashMaps(a: ReadonlyMap<number, string>, b: ReadonlyMap<number, string>): string[] {
  const merged = new Map<number, string>(a);
  for (const [idx, hash] of b) merged.set(idx, hash);
  return [...merged.values()];
}

function resolveKbMediaExpectation(input: {
  kbId: string;
  kbRecordHasFiles?: ReadonlyMap<string, boolean>;
  kbRecordMediaStates?: ReadonlyMap<string, OutlineKbMediaState>;
  kbRecordImageHashes?: ReadonlyMap<string, readonly string[]>;
  isAttachmentNode?: boolean;
}): {
  requireMedia: boolean;
  expectedKbHashes?: readonly string[];
  kbMediaError?: string;
  kbMediaIsNoImages: boolean;
} {
  let requireMedia = input.kbRecordHasFiles?.get(input.kbId) === true;
  let expectedKbHashes: readonly string[] | undefined;
  let kbMediaError: string | undefined;
  let kbMediaIsNoImages = false;
  if (input.kbRecordMediaStates) {
    const mediaState = input.kbRecordMediaStates.get(input.kbId);
    if (!mediaState) {
      kbMediaError = "缺少可核验的知识库记录元数据";
    } else if (mediaState.kind === "error") {
      kbMediaError = mediaState.reason;
    } else if (mediaState.kind === "ok") {
      requireMedia = true;
      if (mediaState.hashes.length === 0) {
        kbMediaError = "知识库记录图片哈希为空";
      } else {
        expectedKbHashes = mediaState.hashes;
      }
    } else if (mediaState.kind === "no_images") {
      kbMediaIsNoImages = true;
      if (requireMedia && input.isAttachmentNode) {
        kbMediaError = "知识库记录未包含可核验的图片附件";
      } else {
        requireMedia = false;
      }
    }
  } else if (input.kbRecordImageHashes?.has(input.kbId)) {
    const provided = input.kbRecordImageHashes.get(input.kbId)!;
    requireMedia = true;
    if (provided.length === 0) {
      kbMediaError = "知识库记录图片哈希为空";
    } else {
      expectedKbHashes = provided;
    }
  }
  return {
    requireMedia,
    expectedKbHashes,
    kbMediaError,
    kbMediaIsNoImages,
  };
}

function verifySingleVerbatimReceipt(
  receipt: KbCopyReceipt,
  activeCopyRangeByName: ReadonlyMap<string, SealRange>,
  profile: DraftProfileSnapshot,
  expectedDigest: string | undefined,
  expectedKbHashes: readonly string[] | undefined,
  inSection?: (pos: number) => boolean,
): { ok: true } | { ok: false; reason: string } {
  if (expectedDigest !== undefined && receipt.sourceDigest !== expectedDigest) {
    return {
      ok: false,
      reason: "知识库原文素材在复制后发生变更，需要重新使用 copy_from_kb 复制",
    };
  }
  const copyRange = activeCopyRangeByName.get(`_Seal_C_${receipt.id}`);
  if (!isCopyRangeActiveInProfile(copyRange, profile.excludedSpans, inSection)) {
    return {
      ok: false,
      reason: "草稿中已复制的原文书签范围缺失、被隐藏或未落在指定章节范围内",
    };
  }
  const hasExpectedUnits =
    Array.isArray(receipt.expectedUnits) &&
    receipt.expectedUnits.some((u) => normalizeVerbatimParagraphText(u).trim().length > 0);
  const requiredReceiptMedia = receipt.mediaHashes ?? [];
  if (
    !hasExpectedUnits &&
    requiredReceiptMedia.length === 0 &&
    !(expectedKbHashes && expectedKbHashes.length > 0)
  ) {
    return {
      ok: false,
      reason: "原文复制凭据未记录可核验内容",
    };
  }
  const copyParagraphs = profile.paragraphInfos
    .filter(
      (para) =>
        para.start >= copyRange.startXml &&
        para.start < copyRange.endXml &&
        (!inSection || inSection(para.start)),
    )
    .map((para) => normalizeVerbatimParagraphText(para.text));
  const copyMediaHashes = profile.activeMediaItems
    .filter(
      (item) =>
        item.start >= copyRange.startXml &&
        item.end <= copyRange.endXml &&
        (!inSection || inSection(item.start)),
    )
    .map((item) => item.hash);

  let cursor = 0;
  for (const unit of receipt.expectedUnits ?? []) {
    const normalizedUnit = normalizeVerbatimParagraphText(unit);
    if (!normalizedUnit.trim()) continue;
    let foundAt = -1;
    for (let i = cursor; i < copyParagraphs.length; i++) {
      if (matchesVerbatimTemplateUnit(normalizedUnit, copyParagraphs[i])) {
        foundAt = i;
        break;
      }
    }
    if (foundAt < 0) {
      return {
        ok: false,
        reason:
          "草稿中已复制的原文内容缺失或静态条款被改写（仅允许填写空白/括号占位符与标黄）",
      };
    }
    cursor = foundAt + 1;
  }
  if (
    requiredReceiptMedia.length > 0 &&
    countMissingExpectedHashes(requiredReceiptMedia, copyMediaHashes) > 0
  ) {
    return {
      ok: false,
      reason: "草稿中已复制的原文附件图片缺失",
    };
  }
  if (
    expectedKbHashes &&
    expectedKbHashes.length > 0 &&
    countMissingExpectedHashes(expectedKbHashes, copyMediaHashes) > 0
  ) {
    return {
      ok: false,
      reason: "草稿中已复制的原文附件图片与当前知识库版本不一致或缺失",
    };
  }
  return { ok: true };
}

function verifyVerbatimCopyReceipt(
  receipts: readonly KbCopyReceipt[],
  volumeName: string,
  kbId: string,
  expectedDigest: string | undefined,
  activeCopyRangeByName: ReadonlyMap<string, SealRange>,
  profile: DraftProfileSnapshot,
  expectedKbHashes: readonly string[] | undefined,
  inSection?: (pos: number) => boolean,
): { ok: true } | { ok: false; reason: string; copiedButMismatch: boolean } {
  const activeForKb = receipts.filter(
    (item) =>
      item &&
      typeof item === "object" &&
      item.draft === volumeName &&
      item.kbId === kbId &&
      item.status !== "removed",
  );
  if (activeForKb.length === 0) {
    return {
      ok: false,
      reason: "未通过 copy_from_kb 原文复制",
      copiedButMismatch: false,
    };
  }
  let lastReason = "知识库原文素材核验未通过";
  for (const receipt of activeForKb) {
    const res = verifySingleVerbatimReceipt(
      receipt,
      activeCopyRangeByName,
      profile,
      expectedDigest,
      expectedKbHashes,
      inSection,
    );
    if (res.ok) return { ok: true };
    lastReason = res.reason;
  }
  return {
    ok: false,
    reason: lastReason,
    copiedButMismatch: true,
  };
}

async function loadDraftVolumeSnapshots(
  volumeName: string,
  draftBytes: Uint8Array,
  ledger: BidLedger,
  prevalidatedParts?: ReadonlyMap<string, Uint8Array>,
): Promise<LoadDraftVolumeResult> {
  let parts: ReadonlyMap<string, Uint8Array>;
  try {
    parts = prevalidatedParts ?? (await validatePackageStructure(draftBytes));
  } catch (error) {
    return {
      kind: "corrupt",
      corruptIssues: [
        {
          kind: "corrupt_draft",
          draft: volumeName,
          title: volumeName,
          reason: `分册「${volumeName}」结构损坏，无法核对大纲一致性：${error instanceof Error ? error.message : String(error)}`,
          suggestion: "请修复分册文档结构后重新检查。",
        },
      ],
    };
  }

  const decoder = new TextDecoder("utf-8", { fatal: true });
  const docXml = decoder.decode(parts.get("word/document.xml")!);
  let stylesXml: string;
  try {
    stylesXml = resolveStylesPartXml(parts, { strictMissingRel: true });
  } catch (error) {
    return {
      kind: "corrupt",
      corruptIssues: [
        {
          kind: "corrupt_draft",
          draft: volumeName,
          title: volumeName,
          reason: `分册「${volumeName}」样式部件不可读，无法核验大纲与证据可见性：${error instanceof Error ? error.message : String(error)}`,
          suggestion: "请修复分册样式定义后重新检查。",
        },
      ],
    };
  }

  const activeRangeByName = new Map<string, SealRange>();
  try {
    for (const range of sealRanges(docXml)) {
      activeRangeByName.set(range.name, range);
    }
  } catch {
    /* Malformed bookmarks are also flagged by C10; leave activeRangeByName empty so missing evidence is caught conservatively. */
  }
  const activeCopyRangeByName = new Map<string, SealRange>();
  try {
    for (const range of sealCopyRanges(docXml)) {
      activeCopyRangeByName.set(range.name, range);
    }
  } catch {
    /* Malformed copy bookmarks are also flagged by C10; leave activeCopyRangeByName empty so missing/tampered copies fail closed. */
  }

  const profilesResult = alternateContentProfiles(docXml, stylesXml);
  if (profilesResult.kind === "error") {
    return {
      kind: "corrupt",
      corruptIssues: [
        {
          kind: "corrupt_draft",
          draft: volumeName,
          title: volumeName,
          reason: `分册「${volumeName}」无法完成大纲一致性核验：${profilesResult.reason}`,
          suggestion:
            "请清理或扁平化分册中复杂的 mc:AlternateContent 兼容分支后重新检查。",
        },
      ],
    };
  }

  const docVisibleTokens = visibleTextPositions(docXml);
  const visibilityByProjectedStyles = new Map<string, StyleVisibilityResult>();
  const profiles: DraftProfileSnapshot[] = [];
  const corruptIssues: OutlineConsistencyIssue[] = [];

  for (const profile of profilesResult.profiles) {
    let visibilityResult = visibilityByProjectedStyles.get(
      profile.projectedStylesXml,
    );
    if (!visibilityResult) {
      visibilityResult = parseStyleVisibility(profile.projectedStylesXml);
      visibilityByProjectedStyles.set(
        profile.projectedStylesXml,
        visibilityResult,
      );
    }
    if (visibilityResult.kind === "error") {
      corruptIssues.push({
        kind: "corrupt_draft",
        draft: volumeName,
        title: volumeName,
        reason: `分册「${volumeName}」样式表损坏或存在继承循环，无法可靠核验大纲与证据可见性：${visibilityResult.reason}`,
        suggestion: "请修复分册样式定义后重新检查。",
      });
      continue;
    }
    const styleVisibility = visibilityResult.visibility;
    const excludedSpans = profile.excludedSpans;
    const activeTextFragments: ActiveTextFragment[] = [];
    const projectionErrors: string[] = [];
    const paragraphInfos = visibleBodyNonTocParagraphInfos(
      docXml,
      styleVisibility,
      excludedSpans,
      activeTextFragments,
      projectionErrors,
    );
    if (projectionErrors.length > 0) {
      corruptIssues.push({
        kind: "corrupt_draft",
        draft: volumeName,
        title: volumeName,
        reason: `分册「${volumeName}」无法可靠投影大纲章节结构：${projectionErrors[0]}`,
        suggestion: "请先接受或清理文档中的段落标记修订后再重新检查。",
      });
      continue;
    }
    const activeFragmentByStart = new Map<number, ActiveTextFragment>();
    for (const frag of activeTextFragments) {
      activeFragmentByStart.set(frag.start, frag);
    }
    const sourceTextSatisfiedInRange = (
      range: SealRange,
      src: FactSource,
      inSection?: (pos: number) => boolean,
    ): boolean => {
      const expected = displayedFactValue(src).replace(/\r\n/g, "\n");
      if (!expected.trim()) return false;
      if (src.rangeSpan) {
        const { start: relStart, end: relEnd } = src.rangeSpan;
        if (
          relStart < 0 ||
          relEnd <= relStart ||
          range.start + relEnd > range.end
        ) {
          return false;
        }
        const absStart = range.start + relStart;
        const absEnd = range.start + relEnd;
        let collected = "";
        for (const tok of docVisibleTokens) {
          if (tok.end <= absStart) continue;
          if (tok.start >= absEnd) break;
          if (
            tok.element.start < range.startXml ||
            tok.element.end > range.endXml
          ) {
            return false;
          }
          if (inSection && !inSection(tok.element.start)) return false;
          if (!activeFragmentByStart.has(tok.element.start)) return false;
          const sliceStart = Math.max(0, absStart - tok.start);
          const sliceEnd = Math.min(tok.text.length, absEnd - tok.start);
          collected += tok.text.slice(sliceStart, sliceEnd);
        }
        return collected.replace(/\r\n/g, "\n") === expected;
      }
      if (
        inSection &&
        (!inSection(range.startXml) ||
          !inSection(Math.max(range.startXml, range.endXml - 1)))
      ) {
        return false;
      }
      let visibleText = "";
      for (const frag of activeTextFragments) {
        if (frag.start < range.startXml || frag.end > range.endXml) continue;
        if (inSection && !inSection(frag.start)) continue;
        visibleText += frag.text;
      }
      return visibleText.replace(/\r\n/g, "\n").includes(expected);
    };
    const activeMediaItems = activeDocumentMediaItems(
      parts,
      styleVisibility,
      excludedSpans,
    );
    const activeVolumeFills = ledger.fills.filter((fill) => {
      if (
        !fill ||
        typeof fill !== "object" ||
        fill.draft !== volumeName ||
        fill.status === "removed"
      ) {
        return false;
      }
      const range = activeRangeByName.get(
        fill.sealKind === "pending" ? `_Seal_P_${fill.id}` : `_Seal_F_${fill.id}`,
      );
      return (
        range !== undefined &&
        !isOffsetExcluded(range.startXml, excludedSpans) &&
        !isOffsetExcluded(range.endXml, excludedSpans)
      );
    });
    profiles.push({
      excludedSpans,
      paragraphInfos,
      normalizedParagraphTexts: paragraphInfos.map((para) =>
        normalizeVerbatimParagraphText(para.text),
      ),
      activeFragmentByStart,
      activeMediaItems,
      activeMediaHashes: activeMediaItems.map((item) => item.hash),
      activeVolumeFills,
      sourceTextSatisfiedInRange,
    });
  }

  return {
    kind: "ok",
    docXml,
    activeRangeByName,
    activeCopyRangeByName,
    profiles,
    corruptIssues,
  };
}

async function collectVerbatimReceiptIssues(input: {
  receipts: readonly KbCopyReceipt[];
  drafts: ReadonlyMap<string, Uint8Array>;
  draftParts?: ReadonlyMap<string, ReadonlyMap<string, Uint8Array>>;
  ledger: BidLedger;
  loadedVolumes: Map<string, LoadDraftVolumeResult>;
  emittedVerbatimKeys: Set<string>;
  kbPolicies?: ReadonlyMap<string, KbPolicy>;
  kbEntryDigests?: ReadonlyMap<string, string>;
  kbRecordHasFiles?: ReadonlyMap<string, boolean>;
  kbRecordMediaStates?: ReadonlyMap<string, OutlineKbMediaState>;
  kbRecordImageHashes?: ReadonlyMap<string, readonly string[]>;
  issues: OutlineConsistencyIssue[];
}): Promise<void> {
  const seenCorruptDrafts = new Set<string>(input.loadedVolumes.keys());
  for (const receipt of input.receipts) {
    if (
      !receipt ||
      typeof receipt !== "object" ||
      receipt.status === "removed" ||
      input.kbPolicies?.get(receipt.kbId)?.reuseMode !== "verbatim"
    ) {
      continue;
    }
    const draftBytes = input.drafts.get(receipt.draft);
    if (!draftBytes) continue;
    const dedupeKey = `${receipt.draft}|${receipt.kbId}`;
    if (input.emittedVerbatimKeys.has(dedupeKey)) continue;

    let loaded = input.loadedVolumes.get(receipt.draft);
    if (!loaded) {
      loaded = await loadDraftVolumeSnapshots(
        receipt.draft,
        draftBytes,
        input.ledger,
        input.draftParts?.get(receipt.draft),
      );
      input.loadedVolumes.set(receipt.draft, loaded);
    }
    if (!seenCorruptDrafts.has(receipt.draft)) {
      seenCorruptDrafts.add(receipt.draft);
      for (const issue of loaded.corruptIssues) input.issues.push(issue);
    }
    if (loaded.kind === "corrupt" || loaded.profiles.length === 0) continue;

    const mediaExp = resolveKbMediaExpectation({
      kbId: receipt.kbId,
      kbRecordHasFiles: input.kbRecordHasFiles,
      kbRecordMediaStates: input.kbRecordMediaStates,
      kbRecordImageHashes: input.kbRecordImageHashes,
      isAttachmentNode: false,
    });
    if (mediaExp.kbMediaError) {
      input.emittedVerbatimKeys.add(dedupeKey);
      input.issues.push({
        kind: "verbatim_mismatch",
        draft: receipt.draft,
        source: "kb",
        ref: receipt.kbId,
        title: receipt.kbId,
        reason: `「原文照搬」素材「${receipt.kbId}」无法核验原图：${mediaExp.kbMediaError}`,
        suggestion: `请检查知识库素材 ${receipt.kbId} 的附件图片完整性并重新调用 copy_from_kb。`,
      });
      continue;
    }

    const expectedDigest = input.kbEntryDigests?.get(receipt.kbId);
    for (const profile of loaded.profiles) {
      const res = verifySingleVerbatimReceipt(
        receipt,
        loaded.activeCopyRangeByName,
        profile,
        expectedDigest,
        mediaExp.expectedKbHashes,
      );
      if (!res.ok) {
        input.emittedVerbatimKeys.add(dedupeKey);
        input.issues.push({
          kind: "verbatim_mismatch",
          draft: receipt.draft,
          source: "kb",
          ref: receipt.kbId,
          title: receipt.kbId,
          reason: `分册「${receipt.draft}」中通过 copy_from_kb 复制的「原文照搬」素材「${receipt.kbId}」未通过原文核验：${res.reason}`,
          suggestion: `请使用 copy_from_kb(kbId="${receipt.kbId}") 重新原文复制该素材，仅填写其中的空白或括号占位符。`,
        });
        break;
      }
    }
  }
}

/** Deterministic C17 consistency check against outline.json, mandatory KB policies, active fills/bookmarks and active embedded media. */
export async function checkOutlineConsistency(input: {
  outlineState: OutlineState;
  confirmationStatus: OutlineConfirmationStatus;
  workflowMode?: WorkflowMode;
  drafts: ReadonlyMap<string, Uint8Array>;
  draftParts?: ReadonlyMap<string, ReadonlyMap<string, Uint8Array>>;
  baseParts?: ReadonlyMap<string, ReadonlyMap<string, Uint8Array>>;
  ledger: BidLedger;
  kbRecordHasFiles?: ReadonlyMap<string, boolean>;
  kbMaterialIds?: ReadonlySet<string>;
  kbRecordImageHashes?: ReadonlyMap<string, readonly string[]>;
  kbRecordMediaStates?: ReadonlyMap<string, OutlineKbMediaState>;
  materialStates?: ReadonlyMap<string, OutlineMaterialState>;
  mandatoryKbEntries?: readonly MandatoryKbPolicyItem[];
  kbPolicies?: ReadonlyMap<string, KbPolicy>;
  kbEntryDigests?: ReadonlyMap<string, string>;
  excludedKbIds?: ReadonlySet<string>;
  kbPolicyErrors?: readonly { kbId?: string; reason: string }[];
}): Promise<OutlineConsistencyIssue[]> {
  const { outlineState, confirmationStatus, workflowMode, drafts, ledger } = input;
  const activeMandatory = (input.mandatoryKbEntries ?? []).filter(
    (item) =>
      item.policy.inclusion === "always" &&
      !input.excludedKbIds?.has(item.id),
  );
  const policyErrorIssues: OutlineConsistencyIssue[] = (input.kbPolicyErrors ?? []).map((err) => ({
    kind: "missing_mandatory_kb",
    source: "kb",
    ...(err.kbId ? { ref: err.kbId } : {}),
    title: err.kbId ?? "知识库策略",
    reason: `知识库条目或策略元数据损坏，无法确认是否存在「必须放入 / 原文照搬」约束：${err.reason}`,
    suggestion: err.kbId
      ? `请修复知识库条目 ${err.kbId} 的元数据或策略字段后重试。`
      : "请恢复或检查投标关联的企业知识库后重试。",
  }));
  const receipts = ledger.kbCopies ?? [];
  const hasActiveVerbatimReceipts = receipts.some(
    (r) =>
      r &&
      typeof r === "object" &&
      r.status !== "removed" &&
      input.kbPolicies?.get(r.kbId)?.reuseMode === "verbatim",
  );
  const emittedVerbatimKeys = new Set<string>();
  const loadedVolumeByName = new Map<string, LoadDraftVolumeResult>();

  if (outlineState.kind === "missing") {
    if (
      policyErrorIssues.length === 0 &&
      activeMandatory.length === 0 &&
      !hasActiveVerbatimReceipts
    ) {
      return [];
    }
    const issues: OutlineConsistencyIssue[] = [...policyErrorIssues];
    const volumeSnapshots = new Map<
      string,
      Extract<LoadDraftVolumeResult, { kind: "ok" }>
    >();
    for (const [volumeName, draftBytes] of drafts) {
      const loaded = await loadDraftVolumeSnapshots(
        volumeName,
        draftBytes,
        ledger,
        input.draftParts?.get(volumeName),
      );
      loadedVolumeByName.set(volumeName, loaded);
      for (const issue of loaded.corruptIssues) issues.push(issue);
      if (loaded.kind === "ok" && loaded.profiles.length > 0) {
        volumeSnapshots.set(volumeName, loaded);
      }
    }
    for (const item of activeMandatory) {
      if (!item.eligible) {
        issues.push({
          kind: "missing_mandatory_kb",
          source: "kb",
          ref: item.id,
          title: item.title,
          reason: `知识库「必须放入」条目「${item.title}」（${item.id}）当前不可用：${item.ineligibleReason ?? "不符合当前项目要求"}`,
          suggestion:
            "请在知识库中心更新该条目的有效期或持证主体，或在工作台明确排除该项。",
        });
        continue;
      }
      const mediaExp = resolveKbMediaExpectation({
        kbId: item.id,
        kbRecordHasFiles: input.kbRecordHasFiles,
        kbRecordMediaStates: input.kbRecordMediaStates,
        kbRecordImageHashes: input.kbRecordImageHashes,
        isAttachmentNode: item.kind === "record",
      });
      if (mediaExp.kbMediaError) {
        issues.push({
          kind: "missing_mandatory_kb",
          source: "kb",
          ref: item.id,
          title: item.title,
          reason: `知识库「必须放入」条目「${item.title}」（${item.id}）无法核验原图：${mediaExp.kbMediaError}`,
          suggestion: `请检查知识库条目 ${item.id} 的附件图片完整性。`,
        });
        continue;
      }

      let satisfied = false;
      let verbatimFailureReason: string | undefined;
      let verbatimDraft: string | undefined;
      for (const [volumeName, snap] of volumeSnapshots) {
        let allProfilesOk = true;
        for (const profile of snap.profiles) {
          if (item.kind === "material" && item.policy.reuseMode === "verbatim") {
            const res = verifyVerbatimCopyReceipt(
              receipts,
              volumeName,
              item.id,
              item.entryDigest,
              snap.activeCopyRangeByName,
              profile,
              mediaExp.expectedKbHashes,
            );
            if (!res.ok) {
              allProfilesOk = false;
              if (res.copiedButMismatch) {
                verbatimFailureReason = res.reason;
                verbatimDraft = volumeName;
              }
              break;
            }
            continue;
          }
          if (item.kind === "material") {
            if (mediaExp.requireMedia) {
              const matchingFills = profile.activeVolumeFills.filter((fill) =>
                (fill.sources ?? []).some(
                  (src) =>
                    (src.materialId === item.id || src.recordId === item.id) &&
                    src.media === true,
                ),
              );
              const { volumeByIdx: fillVolByIdx } = collectKbMediaHashesForFills(
                matchingFills,
                snap.activeRangeByName,
                profile.activeMediaItems,
              );
              const { volumeByIdx: copyVolByIdx } = collectKbMediaHashesForCopyReceipts(
                receipts,
                volumeName,
                item.id,
                item.entryDigest,
                snap.activeCopyRangeByName,
                profile.activeMediaItems,
                profile.excludedSpans,
              );
              const volumeKbHashes = mergeMediaHashMaps(fillVolByIdx, copyVolByIdx);
              const mediaOk = mediaExp.expectedKbHashes
                ? countMissingExpectedHashes(
                    mediaExp.expectedKbHashes,
                    volumeKbHashes,
                  ) === 0
                : volumeKbHashes.length > 0;
              if (!mediaOk) {
                allProfilesOk = false;
                break;
              }
            } else {
              const hasCopied = receipts.some((r) => {
                if (
                  !r ||
                  typeof r !== "object" ||
                  r.draft !== volumeName ||
                  r.kbId !== item.id ||
                  r.status === "removed" ||
                  r.sourceDigest !== item.entryDigest
                ) {
                  return false;
                }
                const copyRange = snap.activeCopyRangeByName.get(`_Seal_C_${r.id}`);
                return (
                  isCopyRangeActiveInProfile(copyRange, profile.excludedSpans) &&
                  copyRangeHasContentInProfile(copyRange, profile)
                );
              });
              const hasFill = profile.activeVolumeFills.some((fill) => {
                const range = snap.activeRangeByName.get(
                  fill.sealKind === "pending"
                    ? `_Seal_P_${fill.id}`
                    : `_Seal_F_${fill.id}`,
                );
                return (
                  !!range &&
                  (fill.sources ?? []).some(
                    (src) =>
                      (src.materialId === item.id || src.recordId === item.id) &&
                      src.media !== true &&
                      profile.sourceTextSatisfiedInRange(range, src),
                  )
                );
              });
              if (!hasCopied && !hasFill) {
                allProfilesOk = false;
                break;
              }
            }
            continue;
          }
          const matchingFills = profile.activeVolumeFills.filter((fill) =>
            (fill.sources ?? []).some(
              (src) =>
                (src.recordId === item.id || src.materialId === item.id) &&
                (!mediaExp.requireMedia || src.media === true),
            ),
          );
          if (!mediaExp.requireMedia) {
            const textOk = matchingFills.some((fill) => {
              const range = snap.activeRangeByName.get(
                fill.sealKind === "pending"
                  ? `_Seal_P_${fill.id}`
                  : `_Seal_F_${fill.id}`,
              );
              return (
                !!range &&
                (fill.sources ?? []).some(
                  (src) =>
                    (src.recordId === item.id || src.materialId === item.id) &&
                    src.media !== true &&
                    profile.sourceTextSatisfiedInRange(range, src),
                )
              );
            });
            if (!textOk) {
              allProfilesOk = false;
              break;
            }
          } else {
            const { volume: volumeKbHashes } = collectKbMediaHashesForFills(
              matchingFills,
              snap.activeRangeByName,
              profile.activeMediaItems,
            );
            const mediaOk = mediaExp.expectedKbHashes
              ? countMissingExpectedHashes(
                  mediaExp.expectedKbHashes,
                  volumeKbHashes,
                ) === 0
              : volumeKbHashes.length > 0;
            if (!mediaOk) {
              allProfilesOk = false;
              break;
            }
          }
        }
        if (allProfilesOk) {
          satisfied = true;
          break;
        }
      }
      if (!satisfied) {
        if (verbatimFailureReason) {
          if (verbatimDraft) emittedVerbatimKeys.add(`${verbatimDraft}|${item.id}`);
          issues.push({
            kind: "verbatim_mismatch",
            draft: verbatimDraft,
            source: "kb",
            ref: item.id,
            title: item.title,
            reason: `知识库「必须放入 · 原文照搬」条目「${item.title}」（${item.id}）未通过原文核验：${verbatimFailureReason}`,
            suggestion: `请使用 copy_from_kb(kbId="${item.id}") 重新原文复制该素材，仅填写其中的空白或括号占位符。`,
          });
        } else {
          issues.push({
            kind: "missing_mandatory_kb",
            source: "kb",
            ref: item.id,
            title: item.title,
            reason: `知识库「必须放入」条目「${item.title}」（${item.id}）尚未写入或挂载到任何分册草稿`,
            suggestion:
              item.kind === "material"
                ? `请调用 copy_from_kb(kbId="${item.id}") 将该素材写入草稿，或在工作台大纲页明确排除该项。`
                : `请在草稿中引用或挂载知识库记录 ${item.id}，或在工作台大纲页明确排除该项。`,
          });
        }
      }
    }
    await collectVerbatimReceiptIssues({
      receipts,
      drafts,
      draftParts: input.draftParts,
      ledger,
      loadedVolumes: loadedVolumeByName,
      emittedVerbatimKeys,
      kbPolicies: input.kbPolicies,
      kbEntryDigests: input.kbEntryDigests,
      kbRecordHasFiles: input.kbRecordHasFiles,
      kbRecordMediaStates: input.kbRecordMediaStates,
      kbRecordImageHashes: input.kbRecordImageHashes,
      issues,
    });
    return issues;
  }
  if (outlineState.kind === "error") {
    return [
      ...policyErrorIssues,
      {
        kind: "corrupt_outline",
        reason: `编制大纲 outline.json 损坏或格式无效：${outlineState.reason}`,
        suggestion: "请在工作台大纲编辑器修复或由 AI 重新保存有效的编制大纲。",
      },
    ];
  }

  const issues: OutlineConsistencyIssue[] = [...policyErrorIssues];
  const outline = outlineState.outline;
  const needsConfirmation =
    confirmationStatus === "stale" ||
    (workflowMode === "outline_first" && confirmationStatus !== "confirmed");
  if (needsConfirmation) {
    issues.push({
      kind: "outline_unconfirmed",
      reason:
        confirmationStatus === "stale"
          ? "编制大纲、知识库或截标日在确认后发生变更，需要重新人工确认"
          : "当前为先审大纲模式，编制大纲尚未经人工确认",
      suggestion: "请在右侧栏或全宽大纲编辑器核对大纲并点击确认。",
    });
  }

  const boundEnabledKbIds = new Set<string>();
  const nodesByVolume = new Map<string, OutlineNode[]>();
  const excludedNodesByVolume = new Map<string, OutlineNode[]>();
  const allNodesByVolume = new Map<string, OutlineNode[]>();
  for (const node of outline.nodes) {
    const allList = allNodesByVolume.get(node.volume) ?? [];
    allList.push(node);
    allNodesByVolume.set(node.volume, allList);
    if (!node.included) {
      const exList = excludedNodesByVolume.get(node.volume) ?? [];
      exList.push(node);
      excludedNodesByVolume.set(node.volume, exList);
      continue;
    }
    for (const binding of node.evidence ?? []) {
      if (binding.source === "kb") boundEnabledKbIds.add(binding.ref);
    }
    const list = nodesByVolume.get(node.volume) ?? [];
    list.push(node);
    nodesByVolume.set(node.volume, list);
  }

  for (const item of activeMandatory) {
    if (!item.eligible) {
      issues.push({
        kind: "missing_mandatory_kb",
        source: "kb",
        ref: item.id,
        title: item.title,
        reason: `知识库「必须放入」条目「${item.title}」（${item.id}）当前不可用：${item.ineligibleReason ?? "不符合当前项目要求"}`,
        suggestion:
          "请在知识库中心更新该条目的有效期或持证主体，或在工作台大纲页明确排除该项。",
      });
      continue;
    }
    if (!boundEnabledKbIds.has(item.id)) {
      issues.push({
        kind: "missing_mandatory_kb",
        source: "kb",
        ref: item.id,
        title: item.title,
        reason: `知识库「必须放入」条目「${item.title}」（${item.id}）未挂载到任何启用的大纲章节`,
        suggestion: `请在大纲编辑器将该条目绑定到启用章节并确认大纲，或明确标记为本标不用。${item.policy.applyWhen ? `（适用条件：${item.policy.applyWhen}）` : ""}`,
      });
    }
  }

  for (const [volumeName, nodes] of nodesByVolume) {
    const draftBytes = drafts.get(volumeName);
    if (!draftBytes) {
      issues.push({
        kind: "missing_volume",
        draft: volumeName,
        title: volumeName,
        reason: `已规划分册「${volumeName}」尚未创建草稿`,
        suggestion: `请按确认大纲调用 seal_doc_extract 创建分册「${volumeName}」。`,
      });
      continue;
    }

    const loadedVolume = await loadDraftVolumeSnapshots(
      volumeName,
      draftBytes,
      ledger,
      input.draftParts?.get(volumeName),
    );
    loadedVolumeByName.set(volumeName, loadedVolume);
    const seenVolumeIssueKeys = new Set<string>();
    const pushVolumeIssue = (issue: OutlineConsistencyIssue): void => {
      const key = `${issue.kind}|${issue.draft ?? ""}|${issue.nodeId ?? ""}|${issue.source ?? ""}|${issue.ref ?? ""}`;
      if (seenVolumeIssueKeys.has(key)) return;
      seenVolumeIssueKeys.add(key);
      issues.push(issue);
    };
    for (const issue of loadedVolume.corruptIssues) {
      pushVolumeIssue(issue);
    }
    if (loadedVolume.kind === "corrupt") {
      continue;
    }
    const { docXml, activeRangeByName, activeCopyRangeByName, profiles } = loadedVolume;

    // Precompute parent->children adjacency (in outline preorder) and transitive descendants.
    const nodeById = new Map(nodes.map((n) => [n.id, n]));
    const childrenByParentId = new Map<string | null, OutlineNode[]>();
    const descendantsByNodeId = new Map<string, Set<string>>();
    for (const node of nodes) {
      descendantsByNodeId.set(node.id, new Set([node.id]));
      const parentKey =
        node.parentId && nodeById.has(node.parentId) ? node.parentId : null;
      const siblings = childrenByParentId.get(parentKey) ?? [];
      siblings.push(node);
      childrenByParentId.set(parentKey, siblings);
    }
    for (const node of nodes) {
      const seenAncestors = new Set<string>([node.id]);
      let parentId = node.parentId;
      while (parentId && nodeById.has(parentId) && !seenAncestors.has(parentId)) {
        seenAncestors.add(parentId);
        descendantsByNodeId.get(parentId)!.add(node.id);
        parentId = nodeById.get(parentId)!.parentId;
      }
    }
    const excludedVolumeNodes = excludedNodesByVolume.get(volumeName) ?? [];
    const allVolumeNodeById = new Map(
      (allNodesByVolume.get(volumeName) ?? []).map((n) => [n.id, n]),
    );
    const excludedAncestorsById = new Map<string, Set<string>>();
    for (const exNode of excludedVolumeNodes) {
      const ancestors = new Set<string>();
      const seen = new Set<string>([exNode.id]);
      let parentId = exNode.parentId;
      while (
        parentId &&
        allVolumeNodeById.has(parentId) &&
        !seen.has(parentId)
      ) {
        seen.add(parentId);
        ancestors.add(parentId);
        parentId = allVolumeNodeById.get(parentId)!.parentId;
      }
      excludedAncestorsById.set(exNode.id, ancestors);
    }

    let baseHeadingCache:
      | { ok: true; paras: VisibleBodyParagraphInfo[][] }
      | { ok: false }
      | null = null;
    const baseVolumeHasHeading = (title: string): boolean | null => {
      if (!baseHeadingCache) {
        const bParts = input.baseParts?.get(volumeName);
        const docEntry = bParts?.get("word/document.xml");
        if (!bParts || !docEntry) {
          baseHeadingCache = { ok: false };
        } else {
          try {
            const baseDocXml = new TextDecoder("utf-8", { fatal: true }).decode(docEntry);
            const baseStylesXml = resolveStylesPartXml(bParts, { strictMissingRel: true });
            const baseProfilesResult = alternateContentProfiles(baseDocXml, baseStylesXml);
            if (baseProfilesResult.kind !== "ok") {
              baseHeadingCache = { ok: false };
            } else {
              const parasPerProfile: VisibleBodyParagraphInfo[][] = [];
              let valid = true;
              for (const prof of baseProfilesResult.profiles) {
                const vis = parseStyleVisibility(prof.projectedStylesXml);
                if (vis.kind !== "ok") {
                  valid = false;
                  break;
                }
                const errs: string[] = [];
                const paras = visibleBodyNonTocParagraphInfos(
                  baseDocXml,
                  vis.visibility,
                  prof.excludedSpans,
                  [],
                  errs,
                );
                if (errs.length > 0) {
                  valid = false;
                  break;
                }
                parasPerProfile.push(paras);
              }
              baseHeadingCache = valid
                ? { ok: true, paras: parasPerProfile }
                : { ok: false };
            }
          } catch {
            baseHeadingCache = { ok: false };
          }
        }
      }
      if (!baseHeadingCache.ok) return null;
      const variants = headingVariants(title);
      if (variants.length === 0) return false;
      return baseHeadingCache.paras.some((paras) =>
        paras.some((para) => headingMatchesParagraph(para, variants)),
      );
    };

    for (const profile of profiles) {
      const {
        excludedSpans,
        paragraphInfos,
        activeMediaItems,
        activeVolumeFills,
        sourceTextSatisfiedInRange,
      } = profile;

    // Top-down parent-scoped tree-consistent anchor assignment:
    // 1) Each sibling group matches strictly inside its nearest matched ancestor's XML span
    //    (preventing cross-parent stealing or swapping among same-titled descendants).
    // 2) Fast O(N) path uses rank-ordered maximum bipartite matching + rank-preserving monotonic
    //    order restoration; when any matchable subtree node is missed or rank/order is suboptimal
    //    among contested siblings, a bounded subtree-aware solver maximizes the lexicographic
    //    objective (totalMatched DESC, totalRank ASC, totalInversions ASC, pIdxSum ASC) while
    //    enforcing the maximality invariant (no unmatched sibling may leave a candidate unused).
    const nativeHeadings: Array<{ para: VisibleBodyParagraphInfo; pIdx: number }> =
      [];
    for (let pIdx = 0; pIdx < paragraphInfos.length; pIdx++) {
      if (paragraphInfos[pIdx].headingLevel > 0) {
        nativeHeadings.push({ para: paragraphInfos[pIdx], pIdx });
      }
    }
    interface CandidateParagraph {
      pIdx: number;
      rank: number;
    }
    const nodeCandidatesById = new Map<string, readonly CandidateParagraph[]>();
    for (const node of nodes) {
      const expected = node.expectedHeading?.trim()
        ? node.expectedHeading
        : node.title;
      const fullNormalized = normalizeHeadingRaw(expected);
      const variants = headingVariants(expected);
      const scored: CandidateParagraph[] = [];
      if (variants.length > 0) {
        for (let pIdx = 0; pIdx < paragraphInfos.length; pIdx++) {
          const para = paragraphInfos[pIdx];
          if (!headingMatchesParagraph(para, variants)) continue;
          const levelTier =
            para.headingLevel === node.level
              ? 0
              : para.headingLevel > 0
                ? 1
                : 2;
          const exactPenalty =
            normalizeHeadingRaw(para.text) === fullNormalized ? 0 : 1;
          scored.push({ pIdx, rank: levelTier * 2 + exactPenalty });
        }
      }
      scored.sort((a, b) => a.rank - b.rank || a.pIdx - b.pIdx);
      nodeCandidatesById.set(node.id, scored);
    }
    const strictDescendantParasByNodeId = new Map<string, Set<number>>();
    for (const node of nodes) {
      const set = new Set<number>();
      for (const descId of descendantsByNodeId.get(node.id) ?? []) {
        if (descId === node.id) continue;
        for (const cand of nodeCandidatesById.get(descId) ?? []) {
          set.add(cand.pIdx);
        }
      }
      strictDescendantParasByNodeId.set(node.id, set);
    }

    const excludedBoundaryVariants = excludedVolumeNodes.map((exNode) => ({
      nodeId: exNode.id,
      variants: headingVariants(
        exNode.expectedHeading?.trim() ? exNode.expectedHeading : exNode.title,
      ),
    }));
    const excludedBoundaryParas: Array<{ nodeId: string; pIdx: number; start: number }> = [];
    for (let pIdx = 0; pIdx < paragraphInfos.length; pIdx++) {
      const para = paragraphInfos[pIdx];
      for (const ex of excludedBoundaryVariants) {
        if (ex.variants.length > 0 && headingMatchesParagraph(para, ex.variants)) {
          excludedBoundaryParas.push({ nodeId: ex.nodeId, pIdx, start: para.start });
        }
      }
    }

    const activeLedgerCopyRanges = (ledger.kbCopies ?? [])
      .filter(
        (receipt) =>
          receipt &&
          typeof receipt === "object" &&
          receipt.draft === volumeName &&
          receipt.status !== "removed",
      )
      .map((receipt) => activeCopyRangeByName.get(`_Seal_C_${receipt.id}`))
      .filter(
        (range): range is SealRange =>
          range !== undefined &&
          !isOffsetExcluded(range.startXml, excludedSpans) &&
          !isOffsetExcluded(range.endXml, excludedSpans),
      );
    const computeSpanEnd = (
      node: OutlineNode,
      anchor: VisibleBodyParagraphInfo,
      upperBound: number,
      siblingStarts: readonly { nodeId: string; start: number }[],
      claimedNodeByStart: ReadonlyMap<number, string>,
      allowUnclaimedDescendantCandidates: boolean,
    ): number => {
      const descendants = descendantsByNodeId.get(node.id) ?? new Set([node.id]);
      const isDescendantOrSelf = (candidateId: string): boolean =>
        descendants.has(candidateId) ||
        excludedAncestorsById.get(candidateId)?.has(node.id) === true;
      const descendantCandParas = strictDescendantParasByNodeId.get(node.id);
      const nextSiblingBoundary = siblingStarts.find(
        (candidate) =>
          candidate.start > anchor.start && !isDescendantOrSelf(candidate.nodeId),
      );
      const effectiveLevel =
        anchor.headingLevel > 0 ? anchor.headingLevel : Math.max(1, node.level);
      const nextNativeBoundary = nativeHeadings.find(({ para: heading, pIdx }) => {
        if (heading.start <= anchor.start || heading.start >= upperBound) {
          return false;
        }
        if (heading.headingLevel > effectiveLevel) return false;
        const ownerId = claimedNodeByStart.get(heading.start);
        if (ownerId !== undefined) {
          return !isDescendantOrSelf(ownerId);
        }
        if (
          allowUnclaimedDescendantCandidates &&
          descendantCandParas?.has(pIdx)
        ) {
          return false;
        }
        if (
          activeLedgerCopyRanges.some(
            (copyRange) =>
              copyRange.startXml > anchor.start &&
              heading.start >= copyRange.startXml &&
              heading.start < copyRange.endXml,
          )
        ) {
          return false;
        }
        return true;
      });
      const nextExcludedBoundary = excludedBoundaryParas.find(({ nodeId: exNodeId, pIdx, start }) => {
        if (start <= anchor.start || start >= upperBound) return false;
        if (isDescendantOrSelf(exNodeId)) return false;
        const ownerId = claimedNodeByStart.get(start);
        if (ownerId !== undefined) {
          return !isDescendantOrSelf(ownerId);
        }
        if (
          allowUnclaimedDescendantCandidates &&
          descendantCandParas?.has(pIdx)
        ) {
          return false;
        }
        return true;
      });
      return Math.min(
        upperBound,
        nextSiblingBoundary ? nextSiblingBoundary.start : Number.POSITIVE_INFINITY,
        nextNativeBoundary
          ? nextNativeBoundary.para.start
          : Number.POSITIVE_INFINITY,
        nextExcludedBoundary ? nextExcludedBoundary.start : Number.POSITIVE_INFINITY,
      );
    };

    interface GroupSolution {
      totalMatched: number;
      totalRank: number;
      totalInversions: number;
      pIdxSum: number;
      searchUncertain: boolean;
      assignedParaByNodeId: Map<string, number>;
      sectionSpanByNodeId: Map<string, { start: number; end: number }>;
    }
    const isBetterSolution = (a: GroupSolution, b: GroupSolution): boolean => {
      if (a.totalMatched !== b.totalMatched) return a.totalMatched > b.totalMatched;
      if (a.totalRank !== b.totalRank) return a.totalRank < b.totalRank;
      if (a.totalInversions !== b.totalInversions) {
        return a.totalInversions < b.totalInversions;
      }
      return a.pIdxSum < b.pIdxSum;
    };

    const solveSiblingGroup = (
      group: readonly OutlineNode[],
      scope: { start: number; end: number },
      usedParas: ReadonlySet<number>,
      claimedNodeByStart: ReadonlyMap<number, string>,
      searchBudget: { remaining: number },
    ): GroupSolution => {
      if (group.length === 0) {
        return {
          totalMatched: 0,
          totalRank: 0,
          totalInversions: 0,
          pIdxSum: 0,
          searchUncertain: false,
          assignedParaByNodeId: new Map(),
          sectionSpanByNodeId: new Map(),
        };
      }
      const candidatesByMember = group.map((node) =>
        (nodeCandidatesById.get(node.id) ?? []).filter((cand) => {
          if (usedParas.has(cand.pIdx)) return false;
          const start = paragraphInfos[cand.pIdx].start;
          return start > scope.start && start < scope.end;
        }),
      );
      const rankByMemberAndPara = candidatesByMember.map(
        (list) => new Map(list.map((c) => [c.pIdx, c.rank])),
      );
      const candidateSetByMember = candidatesByMember.map(
        (list) => new Set(list.map((c) => c.pIdx)),
      );

      // Step 1: Fast baseline via unoccupied-first maximum bipartite matching + monotonic swap.
      const matchedMemberByPara = new Map<number, number>();
      const tryAssignMember = (
        memberIdx: number,
        visitedParas: Set<number>,
      ): boolean => {
        for (const cand of candidatesByMember[memberIdx]) {
          if (visitedParas.has(cand.pIdx)) continue;
          if (!matchedMemberByPara.has(cand.pIdx)) {
            visitedParas.add(cand.pIdx);
            matchedMemberByPara.set(cand.pIdx, memberIdx);
            return true;
          }
        }
        for (const cand of candidatesByMember[memberIdx]) {
          if (visitedParas.has(cand.pIdx)) continue;
          visitedParas.add(cand.pIdx);
          const ownerIdx = matchedMemberByPara.get(cand.pIdx);
          if (ownerIdx === undefined || tryAssignMember(ownerIdx, visitedParas)) {
            matchedMemberByPara.set(cand.pIdx, memberIdx);
            return true;
          }
        }
        return false;
      };
      for (let memberIdx = 0; memberIdx < group.length; memberIdx++) {
        tryAssignMember(memberIdx, new Set<number>());
      }
      const baselineAssigned = new Map<number, number>();
      for (const [pIdx, memberIdx] of matchedMemberByPara) {
        baselineAssigned.set(memberIdx, pIdx);
      }

      let swapped = true;
      while (swapped) {
        swapped = false;
        for (let i = 0; i < group.length; i++) {
          let pI = baselineAssigned.get(i);
          if (pI === undefined) continue;
          for (let j = i + 1; j < group.length; j++) {
            const pJ = baselineAssigned.get(j);
            if (pJ === undefined) continue;
            if (paragraphInfos[pI].start <= paragraphInfos[pJ].start) continue;
            if (
              !candidateSetByMember[i].has(pJ) ||
              !candidateSetByMember[j].has(pI)
            ) {
              continue;
            }
            const beforeRank =
              (rankByMemberAndPara[i].get(pI) ?? 99) +
              (rankByMemberAndPara[j].get(pJ) ?? 99);
            const afterRank =
              (rankByMemberAndPara[i].get(pJ) ?? 99) +
              (rankByMemberAndPara[j].get(pI) ?? 99);
            if (afterRank <= beforeRank) {
              baselineAssigned.set(i, pJ);
              baselineAssigned.set(j, pI);
              pI = pJ;
              swapped = true;
            }
          }
        }
      }

      const evaluateGroupAssignment = (
        assignedParaByMember: ReadonlyMap<number, number>,
        enforceMaximality: boolean,
      ): GroupSolution | null => {
        const localUsed = new Set<number>(usedParas);
        const localClaimedByStart = new Map<number, string>(claimedNodeByStart);
        const assignedParaByNodeId = new Map<string, number>();
        const sectionSpanByNodeId = new Map<string, { start: number; end: number }>();
        const groupClaimedStarts: Array<{ nodeId: string; start: number }> = [];
        let totalMatched = 0;
        let totalRank = 0;
        let totalInversions = 0;
        let pIdxSum = 0;
        let childUncertain = false;

        for (let i = 0; i < group.length; i++) {
          const pIdx = assignedParaByMember.get(i);
          if (pIdx === undefined) continue;
          const node = group[i];
          const anchor = paragraphInfos[pIdx];
          localUsed.add(pIdx);
          localClaimedByStart.set(anchor.start, node.id);
          assignedParaByNodeId.set(node.id, pIdx);
          groupClaimedStarts.push({ nodeId: node.id, start: anchor.start });
          totalMatched++;
          totalRank += rankByMemberAndPara[i].get(pIdx) ?? 99;
          pIdxSum += pIdx;
          for (let j = i + 1; j < group.length; j++) {
            const pJ = assignedParaByMember.get(j);
            if (pJ !== undefined && pIdx > pJ) totalInversions++;
          }
        }
        groupClaimedStarts.sort((a, b) => a.start - b.start);

        const memberOrder = [
          ...group.map((_, i) => i).filter((i) => assignedParaByMember.has(i)),
          ...group.map((_, i) => i).filter((i) => !assignedParaByMember.has(i)),
        ];
        for (const i of memberOrder) {
          const node = group[i];
          const pIdx = assignedParaByMember.get(i);
          const children = childrenByParentId.get(node.id) ?? [];
          if (pIdx === undefined) {
            if (children.length > 0) {
              const childSol = solveSiblingGroup(
                children,
                scope,
                localUsed,
                localClaimedByStart,
                searchBudget,
              );
              totalMatched += childSol.totalMatched;
              totalRank += childSol.totalRank;
              totalInversions += childSol.totalInversions;
              pIdxSum += childSol.pIdxSum;
              if (childSol.searchUncertain) childUncertain = true;
              for (const [cid, cpIdx] of childSol.assignedParaByNodeId) {
                assignedParaByNodeId.set(cid, cpIdx);
                localUsed.add(cpIdx);
                localClaimedByStart.set(paragraphInfos[cpIdx].start, cid);
              }
              for (const [cid, cspan] of childSol.sectionSpanByNodeId) {
                sectionSpanByNodeId.set(cid, cspan);
              }
            }
            continue;
          }

          const anchor = paragraphInfos[pIdx];
          let childScope = {
            start: anchor.start,
            end: computeSpanEnd(
              node,
              anchor,
              scope.end,
              groupClaimedStarts,
              localClaimedByStart,
              true,
            ),
          };
          let childSol =
            children.length > 0
              ? solveSiblingGroup(
                  children,
                  childScope,
                  localUsed,
                  localClaimedByStart,
                  searchBudget,
                )
              : null;

          // Enforce parent-child span consistency: once children are placed, re-check
          // native heading boundaries against actual claimed owners. If an unclaimed
          // peer/higher heading cuts the parent's real span before a matched descendant,
          // tighten childScope and re-solve until all matched descendants lie strictly inside.
          while (childSol) {
            const postClaimed = new Map(localClaimedByStart);
            for (const [cid, cpIdx] of childSol.assignedParaByNodeId) {
              postClaimed.set(paragraphInfos[cpIdx].start, cid);
            }
            const actualParentEnd = computeSpanEnd(
              node,
              anchor,
              childScope.end,
              groupClaimedStarts,
              postClaimed,
              false,
            );
            const hasOutOfBoundsDescendant = [
              ...childSol.assignedParaByNodeId.values(),
            ].some((cpIdx) => paragraphInfos[cpIdx].start >= actualParentEnd);
            if (!hasOutOfBoundsDescendant) {
              childScope = { start: anchor.start, end: actualParentEnd };
              for (const [cid, cspan] of childSol.sectionSpanByNodeId) {
                if (cspan.end > actualParentEnd) {
                  childSol.sectionSpanByNodeId.set(cid, {
                    start: cspan.start,
                    end: actualParentEnd,
                  });
                }
              }
              break;
            }
            childScope = { start: anchor.start, end: actualParentEnd };
            childSol = solveSiblingGroup(
              children,
              childScope,
              localUsed,
              localClaimedByStart,
              searchBudget,
            );
          }

          if (!childSol) {
            childScope = {
              start: anchor.start,
              end: computeSpanEnd(
                node,
                anchor,
                scope.end,
                groupClaimedStarts,
                localClaimedByStart,
                false,
              ),
            };
          }
          sectionSpanByNodeId.set(node.id, childScope);
          if (childSol) {
            totalMatched += childSol.totalMatched;
            totalRank += childSol.totalRank;
            totalInversions += childSol.totalInversions;
            pIdxSum += childSol.pIdxSum;
            if (childSol.searchUncertain) childUncertain = true;
            for (const [cid, cpIdx] of childSol.assignedParaByNodeId) {
              assignedParaByNodeId.set(cid, cpIdx);
              localUsed.add(cpIdx);
              localClaimedByStart.set(paragraphInfos[cpIdx].start, cid);
            }
            for (const [cid, cspan] of childSol.sectionSpanByNodeId) {
              sectionSpanByNodeId.set(cid, cspan);
            }
          }
        }

        if (enforceMaximality) {
          for (let i = 0; i < group.length; i++) {
            if (assignedParaByMember.has(i)) continue;
            for (const cand of candidatesByMember[i]) {
              if (!localUsed.has(cand.pIdx)) return null;
            }
          }
        }

        return {
          totalMatched,
          totalRank,
          totalInversions,
          pIdxSum,
          searchUncertain: childUncertain,
          assignedParaByNodeId,
          sectionSpanByNodeId,
        };
      };

      let bestSol = evaluateGroupAssignment(baselineAssigned, false)!;
      let bestAssigned: ReadonlyMap<number, number> = baselineAssigned;

      // Step 2: Compute exact pigeonhole coverage upper bound and lower-bound rank.
      let maxMatchableNodes = 0;
      let minPossibleSubtreeRank = 0;
      const distinctSubtreeParas = new Set<number>();
      for (const rootNode of group) {
        for (const descId of descendantsByNodeId.get(rootNode.id) ?? []) {
          let bestRank = Number.POSITIVE_INFINITY;
          for (const cand of nodeCandidatesById.get(descId) ?? []) {
            if (usedParas.has(cand.pIdx)) continue;
            const start = paragraphInfos[cand.pIdx].start;
            if (start <= scope.start || start >= scope.end) continue;
            distinctSubtreeParas.add(cand.pIdx);
            if (cand.rank < bestRank) bestRank = cand.rank;
          }
          if (bestRank < Number.POSITIVE_INFINITY) {
            maxMatchableNodes++;
            minPossibleSubtreeRank += bestRank;
          }
        }
      }
      const maxPossibleMatched = Math.min(
        maxMatchableNodes,
        distinctSubtreeParas.size,
      );
      const isPerfectSolution = (sol: GroupSolution): boolean =>
        sol.totalMatched === maxPossibleMatched &&
        sol.totalMatched === maxMatchableNodes &&
        sol.totalRank <= minPossibleSubtreeRank &&
        sol.totalInversions === 0;

      const sameAssignment = (
        a: ReadonlyMap<number, number>,
        b: ReadonlyMap<number, number>,
      ): boolean => {
        if (a.size !== b.size) return false;
        for (const [k, v] of a) {
          if (b.get(k) !== v) return false;
        }
        return true;
      };

      // Step 2b: Exact O(M * P) preorder tree-DP seed solves arbitrarily large preorder
      // identical-title outlines (e.g. 3x3 or 20x5 same-titled subtrees) in polynomial time.
      if (!isPerfectSolution(bestSol)) {
        const preorderNodes: OutlineNode[] = [];
        const collectPreorder = (list: readonly OutlineNode[]): void => {
          for (const n of list) {
            preorderNodes.push(n);
            const ch = childrenByParentId.get(n.id);
            if (ch && ch.length > 0) collectPreorder(ch);
          }
        };
        collectPreorder(group);
        const inScopeParas = [...distinctSubtreeParas].sort((a, b) => a - b);
        const M = preorderNodes.length;
        const P = inScopeParas.length;
        if (M > 0 && P > 0 && M * P <= 200_000) {
          const paraPosByIdx = new Map<number, number>();
          for (let pos = 0; pos < P; pos++) {
            paraPosByIdx.set(inScopeParas[pos], pos);
          }
          const rankByNodeAndPos = preorderNodes.map((n) => {
            const map = new Map<number, number>();
            for (const cand of nodeCandidatesById.get(n.id) ?? []) {
              const pos = paraPosByIdx.get(cand.pIdx);
              if (pos !== undefined) map.set(pos, cand.rank);
            }
            return map;
          });
          const stride = P + 1;
          const dpMatch = new Int32Array((M + 1) * stride);
          const dpRank = new Int32Array((M + 1) * stride);
          const dpPIdxSum = new Int32Array((M + 1) * stride);
          const dpChoice = new Uint8Array((M + 1) * stride);
          const isBetterDp = (
            m1: number,
            r1: number,
            s1: number,
            m2: number,
            r2: number,
            s2: number,
          ): boolean =>
            m1 !== m2 ? m1 > m2 : r1 !== r2 ? r1 < r2 : s1 < s2;

          for (let k = M - 1; k >= 0; k--) {
            const nodeRanks = rankByNodeAndPos[k];
            for (let pos = P - 1; pos >= 0; pos--) {
              const idx = k * stride + pos;
              const skipNodeIdx = (k + 1) * stride + pos;
              let bestM = dpMatch[skipNodeIdx];
              let bestR = dpRank[skipNodeIdx];
              let bestS = dpPIdxSum[skipNodeIdx];
              let bestC = 0;

              const skipParaIdx = k * stride + (pos + 1);
              if (
                isBetterDp(
                  dpMatch[skipParaIdx],
                  dpRank[skipParaIdx],
                  dpPIdxSum[skipParaIdx],
                  bestM,
                  bestR,
                  bestS,
                )
              ) {
                bestM = dpMatch[skipParaIdx];
                bestR = dpRank[skipParaIdx];
                bestS = dpPIdxSum[skipParaIdx];
                bestC = 1;
              }

              const candRank = nodeRanks.get(pos);
              if (candRank !== undefined) {
                const diagIdx = (k + 1) * stride + (pos + 1);
                const m = 1 + dpMatch[diagIdx];
                const r = candRank + dpRank[diagIdx];
                const s = inScopeParas[pos] + dpPIdxSum[diagIdx];
                if (isBetterDp(m, r, s, bestM, bestR, bestS)) {
                  bestM = m;
                  bestR = r;
                  bestS = s;
                  bestC = 2;
                }
              }

              dpMatch[idx] = bestM;
              dpRank[idx] = bestR;
              dpPIdxSum[idx] = bestS;
              dpChoice[idx] = bestC;
            }
          }

          const rootMemberIdxByNodeId = new Map(group.map((n, i) => [n.id, i]));
          const preorderAssigned = new Map<number, number>();
          let k = 0;
          let pos = 0;
          while (k < M && pos < P) {
            const choice = dpChoice[k * stride + pos];
            if (choice === 2) {
              const memberIdx = rootMemberIdxByNodeId.get(preorderNodes[k].id);
              if (memberIdx !== undefined) {
                preorderAssigned.set(memberIdx, inScopeParas[pos]);
              }
              k++;
              pos++;
            } else if (choice === 1) {
              pos++;
            } else {
              k++;
            }
          }
          if (!sameAssignment(preorderAssigned, baselineAssigned)) {
            const preorderSol = evaluateGroupAssignment(preorderAssigned, true);
            if (preorderSol && isBetterSolution(preorderSol, bestSol)) {
              bestSol = preorderSol;
              bestAssigned = preorderAssigned;
            }
          }
        }
      }

      if (isPerfectSolution(bestSol)) {
        return bestSol;
      }

      // Partition members into fixed (uncontested single candidate or no candidate) vs variable.
      interface VariableMember {
        memberIdx: number;
        domain: Array<number | null>;
        domainSet: Set<number | null>;
      }
      const fixedAssigned = new Map<number, number>();
      const variableMembers: VariableMember[] = [];
      for (let i = 0; i < group.length; i++) {
        const cands = candidatesByMember[i];
        if (cands.length === 0) continue;
        const contested = new Set<number>();
        for (let j = 0; j < group.length; j++) {
          if (j === i) continue;
          for (const other of candidatesByMember[j]) contested.add(other.pIdx);
          for (const descP of strictDescendantParasByNodeId.get(group[j].id) ?? []) {
            contested.add(descP);
          }
        }
        if (cands.length === 1 && !contested.has(cands[0].pIdx)) {
          fixedAssigned.set(i, cands[0].pIdx);
          continue;
        }
        const domain: Array<number | null> = cands.map((c) => c.pIdx);
        if (cands.every((c) => contested.has(c.pIdx))) {
          domain.push(null);
        }
        variableMembers.push({
          memberIdx: i,
          domain,
          domainSet: new Set(domain),
        });
      }
      if (variableMembers.length === 0) return bestSol;

      variableMembers.sort(
        (a, b) => a.domain.length - b.domain.length || a.memberIdx - b.memberIdx,
      );
      let searchSpaceSize = 1;
      for (const v of variableMembers) {
        searchSpaceSize *= v.domain.length;
        if (searchSpaceSize > 256) break;
      }

      let searchTruncated = false;
      if (searchSpaceSize <= 256 && searchBudget.remaining > 0) {
        const currentAssigned = new Map<number, number>(fixedAssigned);
        const usedInGroup = new Set<number>(fixedAssigned.values());
        let foundPerfect = false;
        const dfs = (vIdx: number): void => {
          if (foundPerfect) return;
          if (searchBudget.remaining <= 0) {
            searchTruncated = true;
            return;
          }
          if (vIdx === variableMembers.length) {
            if (
              sameAssignment(currentAssigned, baselineAssigned) ||
              sameAssignment(currentAssigned, bestAssigned)
            ) {
              return;
            }
            searchBudget.remaining--;
            const sol = evaluateGroupAssignment(currentAssigned, true);
            if (sol && isBetterSolution(sol, bestSol)) {
              bestSol = sol;
              bestAssigned = new Map(currentAssigned);
              if (isPerfectSolution(bestSol)) foundPerfect = true;
            }
            return;
          }
          const v = variableMembers[vIdx];
          for (const cand of v.domain) {
            if (cand !== null && usedInGroup.has(cand)) continue;
            if (cand !== null) {
              usedInGroup.add(cand);
              currentAssigned.set(v.memberIdx, cand);
            }
            dfs(vIdx + 1);
            if (cand !== null) {
              usedInGroup.delete(cand);
              currentAssigned.delete(v.memberIdx);
            }
            if (foundPerfect || searchTruncated) return;
          }
        };
        dfs(0);
      } else {
        searchTruncated = true;
        // Bounded multi-pass coordinate descent + pairwise swap for pathological large conflict sets.
        const currentAssigned = new Map<number, number>(bestAssigned);
        const currentUsedInGroup = new Set<number>(bestAssigned.values());
        let improved = true;
        while (improved && searchBudget.remaining > 0 && !isPerfectSolution(bestSol)) {
          improved = false;
          for (const v of variableMembers) {
            if (searchBudget.remaining <= 0 || isPerfectSolution(bestSol)) break;
            let prev: number | null = currentAssigned.get(v.memberIdx) ?? null;
            for (const cand of v.domain) {
              if (cand === prev) continue;
              if (cand !== null && currentUsedInGroup.has(cand)) continue;
              if (searchBudget.remaining <= 0) break;
              if (prev !== null) currentUsedInGroup.delete(prev);
              if (cand !== null) {
                currentUsedInGroup.add(cand);
                currentAssigned.set(v.memberIdx, cand);
              } else {
                currentAssigned.delete(v.memberIdx);
              }
              searchBudget.remaining--;
              const sol = evaluateGroupAssignment(currentAssigned, true);
              if (sol && isBetterSolution(sol, bestSol)) {
                bestSol = sol;
                prev = cand;
                improved = true;
                if (isPerfectSolution(bestSol)) break;
              } else {
                if (cand !== null) currentUsedInGroup.delete(cand);
                if (prev !== null) {
                  currentUsedInGroup.add(prev);
                  currentAssigned.set(v.memberIdx, prev);
                } else {
                  currentAssigned.delete(v.memberIdx);
                }
              }
            }
          }
          for (let a = 0; a < variableMembers.length; a++) {
            if (searchBudget.remaining <= 0 || isPerfectSolution(bestSol)) break;
            const vA = variableMembers[a];
            for (let b = a + 1; b < variableMembers.length; b++) {
              if (searchBudget.remaining <= 0 || isPerfectSolution(bestSol)) break;
              const vB = variableMembers[b];
              const pA: number | null = currentAssigned.get(vA.memberIdx) ?? null;
              const pB: number | null = currentAssigned.get(vB.memberIdx) ?? null;
              if (pA === pB) continue;
              if (!vA.domainSet.has(pB) || !vB.domainSet.has(pA)) continue;
              if (pB !== null) currentAssigned.set(vA.memberIdx, pB);
              else currentAssigned.delete(vA.memberIdx);
              if (pA !== null) currentAssigned.set(vB.memberIdx, pA);
              else currentAssigned.delete(vB.memberIdx);
              searchBudget.remaining--;
              const sol = evaluateGroupAssignment(currentAssigned, true);
              if (sol && isBetterSolution(sol, bestSol)) {
                bestSol = sol;
                improved = true;
              } else {
                if (pA !== null) currentAssigned.set(vA.memberIdx, pA);
                else currentAssigned.delete(vA.memberIdx);
                if (pB !== null) currentAssigned.set(vB.memberIdx, pB);
                else currentAssigned.delete(vB.memberIdx);
              }
            }
          }
        }
      }

      if (searchTruncated && bestSol.totalMatched < maxPossibleMatched) {
        return { ...bestSol, searchUncertain: true };
      }
      return bestSol;
    };

    const rootSolution = solveSiblingGroup(
      childrenByParentId.get(null) ?? [],
      { start: -1, end: Number.POSITIVE_INFINITY },
      new Set<number>(),
      new Map<number, string>(),
      { remaining: 1024 },
    );
    if (rootSolution.searchUncertain) {
      pushVolumeIssue({
        kind: "corrupt_draft",
        draft: volumeName,
        title: volumeName,
        reason: `分册「${volumeName}」存在过多同名冲突标题，大纲章节归属搜索超出精确核验上限，无法可靠确认章节完整性`,
        suggestion: "请为同名章节补充唯一编号或规范 Word 标题层级后重新检查。",
      });
      continue;
    }

    const claimedNodeIdByStart = new Map<number, string>();
    const claimedAnchorByNodeId = new Map<string, VisibleBodyParagraphInfo>();
    for (const [nodeId, pIdx] of rootSolution.assignedParaByNodeId) {
      const anchor = paragraphInfos[pIdx];
      claimedAnchorByNodeId.set(nodeId, anchor);
      claimedNodeIdByStart.set(anchor.start, nodeId);
    }
    const sectionSpanByNodeId = new Map(rootSolution.sectionSpanByNodeId);

    // Reconcile final section spans top-down against all claimed anchors (and excluded
    // outline boundaries via computeSpanEnd) so parent-child containment always holds.
    let containmentChanged = true;
    while (containmentChanged) {
      containmentChanged = false;
      const allClaimedAnchors = [...claimedAnchorByNodeId.entries()]
        .map(([nodeId, anchor]) => ({
          nodeId,
          start: anchor.start,
        }))
        .sort((a, b) => a.start - b.start);
      const enforceContainment = (
        group: readonly OutlineNode[],
        parentSpan: { start: number; end: number } | null,
      ): void => {
        for (const node of group) {
          const anchor = claimedAnchorByNodeId.get(node.id);
          let nextParentSpan = parentSpan;
          if (anchor) {
            if (
              parentSpan &&
              (anchor.start <= parentSpan.start || anchor.start >= parentSpan.end)
            ) {
              claimedAnchorByNodeId.delete(node.id);
              claimedNodeIdByStart.delete(anchor.start);
              sectionSpanByNodeId.delete(node.id);
              containmentChanged = true;
            } else {
              const existing = sectionSpanByNodeId.get(node.id)!;
              const upperBound = parentSpan
                ? Math.min(existing.end, parentSpan.end)
                : existing.end;
              const refinedEnd = computeSpanEnd(
                node,
                anchor,
                upperBound,
                allClaimedAnchors,
                claimedNodeIdByStart,
                false,
              );
              const updatedSpan = { start: anchor.start, end: refinedEnd };
              sectionSpanByNodeId.set(node.id, updatedSpan);
              nextParentSpan = updatedSpan;
            }
          }
          const children = childrenByParentId.get(node.id) ?? [];
          if (children.length > 0) {
            enforceContainment(children, nextParentSpan);
          }
        }
      };
      enforceContainment(childrenByParentId.get(null) ?? [], null);
    }

    for (const node of nodes) {
      const expected = node.expectedHeading?.trim()
        ? node.expectedHeading
        : node.title;
      const sectionSpan = sectionSpanByNodeId.get(node.id);
      const hasSection = sectionSpan !== undefined;
      const isCoverOrHeadinglessTemplate =
        node.kind === "template" &&
        !node.expectedHeading?.trim() &&
        (node.tenderSource?.ranges?.length ?? 0) > 0 &&
        (childrenByParentId.get(node.id)?.length ?? 0) === 0 &&
        paragraphInfos.length > 0 &&
        baseVolumeHasHeading(node.title) === false;
      if (!hasSection && !isCoverOrHeadinglessTemplate) {
        pushVolumeIssue({
          kind: "missing_section",
          draft: volumeName,
          nodeId: node.id,
          title: node.title,
          expectedHeading: expected,
          reason: `启用章节「${node.title}」未出现在分册「${volumeName}」中`,
          suggestion: `请在分册「${volumeName}」补齐章节「${expected}」。`,
        });
      }
      const inNodeSection = (pos: number): boolean =>
        sectionSpan ? pos >= sectionSpan.start && pos < sectionSpan.end : true;

      for (const binding of node.evidence ?? []) {
        if (binding.source === "kb") {
          const isKbMaterial = input.kbMaterialIds?.has(binding.ref) === true;
          const kbPolicy = input.kbPolicies?.get(binding.ref);
          const kbDigest = input.kbEntryDigests?.get(binding.ref);
          const mediaExp = resolveKbMediaExpectation({
            kbId: binding.ref,
            kbRecordHasFiles: input.kbRecordHasFiles,
            kbRecordMediaStates: input.kbRecordMediaStates,
            kbRecordImageHashes: input.kbRecordImageHashes,
            isAttachmentNode: node.kind === "attachment",
          });
          if (mediaExp.kbMediaError) {
            pushVolumeIssue({
              kind: "missing_evidence",
              draft: volumeName,
              nodeId: node.id,
              title: node.title,
              source: "kb",
              ref: binding.ref,
              reason: `章节「${node.title}」绑定的知识库证照「${binding.label ?? binding.ref}」无法核验原图：${mediaExp.kbMediaError}`,
              suggestion: `请检查知识库记录 ${binding.ref} 的附件图片完整性并重新挂载。`,
            });
            continue;
          }
          const { requireMedia, expectedKbHashes, kbMediaIsNoImages } = mediaExp;
          if (isKbMaterial && kbPolicy?.reuseMode === "verbatim") {
            const verbatimResult = verifyVerbatimCopyReceipt(
              ledger.kbCopies ?? [],
              volumeName,
              binding.ref,
              kbDigest,
              activeCopyRangeByName,
              profile,
              expectedKbHashes,
              inNodeSection,
            );
            if (!verbatimResult.ok) {
              emittedVerbatimKeys.add(`${volumeName}|${binding.ref}`);
              pushVolumeIssue({
                kind: "verbatim_mismatch",
                draft: volumeName,
                nodeId: node.id,
                title: node.title,
                source: "kb",
                ref: binding.ref,
                reason: `章节「${node.title}」绑定的「原文照搬」素材「${binding.label ?? binding.ref}」未通过原文核验：${verbatimResult.reason}`,
                suggestion: `请在章节「${node.title}」使用 copy_from_kb(kbId="${binding.ref}") 原文复制该素材，仅填写其中的空白或括号占位符。`,
              });
            }
            continue;
          }
          const isProseOnlyKbMaterial =
            isKbMaterial &&
            !requireMedia &&
            (input.kbRecordMediaStates
              ? kbMediaIsNoImages
              : input.kbRecordHasFiles?.get(binding.ref) !== true);
          if (isProseOnlyKbMaterial) {
            if (kbPolicy?.inclusion === "always") {
              const hasReceiptInSection = (ledger.kbCopies ?? []).some((receipt) => {
                if (
                  !receipt ||
                  typeof receipt !== "object" ||
                  receipt.draft !== volumeName ||
                  receipt.kbId !== binding.ref ||
                  receipt.status === "removed" ||
                  (kbDigest !== undefined && receipt.sourceDigest !== kbDigest)
                ) {
                  return false;
                }
                const copyRange = activeCopyRangeByName.get(`_Seal_C_${receipt.id}`);
                return (
                  isCopyRangeActiveInProfile(copyRange, excludedSpans, inNodeSection) &&
                  copyRangeHasContentInProfile(
                    copyRange,
                    profile,
                    (pos) =>
                      inNodeSection(pos) &&
                      (!sectionSpan || pos > sectionSpan.start) &&
                      !claimedNodeIdByStart.has(pos),
                  )
                );
              });
              const hasBodyContentInSection =
                sectionSpan !== undefined &&
                (paragraphInfos.some(
                  (para) =>
                    para.start > sectionSpan.start &&
                    para.start < sectionSpan.end &&
                    !claimedNodeIdByStart.has(para.start) &&
                    para.text.trim().length > 0,
                ) ||
                  activeMediaItems.some((item) => inNodeSection(item.start)));
              if (!hasReceiptInSection && !hasBodyContentInSection) {
                pushVolumeIssue({
                  kind: "missing_evidence",
                  draft: volumeName,
                  nodeId: node.id,
                  title: node.title,
                  source: "kb",
                  ref: binding.ref,
                  reason: `章节「${node.title}」绑定的「必须放入」写作素材「${binding.label ?? binding.ref}」尚未写入正文内容`,
                  suggestion: `请在章节「${node.title}」写入该写作素材的正文内容或使用 copy_from_kb 复制。`,
                });
              }
            }
            continue;
          }
          const matchingFills = activeVolumeFills.filter((fill) =>
            (fill.sources ?? []).some(
              (src) =>
                (src.recordId === binding.ref ||
                  src.materialId === binding.ref) &&
                (!requireMedia || src.media === true),
            ),
          );

          if (!requireMedia) {
            const isMatchingKbTextSource = (src: FactSource): boolean =>
              (src.recordId === binding.ref ||
                src.materialId === binding.ref) &&
              src.media !== true;
            const inSectionTextFill = matchingFills.some((fill) => {
              const bookmarkName =
                fill.sealKind === "pending"
                  ? `_Seal_P_${fill.id}`
                  : `_Seal_F_${fill.id}`;
              const range = activeRangeByName.get(bookmarkName);
              if (!range) return false;
              return (fill.sources ?? []).some(
                (src) =>
                  isMatchingKbTextSource(src) &&
                  sourceTextSatisfiedInRange(range, src, inNodeSection),
              );
            });
            if (!inSectionTextFill) {
              const elsewhere =
                sectionSpan !== undefined &&
                matchingFills.some((fill) => {
                  const bookmarkName =
                    fill.sealKind === "pending"
                      ? `_Seal_P_${fill.id}`
                      : `_Seal_F_${fill.id}`;
                  const range = activeRangeByName.get(bookmarkName);
                  if (!range) return false;
                  return (fill.sources ?? []).some(
                    (src) =>
                      isMatchingKbTextSource(src) &&
                      sourceTextSatisfiedInRange(range, src),
                  );
                });
              pushVolumeIssue({
                kind: "missing_evidence",
                draft: volumeName,
                nodeId: node.id,
                title: node.title,
                source: "kb",
                ref: binding.ref,
                reason: elsewhere
                  ? `章节「${node.title}」绑定的知识库记录「${binding.label ?? binding.ref}」未引用到该章节范围内（仅出现在其他章节）`
                  : `章节「${node.title}」绑定的知识库记录「${binding.label ?? binding.ref}」未引用到分册「${volumeName}」`,
                suggestion: `请在章节「${node.title}」写入或挂载知识库记录 ${binding.ref}。`,
              });
            }
            continue;
          }

          const { volumeByIdx: fillVolByIdx, sectionByIdx: fillSecByIdx } =
            collectKbMediaHashesForFills(
              matchingFills,
              activeRangeByName,
              activeMediaItems,
              inNodeSection,
            );
          const { volumeByIdx: copyVolByIdx, sectionByIdx: copySecByIdx } = isKbMaterial
            ? collectKbMediaHashesForCopyReceipts(
                ledger.kbCopies ?? [],
                volumeName,
                binding.ref,
                kbDigest,
                activeCopyRangeByName,
                activeMediaItems,
                profile.excludedSpans,
                inNodeSection,
              )
            : { volumeByIdx: new Map<number, string>(), sectionByIdx: new Map<number, string>() };
          const volumeKbHashes = mergeMediaHashMaps(fillVolByIdx, copyVolByIdx);
          const sectionKbHashes = mergeMediaHashMaps(fillSecByIdx, copySecByIdx);
          if (expectedKbHashes !== undefined) {
            const missingInSection = countMissingExpectedHashes(
              expectedKbHashes,
              sectionKbHashes,
            );
            if (missingInSection > 0) {
              const missingInVolume = countMissingExpectedHashes(
                expectedKbHashes,
                volumeKbHashes,
              );
              const wrongSectionOnly =
                sectionSpan !== undefined && missingInVolume === 0;
              pushVolumeIssue({
                kind: "missing_evidence",
                draft: volumeName,
                nodeId: node.id,
                title: node.title,
                source: "kb",
                ref: binding.ref,
                reason: wrongSectionOnly
                  ? `章节「${node.title}」绑定的知识库证照「${binding.label ?? binding.ref}」图片未挂载到该章节范围内（已出现在其他章节）`
                  : expectedKbHashes.length > 1
                    ? `章节「${node.title}」绑定的知识库证照「${binding.label ?? binding.ref}」尚有 ${missingInSection}/${expectedKbHashes.length} 张原图未挂载到该章节`
                    : `章节「${node.title}」绑定的知识库证照「${binding.label ?? binding.ref}」图片未挂载到分册「${volumeName}」`,
                suggestion: `请在章节「${node.title}」挂载知识库记录 ${binding.ref} 的全部原图。`,
              });
            }
          } else if (sectionKbHashes.length === 0) {
            const wrongSectionOnly =
              sectionSpan !== undefined && volumeKbHashes.length > 0;
            pushVolumeIssue({
              kind: "missing_evidence",
              draft: volumeName,
              nodeId: node.id,
              title: node.title,
              source: "kb",
              ref: binding.ref,
              reason: wrongSectionOnly
                ? `章节「${node.title}」绑定的知识库证照「${binding.label ?? binding.ref}」图片未挂载到该章节范围内（已出现在其他章节）`
                : `章节「${node.title}」绑定的知识库证照「${binding.label ?? binding.ref}」图片未挂载到分册「${volumeName}」`,
              suggestion: `请在章节「${node.title}」挂载知识库记录 ${binding.ref}。`,
            });
          }
          continue;
        }

        const state = input.materialStates?.get(binding.ref);
        if (!state || !state.exists || !state.readable) {
          pushVolumeIssue({
            kind: "missing_material_file",
            draft: volumeName,
            nodeId: node.id,
            title: node.title,
            source: "material",
            ref: binding.ref,
            reason:
              state?.error ??
              `章节「${node.title}」绑定的上传材料文件缺失或不可读：${binding.ref}`,
            suggestion: "请在大纲编辑器重新上传该材料或更换绑定记录。",
          });
          continue;
        }
        if (state.missingPages && state.missingPages.length > 0) {
          pushVolumeIssue({
            kind: "missing_material_file",
            draft: volumeName,
            nodeId: node.id,
            title: node.title,
            source: "material",
            ref: binding.ref,
            reason: `章节「${node.title}」绑定的渲染页缺失或不可读：${state.missingPages.join("、")}`,
            suggestion: "请重新上传材料以重新生成渲染页。",
          });
          continue;
        }

        const expectedHashes = state.expectedImageHashes ?? [];
        if (expectedHashes.length > 0) {
          const sectionMediaHashes = activeMediaItems
            .filter((item) => inNodeSection(item.start))
            .map((item) => item.hash);
          const missingCount = countMissingExpectedHashes(
            expectedHashes,
            sectionMediaHashes,
          );
          if (missingCount > 0) {
            const volumeMissing = countMissingExpectedHashes(
              expectedHashes,
              activeMediaItems.map((item) => item.hash),
            );
            const wrongSectionOnly =
              sectionSpan !== undefined && volumeMissing === 0;
            pushVolumeIssue({
              kind: "missing_evidence",
              draft: volumeName,
              nodeId: node.id,
              title: node.title,
              source: "material",
              ref: binding.ref,
              reason: wrongSectionOnly
                ? `章节「${node.title}」绑定的上传材料「${binding.label ?? binding.ref}」图片未挂载到该章节范围内（已出现在其他章节）`
                : expectedHashes.length > 1
                  ? `章节「${node.title}」绑定的上传材料「${binding.label ?? binding.ref}」尚有 ${missingCount}/${expectedHashes.length} 页未挂载到分册「${volumeName}」`
                  : `章节「${node.title}」绑定的上传材料「${binding.label ?? binding.ref}」尚未挂载到分册「${volumeName}」`,
              suggestion: `请将该材料${binding.renderedPages?.length ? "全部渲染页" : "图片"}插入章节「${node.title}」。`,
            });
          }
        } else if (state.kind === "pdf") {
          pushVolumeIssue({
            kind: "missing_evidence",
            draft: volumeName,
            nodeId: node.id,
            title: node.title,
            source: "material",
            ref: binding.ref,
            reason: `章节「${node.title}」绑定的 PDF 材料「${binding.label ?? binding.ref}」缺少已渲染图片页`,
            suggestion: "请在大纲编辑器重新上传该 PDF 生成渲染页后挂载。",
          });
        } else {
          const quotePrefix = `{{quote:${binding.ref}|`;
          const matchingQuoteFills = activeVolumeFills.filter((fill) =>
            (fill.sources ?? []).some((src) =>
              src.reference.startsWith(quotePrefix),
            ),
          );
          const quotedInSection = matchingQuoteFills.some((fill) => {
            const bookmarkName =
              fill.sealKind === "pending"
                ? `_Seal_P_${fill.id}`
                : `_Seal_F_${fill.id}`;
            const range = activeRangeByName.get(bookmarkName);
            if (!range) return false;
            return (fill.sources ?? []).some(
              (src) =>
                src.reference.startsWith(quotePrefix) &&
                sourceTextSatisfiedInRange(range, src, inNodeSection),
            );
          });
          if (!quotedInSection) {
            const wrongSectionOnly =
              sectionSpan !== undefined &&
              matchingQuoteFills.some((fill) => {
                const bookmarkName =
                  fill.sealKind === "pending"
                    ? `_Seal_P_${fill.id}`
                    : `_Seal_F_${fill.id}`;
                const range = activeRangeByName.get(bookmarkName);
                if (!range) return false;
                return (fill.sources ?? []).some(
                  (src) =>
                    src.reference.startsWith(quotePrefix) &&
                    sourceTextSatisfiedInRange(range, src),
                );
              });
            pushVolumeIssue({
              kind: "missing_evidence",
              draft: volumeName,
              nodeId: node.id,
              title: node.title,
              source: "material",
              ref: binding.ref,
              reason: wrongSectionOnly
                ? `章节「${node.title}」绑定的材料「${binding.label ?? binding.ref}」原文引用未落在该章节范围内（仅出现在其他章节）`
                : `章节「${node.title}」绑定的材料「${binding.label ?? binding.ref}」尚未通过原文引用写入分册「${volumeName}」`,
              suggestion: `请使用 {{quote:${binding.ref}|<原文片段>}} 将该材料内容写入章节「${node.title}」。`,
            });
          }
        }
      }
    }
    }
  }

  await collectVerbatimReceiptIssues({
    receipts,
    drafts,
    draftParts: input.draftParts,
    ledger,
    loadedVolumes: loadedVolumeByName,
    emittedVerbatimKeys,
    kbPolicies: input.kbPolicies,
    kbEntryDigests: input.kbEntryDigests,
    kbRecordHasFiles: input.kbRecordHasFiles,
    kbRecordMediaStates: input.kbRecordMediaStates,
    kbRecordImageHashes: input.kbRecordImageHashes,
    issues,
  });

  return issues;
}

