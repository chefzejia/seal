import {
  type OutlineDocument,
  type OutlineEvidenceBinding,
  type OutlineNode,
  type OutlineNodeKind,
  type OutlineRange,
  type OutlineState,
  type OutlineTenderSource,
  type OutlineValidationError,
  type OutlineVolume,
} from "./outline-types.js";

const VOLUME_NAME_RE = /^[\p{L}\p{N}_ -]{1,100}$/u;
const NODE_ID_RE = /^[\p{L}\p{N}_-]{1,80}$/u;
export const KB_ID_RE = /^[\p{L}\p{N}-]+$/u;
const ALLOWED_NODE_KINDS = new Set<OutlineNodeKind>([
  "template",
  "authored",
  "attachment",
]);
const ALLOWED_ROOT_KEYS = new Set([
  "format",
  "volumes",
  "nodes",
  "updatedAt",
  "updatedBy",
]);
const ALLOWED_VOLUME_KEYS = new Set(["name", "tender", "ranges", "note"]);
const ALLOWED_NODE_KEYS = new Set([
  "id",
  "volume",
  "parentId",
  "level",
  "number",
  "title",
  "kind",
  "included",
  "optional",
  "lockedTemplate",
  "tenderSource",
  "requirementIds",
  "evidence",
  "materialMissing",
  "materialNote",
  "note",
  "expectedHeading",
]);
const ALLOWED_EVIDENCE_KEYS = new Set([
  "source",
  "ref",
  "label",
  "thirdPartyHolder",
  "renderedPages",
]);
const FORBIDDEN_CONFIRM_KEYS = new Set([
  "confirmed",
  "confirmedAt",
  "authorization",
  "approved",
  "lockedBy",
  "verified",
  "verifiedAt",
  "verifiedFields",
]);

export function isPlainObject(value: unknown): value is Record<string, unknown> {
  return !!value && typeof value === "object" && !Array.isArray(value);
}

export function isForbiddenKey(key: string): boolean {
  return FORBIDDEN_CONFIRM_KEYS.has(key) || key.startsWith("__seal");
}

function checkAllowedKeys(
  raw: Record<string, unknown>,
  allowed: ReadonlySet<string>,
  prefix: string,
  errors: OutlineValidationError[],
  nodeId?: string,
): void {
  for (const key of Object.keys(raw)) {
    if (isForbiddenKey(key)) {
      errors.push({
        ...(nodeId ? { id: nodeId } : {}),
        field: prefix ? `${prefix}.${key}` : key,
        reason: `大纲禁止设置确认或核实字段：${key}`,
        action: `请移除 ${key}；大纲确认与资料核实只能由人在工作台界面操作。`,
      });
    } else if (!allowed.has(key)) {
      errors.push({
        ...(nodeId ? { id: nodeId } : {}),
        field: prefix ? `${prefix}.${key}` : key,
        reason: `大纲包含不支持的字段：${key}`,
        action: `允许字段：${[...allowed].join("、")}。`,
      });
    }
  }
}

function isSafeRelativePath(value: unknown): value is string {
  if (typeof value !== "string" || !value.trim()) return false;
  if (
    value.startsWith("/") ||
    /^[A-Za-z]:/.test(value) ||
    value.includes("\\") ||
    value.includes("\0")
  ) {
    return false;
  }
  const segments = value.split("/");
  return (
    segments.length > 0 &&
    segments.every((segment) => segment !== "" && segment !== "." && segment !== "..")
  );
}

export function isSafeMaterialPath(value: unknown): value is string {
  if (!isSafeRelativePath(value)) return false;
  const segments = value.split("/");
  return segments[0] === "materials" && segments.length >= 2;
}

function validateRanges(
  rawRanges: unknown,
  fieldPrefix: string,
  errors: OutlineValidationError[],
  nodeId?: string,
): OutlineRange[] | undefined {
  if (rawRanges === undefined) return undefined;
  if (!Array.isArray(rawRanges)) {
    errors.push({
      ...(nodeId ? { id: nodeId } : {}),
      field: fieldPrefix,
      reason: `${fieldPrefix} 必须是区间数组`,
      action: "请传入 [{ from, to }] 区间数组。",
    });
    return undefined;
  }
  const ranges: OutlineRange[] = [];
  for (const [index, entry] of rawRanges.entries()) {
    if (!isPlainObject(entry)) {
      errors.push({
        ...(nodeId ? { id: nodeId } : {}),
        field: `${fieldPrefix}[${index}]`,
        reason: "区间项必须是对象",
        action: "请传入 { from, to } 对象。",
      });
      continue;
    }
    checkAllowedKeys(
      entry,
      new Set(["from", "to"]),
      `${fieldPrefix}[${index}]`,
      errors,
      nodeId,
    );
    if (
      typeof entry.from !== "string" ||
      !entry.from.trim() ||
      typeof entry.to !== "string" ||
      !entry.to.trim()
    ) {
      errors.push({
        ...(nodeId ? { id: nodeId } : {}),
        field: `${fieldPrefix}[${index}]`,
        reason: "区间项必须包含非空 from 与 to",
        action: "请填写有效的起始与结束块地址。",
      });
      continue;
    }
    ranges.push({ from: entry.from, to: entry.to });
  }
  return ranges;
}

function validateEvidenceBinding(
  raw: unknown,
  fieldPrefix: string,
  errors: OutlineValidationError[],
  nodeId: string,
): OutlineEvidenceBinding | null {
  if (!isPlainObject(raw)) {
    errors.push({
      id: nodeId,
      field: fieldPrefix,
      reason: "证据绑定项必须是对象",
      action: "请传入 { source: 'kb' | 'material', ref }。",
    });
    return null;
  }
  const beforeCount = errors.length;
  checkAllowedKeys(raw, ALLOWED_EVIDENCE_KEYS, fieldPrefix, errors, nodeId);
  if (raw.source !== "kb" && raw.source !== "material") {
    errors.push({
      id: nodeId,
      field: `${fieldPrefix}.source`,
      reason: "证据来源 source 必须为 kb 或 material",
      action: "请将 source 设为 kb 或 material。",
    });
  }
  if (typeof raw.ref !== "string" || !raw.ref.trim()) {
    errors.push({
      id: nodeId,
      field: `${fieldPrefix}.ref`,
      reason: "证据引用 ref 不能为空",
      action: "请提供知识库记录 ID 或 materials/ 相对路径。",
    });
  } else if (raw.source === "kb" && !KB_ID_RE.test(raw.ref)) {
    errors.push({
      id: nodeId,
      field: `${fieldPrefix}.ref`,
      reason: `知识库证据 ID 格式无效：${raw.ref}`,
      action: "请使用合法的知识库记录 ID。",
    });
  } else if (raw.source === "material" && !isSafeMaterialPath(raw.ref)) {
    errors.push({
      id: nodeId,
      field: `${fieldPrefix}.ref`,
      reason: `项目材料路径必须严格位于 materials/ 下：${raw.ref}`,
      action: "请使用 materials/... 相对路径，禁止包含 ..、反斜杠或绝对路径。",
    });
  }
  if (raw.label !== undefined && typeof raw.label !== "string") {
    errors.push({
      id: nodeId,
      field: `${fieldPrefix}.label`,
      reason: "证据标签 label 必须为字符串",
      action: "请提供字符串 label 或省略该字段。",
    });
  }
  if (
    raw.thirdPartyHolder !== undefined &&
    (typeof raw.thirdPartyHolder !== "string" || !raw.thirdPartyHolder.trim())
  ) {
    errors.push({
      id: nodeId,
      field: `${fieldPrefix}.thirdPartyHolder`,
      reason: "thirdPartyHolder 必须是非空字符串",
      action: "请提供持证方名称或省略该字段。",
    });
  }
  if (raw.renderedPages !== undefined) {
    if (raw.source === "kb") {
      errors.push({
        id: nodeId,
        field: `${fieldPrefix}.renderedPages`,
        reason: "kb 类型证据不支持 renderedPages",
        action: "请移除 renderedPages。",
      });
    } else if (
      !Array.isArray(raw.renderedPages) ||
      raw.renderedPages.some((page) => !isSafeMaterialPath(page))
    ) {
      errors.push({
        id: nodeId,
        field: `${fieldPrefix}.renderedPages`,
        reason: "renderedPages 每项必须严格位于 materials/ 下",
        action: "请提供合法的 materials/... 图片相对路径数组。",
      });
    }
  }
  if (errors.length > beforeCount) return null;
  return {
    source: raw.source as "kb" | "material",
    ref: raw.ref as string,
    ...(raw.label !== undefined ? { label: raw.label as string } : {}),
    ...(raw.thirdPartyHolder !== undefined
      ? { thirdPartyHolder: raw.thirdPartyHolder as string }
      : {}),
    ...(raw.renderedPages !== undefined
      ? { renderedPages: [...(raw.renderedPages as string[])] }
      : {}),
  };
}

function validateVolume(
  raw: unknown,
  index: number,
  seenNames: Set<string>,
  errors: OutlineValidationError[],
): OutlineVolume | null {
  const prefix = `volumes[${index}]`;
  if (!isPlainObject(raw)) {
    errors.push({
      field: prefix,
      reason: "分册定义必须是对象",
      action: "请提供包含 name 的分册对象。",
    });
    return null;
  }
  const beforeCount = errors.length;
  checkAllowedKeys(raw, ALLOWED_VOLUME_KEYS, prefix, errors);
  if (typeof raw.name !== "string" || !VOLUME_NAME_RE.test(raw.name)) {
    errors.push({
      field: `${prefix}.name`,
      reason: "分册名称无效；请使用 1–100 位字母、数字、空格、下划线或连字符",
      action: "请修正分册名称。",
    });
  } else if (seenNames.has(raw.name)) {
    errors.push({
      field: `${prefix}.name`,
      reason: `分册名称重复：${raw.name}`,
      action: "请确保每个分册名称唯一。",
    });
  } else {
    seenNames.add(raw.name);
  }
  if (raw.tender !== undefined && !isSafeRelativePath(raw.tender)) {
    errors.push({
      field: `${prefix}.tender`,
      reason: "分册 tender 必须为项目内安全相对路径",
      action: "请提供如 tender/1.docx 的项目内相对路径。",
    });
  }
  const ranges = validateRanges(raw.ranges, `${prefix}.ranges`, errors);
  if (raw.note !== undefined && typeof raw.note !== "string") {
    errors.push({
      field: `${prefix}.note`,
      reason: "分册 note 必须为字符串",
      action: "请提供字符串 note 或省略。",
    });
  }
  if (errors.length > beforeCount) return null;
  return {
    name: raw.name as string,
    ...(raw.tender !== undefined ? { tender: raw.tender as string } : {}),
    ...(ranges !== undefined ? { ranges } : {}),
    ...(raw.note !== undefined ? { note: raw.note as string } : {}),
  };
}

function validateNode(
  raw: unknown,
  index: number,
  seenIds: Set<string>,
  volumeNames: ReadonlySet<string>,
  errors: OutlineValidationError[],
): OutlineNode | null {
  const prefix = `nodes[${index}]`;
  if (!isPlainObject(raw)) {
    errors.push({
      field: prefix,
      reason: "大纲节点必须是对象",
      action: "请提供合法的大纲节点对象。",
    });
    return null;
  }
  const beforeCount = errors.length;
  const idHint =
    typeof raw.id === "string" && raw.id.trim() ? raw.id : `#${index}`;
  checkAllowedKeys(raw, ALLOWED_NODE_KEYS, prefix, errors, idHint);

  if (typeof raw.id !== "string" || !NODE_ID_RE.test(raw.id)) {
    errors.push({
      id: idHint,
      field: `${prefix}.id`,
      reason: "节点 id 无效；须为 1–80 位字母、数字、下划线或连字符",
      action: "请提供合法且唯一的节点 id。",
    });
  } else if (seenIds.has(raw.id)) {
    errors.push({
      id: raw.id,
      field: `${prefix}.id`,
      reason: `节点 id 重复：${raw.id}`,
      action: "请确保所有大纲节点 id 唯一。",
    });
  } else {
    seenIds.add(raw.id);
  }

  if (typeof raw.volume !== "string" || !volumeNames.has(raw.volume)) {
    errors.push({
      id: idHint,
      field: `${prefix}.volume`,
      reason: `节点所属分册不存在：${String(raw.volume ?? "")}`,
      action: "请确保节点 volume 属于 volumes 列表中的分册名称。",
    });
  }

  if (
    raw.parentId !== null &&
    (typeof raw.parentId !== "string" || !raw.parentId.trim())
  ) {
    errors.push({
      id: idHint,
      field: `${prefix}.parentId`,
      reason: "parentId 必须为 null 或非空父节点 id",
      action: "顶层节点请传 null，子节点请传同分册已有父节点的 id。",
    });
  }

  if (
    typeof raw.level !== "number" ||
    !Number.isInteger(raw.level) ||
    raw.level < 1 ||
    raw.level > 6
  ) {
    errors.push({
      id: idHint,
      field: `${prefix}.level`,
      reason: "节点层级 level 必须为 1–6 的整数",
      action: "请将 level 设为 1 到 6 之间的整数。",
    });
  }

  if (typeof raw.title !== "string" || !raw.title.trim()) {
    errors.push({
      id: idHint,
      field: `${prefix}.title`,
      reason: "节点标题 title 不能为空",
      action: "请填写非空章节标题 title。",
    });
  }

  if (
    typeof raw.kind !== "string" ||
    !ALLOWED_NODE_KINDS.has(raw.kind as OutlineNodeKind)
  ) {
    errors.push({
      id: idHint,
      field: `${prefix}.kind`,
      reason: "节点类型 kind 必须为 template、authored 或 attachment",
      action: "请将 kind 设为 template、authored 或 attachment。",
    });
  }

  if (typeof raw.included !== "boolean") {
    errors.push({
      id: idHint,
      field: `${prefix}.included`,
      reason: "节点 included 必须为布尔值",
      action: "请将 included 设为 true 或 false。",
    });
  }

  for (const flagName of [
    "optional",
    "lockedTemplate",
    "materialMissing",
  ] as const) {
    if (raw[flagName] !== undefined && typeof raw[flagName] !== "boolean") {
      errors.push({
        id: idHint,
        field: `${prefix}.${flagName}`,
        reason: `${flagName} 必须为布尔值`,
        action: `请将 ${flagName} 设为布尔值或省略。`,
      });
    }
  }

  for (const textName of [
    "number",
    "materialNote",
    "note",
  ] as const) {
    if (raw[textName] !== undefined && typeof raw[textName] !== "string") {
      errors.push({
        id: idHint,
        field: `${prefix}.${textName}`,
        reason: `${textName} 必须为字符串`,
        action: `请将 ${textName} 设为字符串或省略。`,
      });
    }
  }

  if (
    raw.expectedHeading !== undefined &&
    (typeof raw.expectedHeading !== "string" || !raw.expectedHeading.trim())
  ) {
    errors.push({
      id: idHint,
      field: `${prefix}.expectedHeading`,
      reason: "expectedHeading 必须为非空字符串",
      action: "请提供非空 expectedHeading 或省略该字段。",
    });
  }

  let tenderSource: OutlineTenderSource | undefined;
  if (raw.tenderSource !== undefined) {
    if (!isPlainObject(raw.tenderSource)) {
      errors.push({
        id: idHint,
        field: `${prefix}.tenderSource`,
        reason: "tenderSource 必须是对象",
        action: "请提供 { file, ranges }。",
      });
    } else {
      checkAllowedKeys(
        raw.tenderSource,
        new Set(["file", "ranges"]),
        `${prefix}.tenderSource`,
        errors,
        idHint,
      );
      if (!isSafeRelativePath(raw.tenderSource.file)) {
        errors.push({
          id: idHint,
          field: `${prefix}.tenderSource.file`,
          reason: "tenderSource.file 必须为项目内安全相对路径",
          action: "请填写项目登记的招标副本相对路径。",
        });
      }
      const ranges = validateRanges(
        raw.tenderSource.ranges,
        `${prefix}.tenderSource.ranges`,
        errors,
        idHint,
      );
      if (ranges !== undefined && isSafeRelativePath(raw.tenderSource.file)) {
        tenderSource = { file: raw.tenderSource.file, ranges };
      }
    }
  }

  let requirementIds: string[] | undefined;
  if (raw.requirementIds !== undefined) {
    if (
      !Array.isArray(raw.requirementIds) ||
      raw.requirementIds.some(
        (reqId) => typeof reqId !== "string" || !reqId.trim(),
      )
    ) {
      errors.push({
        id: idHint,
        field: `${prefix}.requirementIds`,
        reason: "requirementIds 必须为非空字符串数组",
        action: "请传入关联招标要求 ID 数组或省略。",
      });
    } else {
      requirementIds = [...(raw.requirementIds as string[])];
    }
  }

  let evidence: OutlineEvidenceBinding[] | undefined;
  if (raw.evidence !== undefined) {
    if (!Array.isArray(raw.evidence)) {
      errors.push({
        id: idHint,
        field: `${prefix}.evidence`,
        reason: "evidence 必须为数组",
        action: "请提供证据绑定数组或省略。",
      });
    } else {
      evidence = [];
      for (const [evIndex, item] of raw.evidence.entries()) {
        const parsed = validateEvidenceBinding(
          item,
          `${prefix}.evidence[${evIndex}]`,
          errors,
          idHint,
        );
        if (parsed) evidence.push(parsed);
      }
    }
  }

  if (errors.length > beforeCount) return null;
  return {
    id: raw.id as string,
    volume: raw.volume as string,
    parentId: raw.parentId as string | null,
    level: raw.level as number,
    ...(raw.number !== undefined ? { number: raw.number as string } : {}),
    title: raw.title as string,
    kind: raw.kind as OutlineNodeKind,
    included: raw.included as boolean,
    ...(raw.optional !== undefined ? { optional: raw.optional as boolean } : {}),
    ...(raw.lockedTemplate !== undefined
      ? { lockedTemplate: raw.lockedTemplate as boolean }
      : {}),
    ...(tenderSource !== undefined ? { tenderSource } : {}),
    ...(requirementIds !== undefined ? { requirementIds } : {}),
    ...(evidence !== undefined ? { evidence } : {}),
    ...(raw.materialMissing !== undefined
      ? { materialMissing: raw.materialMissing as boolean }
      : {}),
    ...(raw.materialNote !== undefined
      ? { materialNote: raw.materialNote as string }
      : {}),
    ...(raw.note !== undefined ? { note: raw.note as string } : {}),
    ...(raw.expectedHeading !== undefined
      ? { expectedHeading: raw.expectedHeading as string }
      : {}),
  };
}

/** Validate an arbitrary value against the strict seal-outline-1 schema and tree invariants. */
export function validateOutlineInput(raw: unknown): {
  outline: OutlineDocument | null;
  errors: OutlineValidationError[];
} {
  const errors: OutlineValidationError[] = [];
  if (!isPlainObject(raw)) {
    return {
      outline: null,
      errors: [
        {
          field: "outline",
          reason: "大纲必须为 JSON 对象",
          action: "请传入包含 format、volumes 与 nodes 的大纲对象。",
        },
      ],
    };
  }
  checkAllowedKeys(raw, ALLOWED_ROOT_KEYS, "", errors);
  if (raw.format !== "seal-outline-1") {
    errors.push({
      field: "format",
      reason: "大纲格式标识必须为 seal-outline-1",
      action: "请将 format 设为 seal-outline-1。",
    });
  }
  if (raw.updatedAt !== undefined && typeof raw.updatedAt !== "string") {
    errors.push({
      field: "updatedAt",
      reason: "updatedAt 必须为字符串",
      action: "请传入 ISO 时间字符串或省略。",
    });
  }
  if (
    raw.updatedBy !== undefined &&
    raw.updatedBy !== "agent" &&
    raw.updatedBy !== "human"
  ) {
    errors.push({
      field: "updatedBy",
      reason: "updatedBy 必须为 agent 或 human",
      action: "请将 updatedBy 设为 agent 或 human，或省略。",
    });
  }

  const volumes: OutlineVolume[] = [];
  const seenVolumes = new Set<string>();
  if (!Array.isArray(raw.volumes)) {
    errors.push({
      field: "volumes",
      reason: "volumes 必须为分册数组",
      action: "请传入分册数组。",
    });
  } else {
    for (const [index, entry] of raw.volumes.entries()) {
      const parsed = validateVolume(entry, index, seenVolumes, errors);
      if (parsed) volumes.push(parsed);
    }
  }

  const nodes: OutlineNode[] = [];
  const seenIds = new Set<string>();
  if (!Array.isArray(raw.nodes)) {
    errors.push({
      field: "nodes",
      reason: "nodes 必须为节点数组",
      action: "请传入大纲节点数组。",
    });
  } else {
    for (const [index, entry] of raw.nodes.entries()) {
      const parsed = validateNode(entry, index, seenIds, seenVolumes, errors);
      if (parsed) nodes.push(parsed);
    }
  }

  if (errors.length === 0) {
    const nodeById = new Map(nodes.map((node) => [node.id, node]));
    for (const node of nodes) {
      if (node.parentId === null) continue;
      const parent = nodeById.get(node.parentId);
      if (!parent) {
        errors.push({
          id: node.id,
          field: "parentId",
          reason: `父节点不存在：${node.parentId}`,
          action: "请将 parentId 指向同分册已有节点 id 或 null。",
        });
      } else if (parent.volume !== node.volume) {
        errors.push({
          id: node.id,
          field: "parentId",
          reason: `父节点 ${node.parentId} 不在分册「${node.volume}」内`,
          action: "父子节点必须属于同一分册。",
        });
      }
    }
    const state = new Map<string, "visiting" | "done">();
    for (const node of nodes) {
      if (state.get(node.id) === "done") continue;
      const pathIds = new Set<string>();
      let current: OutlineNode | undefined = node;
      while (current && state.get(current.id) !== "done") {
        if (pathIds.has(current.id)) {
          errors.push({
            id: current.id,
            field: "parentId",
            reason: `节点存在循环父子引用：${current.id}`,
            action: "请修复大纲树 parentId 循环引用。",
          });
          break;
        }
        pathIds.add(current.id);
        state.set(current.id, "visiting");
        current =
          current.parentId !== null ? nodeById.get(current.parentId) : undefined;
      }
      for (const visitedId of pathIds) state.set(visitedId, "done");
    }
  }

  if (errors.length > 0) return { outline: null, errors };
  return {
    outline: {
      format: "seal-outline-1",
      volumes,
      nodes,
      ...(raw.updatedAt !== undefined
        ? { updatedAt: raw.updatedAt as string }
        : {}),
      ...(raw.updatedBy !== undefined
        ? { updatedBy: raw.updatedBy as "agent" | "human" }
        : {}),
    },
    errors: [],
  };
}

export function assertValidOutline(raw: unknown): OutlineDocument {
  const validated = validateOutlineInput(raw);
  if (!validated.outline) {
    throw new Error(validated.errors[0]?.reason ?? "大纲校验失败");
  }
  return validated.outline;
}

/** Shared read schema; outline save and patch validate through the same rules. */
export function parseOutline(text: string): OutlineState {
  try {
    const parsed: unknown = JSON.parse(text);
    const validated = validateOutlineInput(parsed);
    if (!validated.outline) {
      return {
        kind: "error",
        reason: validated.errors[0]?.reason ?? "大纲格式无效",
      };
    }
    return { kind: "value", outline: validated.outline };
  } catch (error) {
    return {
      kind: "error",
      reason: error instanceof Error ? error.message : String(error),
    };
  }
}
