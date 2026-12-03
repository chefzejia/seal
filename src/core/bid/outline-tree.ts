import { assertValidOutline, isForbiddenKey, isPlainObject } from "./outline-schema.js";
import type {
  OutlineDocument,
  OutlineNode,
  OutlinePatch,
  OutlineVolume,
} from "./outline-types.js";

function collectSubtreeIds(nodes: readonly OutlineNode[], rootId: string): Set<string> {
  const childrenByParent = new Map<string, string[]>();
  for (const node of nodes) {
    if (node.parentId !== null) {
      const list = childrenByParent.get(node.parentId) ?? [];
      list.push(node.id);
      childrenByParent.set(node.parentId, list);
    }
  }
  const result = new Set<string>();
  const stack = [rootId];
  while (stack.length > 0) {
    const id = stack.pop()!;
    if (result.has(id)) continue;
    result.add(id);
    const children = childrenByParent.get(id) ?? [];
    for (let i = children.length - 1; i >= 0; i--) {
      stack.push(children[i]);
    }
  }
  return result;
}

function insertNodeAtPreorderSlot(
  nodes: readonly OutlineNode[],
  newNode: OutlineNode,
  afterNodeId?: string,
): OutlineNode[] {
  const next = [...nodes];
  if (afterNodeId !== undefined) {
    const anchorIndex = next.findIndex((item) => item.id === afterNodeId);
    if (anchorIndex < 0) throw new Error(`指定锚点节点不存在：${afterNodeId}`);
    if (newNode.parentId === afterNodeId) {
      next.splice(anchorIndex + 1, 0, newNode);
      return next;
    }
    const anchorSubtree = collectSubtreeIds(next, afterNodeId);
    let insertAt = anchorIndex + 1;
    while (insertAt < next.length && anchorSubtree.has(next[insertAt].id)) {
      insertAt++;
    }
    next.splice(insertAt, 0, newNode);
    return next;
  }
  if (newNode.parentId !== null) {
    const parentIndex = next.findIndex((item) => item.id === newNode.parentId);
    if (parentIndex < 0) {
      throw new Error(`父节点不存在：${newNode.parentId}`);
    }
    const parentSubtree = collectSubtreeIds(next, newNode.parentId);
    let insertAt = parentIndex + 1;
    while (insertAt < next.length && parentSubtree.has(next[insertAt].id)) {
      insertAt++;
    }
    next.splice(insertAt, 0, newNode);
    return next;
  }
  let lastVolumeIndex = -1;
  for (let i = 0; i < next.length; i++) {
    if (next[i].volume === newNode.volume) lastVolumeIndex = i;
  }
  if (lastVolumeIndex >= 0) {
    next.splice(lastVolumeIndex + 1, 0, newNode);
  } else {
    next.push(newNode);
  }
  return next;
}

function withTimestamp(
  outline: OutlineDocument,
  meta?: { updatedAt?: string; updatedBy?: "agent" | "human" },
): OutlineDocument {
  return {
    format: "seal-outline-1",
    volumes: outline.volumes.map((vol) => ({
      ...vol,
      ...(vol.ranges ? { ranges: vol.ranges.map((r) => ({ ...r })) } : {}),
    })),
    nodes: outline.nodes.map((node) => ({
      ...node,
      ...(node.tenderSource
        ? {
            tenderSource: {
              file: node.tenderSource.file,
              ranges: node.tenderSource.ranges.map((r) => ({ ...r })),
            },
          }
        : {}),
      ...(node.requirementIds ? { requirementIds: [...node.requirementIds] } : {}),
      ...(node.evidence
        ? {
            evidence: node.evidence.map((item) => ({
              ...item,
              ...(item.renderedPages
                ? { renderedPages: [...item.renderedPages] }
                : {}),
            })),
          }
        : {}),
    })),
    ...(meta?.updatedAt !== undefined
      ? { updatedAt: meta.updatedAt }
      : outline.updatedAt !== undefined
        ? { updatedAt: outline.updatedAt }
        : {}),
    ...(meta?.updatedBy !== undefined
      ? { updatedBy: meta.updatedBy }
      : outline.updatedBy !== undefined
        ? { updatedBy: outline.updatedBy }
        : {}),
  };
}

/** Add a new node after an optional sibling/parent slot without mutating the input outline. */
export function addOutlineNode(
  outline: OutlineDocument,
  nodeInput: OutlineNode,
  options?: {
    afterNodeId?: string;
    parentId?: string | null;
    updatedAt?: string;
    updatedBy?: "agent" | "human";
  },
): OutlineDocument {
  const base = withTimestamp(outline, options);
  if (base.nodes.some((item) => item.id === nodeInput.id)) {
    throw new Error(`节点 id 已存在：${nodeInput.id}`);
  }
  const candidateNode: OutlineNode = {
    ...nodeInput,
    parentId:
      options?.parentId !== undefined ? options.parentId : nodeInput.parentId,
  };
  const nextNodes = insertNodeAtPreorderSlot(
    base.nodes,
    candidateNode,
    options?.afterNodeId,
  );
  return assertValidOutline({ ...base, nodes: nextNodes });
}

/**
 * Enforce that every non-optional lockedTemplate node in `previous` remains present in `next`
 * with lockedTemplate === true, !optional, included === true, and unchanged title, volume, and kind.
 */
export function assertLockedTemplateTransitions(
  previous: OutlineDocument | null | undefined,
  next: OutlineDocument,
): void {
  if (!previous) return;
  const nextById = new Map(next.nodes.map((node) => [node.id, node]));
  for (const prev of previous.nodes) {
    if (prev.lockedTemplate !== true || prev.optional) continue;
    const nextNode = nextById.get(prev.id);
    if (!nextNode) {
      throw new Error(`已锁定的固定格式节点「${prev.title}」不能删除`);
    }
    if (nextNode.lockedTemplate !== true) {
      throw new Error(
        `已锁定的固定格式节点「${prev.title}」不能解除或省略 lockedTemplate 锁定`,
      );
    }
    if (nextNode.optional) {
      throw new Error(
        `已锁定的固定格式节点「${prev.title}」不能设为可选（optional）`,
      );
    }
    if (nextNode.included !== true) {
      throw new Error(
        `非可选的已锁定固定格式节点「${prev.title}」不能取消启用`,
      );
    }
    if (nextNode.title !== prev.title) {
      throw new Error(`已锁定的固定格式节点「${prev.title}」不能修改标题`);
    }
    if (nextNode.volume !== prev.volume) {
      throw new Error(`已锁定的固定格式节点「${prev.title}」不能修改所属分册`);
    }
    if (nextNode.kind !== prev.kind) {
      throw new Error(`已锁定的固定格式节点「${prev.title}」不能修改节点类型`);
    }
  }
}

/** Update fields of an existing node while enforcing non-optional lockedTemplate guards. */
export function updateOutlineNode(
  outline: OutlineDocument,
  id: string,
  patch: Partial<OutlineNode>,
  meta?: { updatedAt?: string; updatedBy?: "agent" | "human" },
): OutlineDocument {
  if (!isPlainObject(patch)) throw new Error("节点更新参数必须是对象");
  for (const key of Object.keys(patch)) {
    if (isForbiddenKey(key)) {
      throw new Error(`大纲禁止设置确认或核实字段：${key}`);
    }
  }
  const base = withTimestamp(outline, meta);
  const index = base.nodes.findIndex((item) => item.id === id);
  if (index < 0) throw new Error(`节点不存在：${id}`);
  const existing = base.nodes[index];
  if (patch.id !== undefined && patch.id !== existing.id) {
    throw new Error("不支持通过 updateOutlineNode 修改节点 id");
  }

  const merged: Record<string, unknown> = { ...existing };
  for (const [key, value] of Object.entries(patch)) {
    if (value === undefined) {
      delete merged[key];
    } else {
      merged[key] = value;
    }
  }
  base.nodes[index] = merged as unknown as OutlineNode;
  const validated = assertValidOutline(base);
  assertLockedTemplateTransitions(outline, validated);
  return validated;
}

/** Delete a node and its entire subtree; rejects if any node in the subtree is lockedTemplate && !optional. */
export function deleteOutlineNode(
  outline: OutlineDocument,
  id: string,
  meta?: { updatedAt?: string; updatedBy?: "agent" | "human" },
): OutlineDocument {
  const base = withTimestamp(outline, meta);
  if (!base.nodes.some((item) => item.id === id)) {
    throw new Error(`节点不存在：${id}`);
  }
  const subtreeIds = collectSubtreeIds(base.nodes, id);
  const validated = assertValidOutline({
    ...base,
    nodes: base.nodes.filter((item) => !subtreeIds.has(item.id)),
  });
  assertLockedTemplateTransitions(outline, validated);
  return validated;
}

/** Move a node together with its subtree up or down among siblings sharing the same volume and parentId. */
export function moveOutlineNode(
  outline: OutlineDocument,
  id: string,
  direction: "up" | "down",
  meta?: { updatedAt?: string; updatedBy?: "agent" | "human" },
): OutlineDocument {
  const base = withTimestamp(outline, meta);
  const target = base.nodes.find((item) => item.id === id);
  if (!target) throw new Error(`节点不存在：${id}`);
  const siblings = base.nodes.filter(
    (item) => item.volume === target.volume && item.parentId === target.parentId,
  );
  const siblingIdx = siblings.findIndex((item) => item.id === id);
  const swapIdx = direction === "up" ? siblingIdx - 1 : siblingIdx + 1;
  if (swapIdx < 0 || swapIdx >= siblings.length) {
    return assertValidOutline(base);
  }
  const firstId = direction === "up" ? siblings[swapIdx].id : target.id;
  const secondId = direction === "up" ? target.id : siblings[swapIdx].id;
  const firstSet = collectSubtreeIds(base.nodes, firstId);
  const secondSet = collectSubtreeIds(base.nodes, secondId);
  const firstSubtree = base.nodes.filter((item) => firstSet.has(item.id));
  const secondSubtree = base.nodes.filter((item) => secondSet.has(item.id));
  const firstStart = base.nodes.findIndex((item) => item.id === firstId);

  const rebuilt: OutlineNode[] = [];
  let insertedSwapped = false;
  for (let i = 0; i < base.nodes.length; i++) {
    const current = base.nodes[i];
    if (i === firstStart) {
      rebuilt.push(...secondSubtree, ...firstSubtree);
      insertedSwapped = true;
    }
    if (!firstSet.has(current.id) && !secondSet.has(current.id)) {
      rebuilt.push(current);
    }
  }
  if (!insertedSwapped) {
    rebuilt.push(...secondSubtree, ...firstSubtree);
  }
  return assertValidOutline({ ...base, nodes: rebuilt });
}

/** Indent a node under its previous sibling, shifting subtree levels by +1 (clamped to 6). */
export function indentOutlineNode(
  outline: OutlineDocument,
  id: string,
  meta?: { updatedAt?: string; updatedBy?: "agent" | "human" },
): OutlineDocument {
  const base = withTimestamp(outline, meta);
  const target = base.nodes.find((item) => item.id === id);
  if (!target) throw new Error(`节点不存在：${id}`);
  const siblings = base.nodes.filter(
    (item) => item.volume === target.volume && item.parentId === target.parentId,
  );
  const siblingIdx = siblings.findIndex((item) => item.id === id);
  if (siblingIdx <= 0) {
    return assertValidOutline(base);
  }
  const prevSibling = siblings[siblingIdx - 1];
  const subtreeIds = collectSubtreeIds(base.nodes, id);
  const subtreeNodes = base.nodes
    .filter((item) => subtreeIds.has(item.id))
    .map((item) => ({
      ...item,
      ...(item.id === id ? { parentId: prevSibling.id } : {}),
      level: Math.min(6, item.level + 1),
    }));
  const remaining = base.nodes.filter((item) => !subtreeIds.has(item.id));
  const prevSubtreeIds = collectSubtreeIds(remaining, prevSibling.id);
  const prevIndex = remaining.findIndex((item) => item.id === prevSibling.id);
  let insertAt = prevIndex + 1;
  while (
    insertAt < remaining.length &&
    prevSubtreeIds.has(remaining[insertAt].id)
  ) {
    insertAt++;
  }
  remaining.splice(insertAt, 0, ...subtreeNodes);
  return assertValidOutline({ ...base, nodes: remaining });
}

/** Outdent a node to become the next sibling of its current parent, shifting subtree levels by -1 (min 1). */
export function outdentOutlineNode(
  outline: OutlineDocument,
  id: string,
  meta?: { updatedAt?: string; updatedBy?: "agent" | "human" },
): OutlineDocument {
  const base = withTimestamp(outline, meta);
  const target = base.nodes.find((item) => item.id === id);
  if (!target) throw new Error(`节点不存在：${id}`);
  if (target.parentId === null) {
    return assertValidOutline(base);
  }
  const parent = base.nodes.find((item) => item.id === target.parentId);
  if (!parent) throw new Error(`父节点不存在：${target.parentId}`);
  const subtreeIds = collectSubtreeIds(base.nodes, id);
  const subtreeNodes = base.nodes
    .filter((item) => subtreeIds.has(item.id))
    .map((item) => ({
      ...item,
      ...(item.id === id ? { parentId: parent.parentId } : {}),
      level: Math.max(1, item.level - 1),
    }));
  const remaining = base.nodes.filter((item) => !subtreeIds.has(item.id));
  const parentSubtreeIds = collectSubtreeIds(remaining, parent.id);
  const parentIndex = remaining.findIndex((item) => item.id === parent.id);
  let insertAt = parentIndex + 1;
  while (
    insertAt < remaining.length &&
    parentSubtreeIds.has(remaining[insertAt].id)
  ) {
    insertAt++;
  }
  remaining.splice(insertAt, 0, ...subtreeNodes);
  return assertValidOutline({ ...base, nodes: remaining });
}

/** Apply an atomic Agent/Workbench outline patch while preserving lockedTemplate invariants. */
export function patchOutline(
  outline: OutlineDocument,
  rawPatch: OutlinePatch,
): OutlineDocument {
  if (!isPlainObject(rawPatch)) throw new Error("patch 参数必须是对象");
  const allowedPatchKeys = new Set([
    "upsertNodes",
    "removeNodeIds",
    "updateVolumes",
    "updatedAt",
    "updatedBy",
  ]);
  for (const key of Object.keys(rawPatch)) {
    if (isForbiddenKey(key)) {
      throw new Error(`大纲 patch 禁止设置确认或核实字段：${key}`);
    }
    if (!allowedPatchKeys.has(key)) {
      throw new Error(`大纲 patch 包含不支持的字段：${key}`);
    }
  }

  let next = withTimestamp(outline, {
    ...(typeof rawPatch.updatedAt === "string"
      ? { updatedAt: rawPatch.updatedAt }
      : {}),
    ...(rawPatch.updatedBy === "agent" || rawPatch.updatedBy === "human"
      ? { updatedBy: rawPatch.updatedBy }
      : {}),
  });

  if (rawPatch.updateVolumes !== undefined) {
    if (!Array.isArray(rawPatch.updateVolumes)) {
      throw new Error("updateVolumes 必须是分册对象数组");
    }
    for (const vol of rawPatch.updateVolumes) {
      if (!isPlainObject(vol) || typeof vol.name !== "string") {
        throw new Error("updateVolumes 每项必须包含有效分册 name");
      }
      for (const key of Object.keys(vol)) {
        if (isForbiddenKey(key)) {
          throw new Error(`分册禁止设置确认或核实字段：${key}`);
        }
      }
      const typedVol = { ...vol } as unknown as OutlineVolume;
      const existingIndex = next.volumes.findIndex((item) => item.name === typedVol.name);
      if (existingIndex >= 0) {
        next.volumes[existingIndex] = typedVol;
      } else {
        next.volumes.push(typedVol);
      }
    }
  }

  if (rawPatch.removeNodeIds !== undefined) {
    if (
      !Array.isArray(rawPatch.removeNodeIds) ||
      rawPatch.removeNodeIds.some((id) => typeof id !== "string" || !id.trim())
    ) {
      throw new Error("removeNodeIds 必须是非空字符串数组");
    }
    const existingIds = new Set(next.nodes.map((node) => node.id));
    for (const id of rawPatch.removeNodeIds) {
      if (!existingIds.has(id)) {
        throw new Error(`待删除节点不存在：${id}`);
      }
    }
    const toRemove = new Set<string>();
    for (const id of rawPatch.removeNodeIds) {
      for (const subId of collectSubtreeIds(next.nodes, id)) {
        toRemove.add(subId);
      }
    }
    next = {
      ...next,
      nodes: next.nodes.filter((item) => !toRemove.has(item.id)),
    };
  }

  if (rawPatch.upsertNodes !== undefined) {
    if (!Array.isArray(rawPatch.upsertNodes)) {
      throw new Error("upsertNodes 必须是节点对象数组");
    }
    for (const rawNode of rawPatch.upsertNodes) {
      if (!isPlainObject(rawNode) || typeof rawNode.id !== "string") {
        throw new Error("upsertNodes 每项必须是包含 id 的节点对象");
      }
      for (const key of Object.keys(rawNode)) {
        if (isForbiddenKey(key)) {
          throw new Error(`节点禁止设置确认或核实字段：${key}`);
        }
      }
      const incoming = rawNode as unknown as OutlineNode;
      const existingIndex = next.nodes.findIndex(
        (item) => item.id === incoming.id,
      );
      if (existingIndex >= 0) {
        next.nodes[existingIndex] = { ...incoming };
      } else {
        next = {
          ...next,
          nodes: insertNodeAtPreorderSlot(next.nodes, { ...incoming }),
        };
      }
    }
  }

  const validated = assertValidOutline(next);
  assertLockedTemplateTransitions(outline, validated);
  return validated;
}
