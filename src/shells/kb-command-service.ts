import fs from 'node:fs/promises';
import os from 'node:os';
import path from 'node:path';
import type { HostPort } from '../core/host.js';
import {
  KnowledgeBase,
  assertHealthReferenceDate,
  candidatePage,
  type KbEntry,
  type KbInclusionPolicy,
  type KbKind,
  type KbReuseMode,
  type SaveInput,
} from '../core/kb/index.js';
import { readProject } from '../core/bid/project.js';
import { assertOutputIsolation } from './output-isolation.js';
import { prepareKbIngestInputs } from './kb-ingest-prep.js';
import { assertKnowledgeBaseTree, knowledgeBasesRoot, serializedKnowledgeBase } from './knowledge-base-service.js';
import { invalidateProjectSnapshotCache } from './project-service.js';

export type KbCommand =
  | { command: 'init'; name: string; vaultId?: string }
  | {
      command: 'search';
      project?: string;
      vaultId?: string;
      referenceDate?: string;
      batch?: string;
      after?: string;
      query?: string;
      type?: string;
      tags?: string[];
      validity?: string;
      inclusion?: string;
      reuseMode?: string;
      limit?: number;
    }
  | {
      command: 'get';
      project?: string;
      vaultId?: string;
      referenceDate?: string;
      subject?: boolean;
      id?: string;
      kind?: string;
      offset?: number;
    }
  | {
      command: 'save';
      project?: string;
      vaultId?: string;
      referenceDate?: string;
      data: SaveInput & { filePath?: string };
    }
  | {
      command: 'ingest';
      project?: string;
      vaultId?: string;
      referenceDate?: string;
      files: unknown;
      limit?: number;
    }
  | {
      command: 'health';
      project?: string;
      vaultId?: string;
      referenceDate?: string;
    };

function bounded(value: unknown, maximum = 50000, offset = 0): unknown {
  if (value && typeof value === 'object' && 'body' in value && typeof value.body === 'string') {
    const item = value as Record<string, unknown> & { body: string };
    if (!Number.isSafeInteger(offset) || offset < 0 || offset > item.body.length) throw new Error('offset 必须是正文范围内的非负整数字符位置');
    const previousCodeUnit = item.body.charCodeAt(offset - 1), currentCodeUnit = item.body.charCodeAt(offset);
    if (offset > 0 && offset < item.body.length && previousCodeUnit >= 0xd800 && previousCodeUnit <= 0xdbff && currentCodeUnit >= 0xdc00 && currentCodeUnit <= 0xdfff) {
      throw new Error(`offset=${offset} 位于 UTF-16 代理对内部；请使用 ${offset - 1}（码点前）或 ${offset + 1}（码点后），连续读取请传上一页 nextOffset。`);
    }
    const remaining = { ...item, body: item.body.slice(offset) };
    if (JSON.stringify(remaining).length <= maximum) return remaining;
    const page = (length: number) => ({ ...item, body: item.body.slice(offset, offset + length), truncated: true, nextOffset: offset + length, totalCharacters: item.body.length });
    if (JSON.stringify(page(0)).length >= maximum) throw new Error('记录元数据超过输出上限；请缩减超长字段后重新读取正文');
    let lower = 0, upper = Math.min(item.body.length - offset, maximum);
    while (lower < upper) {
      const middle = Math.ceil((lower + upper) / 2);
      if (JSON.stringify(page(middle)).length <= maximum) lower = middle;
      else upper = middle - 1;
    }
    const last = item.body.charCodeAt(offset + lower - 1);
    if (last >= 0xd800 && last <= 0xdbff) lower--;
    if (lower === 0) throw new Error('记录元数据未留出正文空间；请缩减超长字段后重新读取');
    return page(lower);
  }
  const serialized = JSON.stringify(value);
  if (serialized.length <= maximum) return value;
  if (Array.isArray(value)) {
    const output: unknown[] = [];
    let size = 2;
    for (const item of value) {
      const itemSize = JSON.stringify(item).length + (output.length ? 1 : 0);
      if (size + itemSize > maximum - 80) break;
      output.push(item); size += itemSize;
    }
    return { items: output, truncated: output.length < value.length, returned: output.length, total: value.length };
  }
  return { output: serialized.slice(0, maximum - 80), truncated: true, notice: '输出已截断；请缩小查询或读取单条记录。' };
}

/** Execute typed non-destructive knowledge base operations under the KB root mutex. */
export async function executeKbCommand(host: HostPort, input: KbCommand): Promise<unknown> {
  const root = knowledgeBasesRoot();
  assertKnowledgeBaseTree(root);
  return serializedKnowledgeBase(root, async () => {
    const kb = new KnowledgeBase(host, root);
    if (input.command === 'init') {
      const result = await kb.createVault({
        name: input.name,
        ...(input.vaultId ? { vaultId: input.vaultId } : {}),
      });
      invalidateProjectSnapshotCache();
      return bounded(result);
    }
    const metadata = input.project === undefined ? undefined : await readProject(host, path.resolve(input.project));
    const vaultId = input.vaultId ?? metadata?.vaultId;
    if (!vaultId) throw new Error('请提供 --vault 或关联知识库的 --project');
    const referenceDate = metadata?.deadline ?? input.referenceDate;
    if (referenceDate !== undefined) assertHealthReferenceDate(referenceDate);
    const display = async (entry: KbEntry, offset = 0) =>
      bounded(referenceDate === undefined ? entry : { ...entry, health: await kb.entryHealth(vaultId, entry, referenceDate) }, 50000, offset);
    const vaultRoot = kb.vaultRoot(vaultId);
    await kb.metadata(vaultId);
    if (input.command === 'search') {
      if (input.batch !== undefined) {
        if (
          input.query !== undefined ||
          input.type !== undefined ||
          input.tags !== undefined ||
          input.validity !== undefined ||
          input.inclusion !== undefined ||
          input.reuseMode !== undefined
        ) {
          throw new Error('候选批次续读使用 --batch、--after 和 --limit');
        }
        return kb.listCandidates(vaultId, input.batch, Number(input.limit ?? 20), input.after);
      }
      if (input.after !== undefined) throw new Error('--after 需要 --batch');
      const result = await kb.search(vaultId, {
        ...(input.query === undefined ? {} : { query: input.query }),
        ...(input.type === undefined ? {} : { type: input.type }),
        ...(input.tags === undefined ? {} : { tags: input.tags }),
        ...(input.validity === undefined ? {} : { validity: input.validity }),
        ...(input.inclusion === undefined ? {} : { inclusion: input.inclusion as KbInclusionPolicy }),
        ...(input.reuseMode === undefined ? {} : { reuseMode: input.reuseMode as KbReuseMode }),
        referenceDate,
        ...(input.limit === undefined ? {} : { limit: Number(input.limit) }),
      });
      return bounded(result);
    }
    if (input.command === 'get') {
      const offset = Number(input.offset ?? 0);
      if (!Number.isSafeInteger(offset) || offset < 0) throw new Error('offset 必须是非负整数字符位置');
      if (input.subject) return display(await kb.get(vaultId, 'subject'), offset);
      if (input.id === undefined) throw new Error('缺少 --id');
      const id = input.id;
      const kind = input.kind as KbKind | undefined;
      if (kind) {
        if (!['subject', 'record', 'material'].includes(kind)) throw new Error('kind 必须为 subject、record 或 material');
        return display(await kb.get(vaultId, kind, id), offset);
      }
      if (id.startsWith('candidate-')) return display(await kb.getCandidate(vaultId, id), offset);
      if (/^kb-[\p{L}\p{N}-]+$/u.test(id)) {
        const record = await host.stat(host.joinPath(vaultRoot, 'records', `${id}.md`));
        return display(await kb.get(vaultId, record.exists ? 'record' : 'material', id), offset);
      }
      throw new Error('请提供 kind=record|material，或读取 subject=true / candidate-*');
    }
    if (input.command === 'save') {
      const data = { ...input.data };
      if (!data || !['create', 'update', 'delete', 'attach_file', 'dismiss_candidate', 'dismiss_candidates'].includes(data.action)) {
        throw new Error('save data 的 action 无效；action 允许 create、update、delete、attach_file、dismiss_candidate、dismiss_candidates');
      }
      if ((data.action === 'dismiss_candidate' || data.action === 'dismiss_candidates') && data.kind === undefined) {
        data.kind = 'material';
      }
      if (!['subject', 'record', 'material'].includes(data.kind)) {
        throw new Error('save data 的 kind 无效；kind 允许 subject、record、material');
      }
      if (data.action === 'attach_file') {
        if (!data.filePath || typeof data.filePath !== 'string') throw new Error('attach_file 需要 filePath');
        const filePath = path.resolve(data.filePath);
        assertOutputIsolation({ directories: [vaultRoot] }, { files: [filePath] });
        data.file = { fileName: path.basename(filePath), bytes: await fs.readFile(filePath) };
        delete data.filePath;
      }
      const result = await kb.save(vaultId, data);
      invalidateProjectSnapshotCache();
      return data.action === 'delete' || data.action === 'dismiss_candidates' ? bounded(result) : display(result);
    }
    if (input.command === 'ingest') {
      const sourcePaths = input.files;
      if (!Array.isArray(sourcePaths) || sourcePaths.length < 1 || sourcePaths.some(item => typeof item !== 'string')) {
        throw new Error('--files 必须是非空文件或目录路径数组');
      }
      const limit = Number(input.limit ?? 20);
      if (!Number.isInteger(limit) || limit < 1 || limit > 100) throw new Error('候选 limit 范围为 1 到 100');
      const stagingRoot = await fs.mkdtemp(path.join(os.tmpdir(), 'seal-kb-ingest-'));
      try {
        const prepared = await prepareKbIngestInputs({
          host,
          vaultRoot,
          rawPaths: sourcePaths as string[],
          stagingRoot,
        });
        const report = await kb.ingestMaterials(
          vaultId,
          prepared.items,
          path.join(stagingRoot, 'ingest'),
          prepared.skipped,
        );
        invalidateProjectSnapshotCache();
        const byId = new Map(report.candidates.map(candidate => [candidate.id, candidate]));
        const page = candidatePage(report.batchId, report.candidates.map(candidate => candidate.id), limit);
        return {
          ...page,
          candidates: page.candidates.map(item => ({
            ...item,
            ...(byId.get(item.id)?.sourceType ? { sourceType: byId.get(item.id)!.sourceType } : {}),
          })),
          sourceCount: report.sourceCount,
          imageCount: report.imageCount,
          ...(report.skipped.length ? { skipped: report.skipped } : {}),
        };
      } finally {
        await fs.rm(stagingRoot, { recursive: true, force: true });
      }
    }
    if (input.command === 'health') {
      if (referenceDate === undefined) throw new Error('体检需要 --project 或 --reference-date YYYY-MM-DD');
      return bounded(await kb.health(vaultId, referenceDate));
    }
    throw new Error('支持的知识库命令：kb init、search、get、save、ingest');
  });
}
