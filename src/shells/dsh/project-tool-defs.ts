import type { HostPort } from "../../core/host.js";
import type { ReadDocumentResult } from "../../core/docx/read-document.js";
import { CHECK_CODES } from "../../core/bid/report.js";
import { REQUIREMENT_KINDS } from "../../core/bid/requirements.js";
import type { SaveInput } from "../../core/kb/index.js";
import { executeKbCommand } from "../kb-command-service.js";
import { executeProjectCommand } from "../project-service.js";

export interface ToolContext {
  tools: { register(definition: unknown): () => void };
  effect(register: () => () => void): unknown;
  workingDirectory: {
    ensure(agent: unknown, signal: AbortSignal): Promise<string>;
  };
}
export interface Execution {
  agent?: unknown;
  signal: AbortSignal;
}

export interface ProjectToolDefinition {
  name: string;
  description: string;
  parameters: Record<string, unknown>;
  output: {
    schema: unknown;
    render(
      args: unknown,
      value: { json: string },
    ): Array<{ type: "text"; text: string }>;
  };
  execute(args: never, execution: Execution): Promise<{ json: string }>;
}

function toolDef<Args>(def: {
  name: string;
  description: string;
  parameters: Record<string, unknown>;
  output: ProjectToolDefinition["output"];
  execute(args: Args, execution: Execution): Promise<{ json: string }>;
}): ProjectToolDefinition {
  return def as unknown as ProjectToolDefinition;
}

type Common = { project?: string; vaultId?: string; referenceDate?: string };
const output = {
  schema: {
    type: "object",
    additionalProperties: false,
    properties: { json: { type: "string", required: true } },
  },
  render: (_args: unknown, value: { json: string }) => [
    { type: "text" as const, text: value.json },
  ],
};

function renderDocRead(_args: unknown, value: { json: string }) {
  const data = JSON.parse(value.json) as ReadDocumentResult;
  const lines: string[] = [];
  if (data.mode === "outline") {
    for (const item of data.items) {
      const partial =
        !item.fragment.complete || item.fragment.offset > 0
          ? ` frag:${item.fragment.offset}..${item.fragment.offset + item.text.length}/${item.fragment.totalCharacters}`
          : "";
      const parent = item.parent ? `, parent=${item.parent}` : "";
      const meta =
        item.range && item.counts
          ? ` (${item.range.from}..${item.range.to}, p=${item.counts.paragraphs}, t=${item.counts.tables}, hints=${item.counts.hints}${parent})`
          : "";
      lines.push(
        `[${item.address ?? item.location}${partial}] H${item.level ?? 0} ${item.text}${meta}`,
      );
    }
  } else {
    let lastEmptyCellAddr: string | null = null;
    for (const item of data.items) {
      if (
        (item.kind === "table" ||
          item.kind === "row" ||
          item.kind === "cell") &&
        item.text === ""
      ) {
        continue;
      }
      if (
        lastEmptyCellAddr !== null &&
        item.kind === "paragraph" &&
        item.address === `${lastEmptyCellAddr}/p:${0}` &&
        item.text === ""
      ) {
        lastEmptyCellAddr = null;
        continue;
      }
      lastEmptyCellAddr =
        item.editable &&
        item.kind === "cell" &&
        item.address !== null &&
        item.text === "⟦0:⟧"
          ? item.address
          : null;
      const frag =
        !item.fragment.complete || item.fragment.offset > 0
          ? ` frag:${item.fragment.offset}..${item.fragment.offset + item.text.length}/${item.fragment.totalCharacters}`
          : "";
      if (item.editable && item.address !== null) {
        lines.push(`[${item.address}${frag}]${item.text ? ` ${item.text}` : ""}`);
      } else {
        const label = item.label ?? "不可编辑";
        lines.push(
          `[${item.location}${frag}] [${label}]${item.text ? ` ${item.text}` : ""}`,
        );
      }
    }
    if (lines.length === 0) {
      lines.push(
        data.items.length === 0
          ? "(无匹配块)"
          : "(本页仅含表格结构外壳，请用 next 继续读取)",
      );
    }
  }
  if (data.warningCount > 0 || data.warnings.length > 0) {
    lines.push(
      `warnings(${data.warningCount}${data.warningsTruncated ? ", truncated" : ""}): ${data.warnings.join(" | ")}`,
    );
  }
  if (data.truncated && data.next) {
    lines.push(`truncated=true next=${JSON.stringify(data.next)}`);
  } else {
    lines.push("truncated=false");
  }
  return [{ type: "text" as const, text: lines.join("\n") }];
}

const readOutput = {
  schema: output.schema,
  render: renderDocRead,
};

function parseJsonObjectParam(
  input: unknown,
  invalidJsonMessage: string,
  notObjectMessage: string,
): Record<string, unknown> {
  let parsed: unknown = input;
  if (typeof input === "string") {
    try {
      parsed = JSON.parse(input);
    } catch {
      throw new Error(invalidJsonMessage);
    }
  }
  if (!parsed || typeof parsed !== "object" || Array.isArray(parsed)) {
    throw new Error(notObjectMessage);
  }
  return parsed as Record<string, unknown>;
}

function parseCursorInput(cursor: unknown): Record<string, unknown> {
  return parseJsonObjectParam(
    cursor,
    "cursor 参数无效：不是合法 JSON；请原样传入上一次返回的 next.cursor 对象或去掉 cursor 从头读取。",
    "cursor 参数无效：必须为 JSON 对象（或合法 JSON 对象字符串）；请原样传入上一次返回的 next.cursor 或去掉 cursor 从头读取。",
  );
}

async function root(
  ctx: ToolContext,
  args: Common,
  exec: Execution,
): Promise<string> {
  exec.signal.throwIfAborted();
  if (exec.agent !== undefined)
    return ctx.workingDirectory.ensure(exec.agent, exec.signal);
  if (!args.project)
    throw new Error("没有会话工作目录，请提供 project 项目路径参数");
  return args.project;
}

const projectParameter = {
  type: "string" as const,
  description: "项目根目录；无会话工作目录时必填。",
};

export function buildProjectToolDefinitions(ctx: ToolContext, host: HostPort): ProjectToolDefinition[] {
  const definitions: ProjectToolDefinition[] = [];
  definitions.push(
    toolDef({
        name: "seal_doc_read",
        description:
          "读取项目内 Word 的大纲、带地址正文块或字面搜索结果，返回有界内容与 next 续读参数。",
        parameters: {
          project: projectParameter,
          file: {
            type: "string",
            required: true,
            description: "分册名或项目内相对路径（如 tender/1.docx）。",
          },
          mode: {
            type: "string",
            enum: ["outline", "blocks", "search"],
            description: "读取模式：outline（目录与区间）、blocks（正文块）或 search（字面搜索）；传入上一次返回的 next 整体作为 cursor 时可省略。",
          },
          from: {
            type: "string",
            description: "outline 或 blocks 起始块地址（省略从文档开头读取）。",
          },
          to: {
            type: "string",
            description:
              "结束块地址（仅 blocks 与 outline 可用，闭区间包含该块及其后代子块，如 t:N 包含表内所有行格段）。",
          },
          onlyHints: {
            type: "boolean",
            description:
              "仅 blocks 可用；设为 true 时只返回含疑似空白提示的块（配合 from/to 快速定位待填与待跳过位置）。",
          },
          query: {
            type: "string",
            description: "mode=search 必填，非空字面搜索文本（不做正则匹配，最长 4096 字符）。",
          },
          limit: {
            type: "integer",
            description: "返回条目上限（outline 默认 60、blocks 默认 50，范围 1–200；search 默认 30，范围 1–100）。",
          },
          maxChars: {
            type: "integer",
            description: "单次字符预算（2–50000，默认 12000）。",
          },
          context: {
            type: "integer",
            description: "search 命中两侧上下文字符数（0–200，默认 40）。",
          },
          cursor: {
            type: "json",
            description:
              "续读时可直接把上一次返回的 next 整体传入本参数，或同时保持原 mode/from/to/onlyHints/query/context 不变并传入 next.cursor（支持 JSON 对象或 JSON 字符串）。",
          },
        },
        output: readOutput,
        async execute(
          args: Common & {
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
          },
          exec,
        ) {
          const project = await root(ctx, args, exec);
          const rawCursor =
            args.cursor !== undefined
              ? parseCursorInput(args.cursor)
              : undefined;
          const nestedNext =
            rawCursor &&
            "cursor" in rawCursor &&
            rawCursor.cursor &&
            typeof rawCursor.cursor === "object" &&
            !Array.isArray(rawCursor.cursor)
              ? rawCursor
              : undefined;
          const cursor = nestedNext
            ? (nestedNext.cursor as Record<string, unknown>)
            : rawCursor;
          const mode =
            args.mode ??
            (nestedNext && typeof nestedNext.mode === "string"
              ? nestedNext.mode
              : "");
          const from =
            args.from ??
            (nestedNext && typeof nestedNext.from === "string"
              ? nestedNext.from
              : undefined);
          const to =
            args.to ??
            (nestedNext && typeof nestedNext.to === "string"
              ? nestedNext.to
              : undefined);
          const onlyHints =
            args.onlyHints !== undefined
              ? args.onlyHints
              : nestedNext && typeof nestedNext.onlyHints === "boolean"
                ? nestedNext.onlyHints
                : undefined;
          const query =
            args.query ??
            (nestedNext && typeof nestedNext.query === "string"
              ? nestedNext.query
              : undefined);
          const limit =
            args.limit ??
            (nestedNext && typeof nestedNext.limit === "number"
              ? nestedNext.limit
              : undefined);
          const maxChars =
            args.maxChars ??
            (nestedNext && typeof nestedNext.maxChars === "number"
              ? nestedNext.maxChars
              : undefined);
          const context =
            args.context ??
            (nestedNext && typeof nestedNext.context === "number"
              ? nestedNext.context
              : undefined);
          return {
            json: JSON.stringify(
              await executeProjectCommand(host, {
                action: "read",
                project,
                file: args.file,
                mode,
                from,
                to,
                ...(onlyHints === undefined ? {} : { onlyHints }),
                query,
                limit,
                maxChars,
                context,
                cursor,
              }),
            ),
          };
        },
    }),
  );
  definitions.push(
    toolDef({
        name: "seal_doc_extract",
        description:
          "按有序区间复制项目登记招标副本创建分册基准与工作稿，返回分册、空白提示数与清理标记。",
        parameters: {
          project: projectParameter,
          tender: {
            type: "string",
            required: true,
            description: "项目登记的招标副本相对路径（如 tender/1.docx）。",
          },
          draft: {
            type: "string",
            required: true,
            description: "新分册名（1–100 位字母、数字、空格、下划线或连字符，不能重名）。",
          },
          ranges: {
            type: "array",
            items: { type: "json" },
            required: true,
            description: "非空有序顶层块区间数组，每项为 { from, to }。",
          },
        },
        output,
        async execute(
          args: Common & { tender: string; draft: string; ranges: unknown[] },
          exec,
        ) {
          const project = await root(ctx, args, exec);
          return {
            json: JSON.stringify(
              await executeProjectCommand(host, {
                action: "extract",
                project,
                tender: args.tender,
                draft: args.draft,
                ranges: args.ranges,
              }),
            ),
          };
        },
    }),
  );
  definitions.push(
    toolDef({
        name: "seal_doc_edit",
        description:
          "对分册工作稿提交原子编辑批次（失败整批不落盘），返回逐操作视图与新增待定项。",
        parameters: {
          project: projectParameter,
          draft: {
            type: "string",
            required: true,
            description: "目标分册名。",
          },
          ops: {
            type: "array",
            items: { type: "json" },
            required: true,
            description:
              "编辑操作数组（支持同批次内对同一锚点 at 搭配 position: before|after 顺序连写多条 insert / insert_image / copy_from_kb）：replace(at, find|blank, value)、set_cell(at, value)、check(at, option, checked)、mark_pending(at, find|blank, value?, pending；空单元格可直接传 value 填值并标黄)、insert_rows(at, mode: after|replace, rows)、insert(at, position: before|after, markdown, pageBreakBefore?；Markdown 支持 <!-- pagebreak --> 分页与多张 ![说明](kb:<recordId>/<relPath>))、copy_from_kb(at, position: before|after, kbId, mode?: auto|docx|markdown, pageBreakBefore?)、insert_image(at, image | images | kbId, position?: before|after, pageBreakBefore?, replaceText?, alignment?: left|center|right；传 kbId 可一键按页顺序挂载整条知识库记录全部图片，传 images 可一次按序挂载多页图片)、insert_toc(at, position: before|after, maxLevel?: 1..6)、delete(at, allowDeleteSectionBreak?)、dismiss_hint(at, blank, reason)、dismiss_hints({ targets: [{ at, blanks? }], reason } | { from, to, reason })；可选 pending({ category, note }) 与 thirdPartyHolder。",
          },
        },
        output,
        async execute(args: Common & { draft: string; ops: unknown[] }, exec) {
          const project = await root(ctx, args, exec);
          return {
            json: JSON.stringify(
              await executeProjectCommand(host, {
                action: "edit",
                project,
                draft: args.draft,
                ops: args.ops,
              }),
            ),
          };
        },
    }),
  );
  definitions.push(
    toolDef({
        name: "seal_check",
        description:
          "运行全项目确定性检查，返回全部分册完整 ready 状态、计数与分页结果。",
        parameters: {
          project: projectParameter,
          draft: {
            type: "string",
            description: "仅返回指定分册；省略返回全部分册（ready 始终计入全部分册）。",
          },
          group: {
            type: "string",
            enum: [...CHECK_CODES],
            description: "仅返回某项检查分组（C01–C17）。",
          },
          offset: {
            type: "integer",
            description: "每组条目起始偏移（>= 0，默认 0）。",
          },
          limit: {
            type: "integer",
            description: "每组返回条数上限（1–200，默认 50）。",
          },
        },
        output,
        async execute(
          args: Common & {
            draft?: string;
            group?: string;
            offset?: number;
            limit?: number;
          },
          exec,
        ) {
          const project = await root(ctx, args, exec);
          return {
            json: JSON.stringify(
              await executeProjectCommand(host, {
                action: "check",
                project,
                ...(args.draft ? { draft: args.draft } : {}),
                ...(args.group ? { group: args.group } : {}),
                ...(args.offset === undefined ? {} : { offset: args.offset }),
                ...(args.limit === undefined ? {} : { limit: args.limit }),
              }),
            ),
          };
        },
    }),
  );
  definitions.push(
    toolDef({
        name: "seal_requirements",
        description:
          "保存、增量更新或分页读取项目招标要求清单；save 全量校验引文，patch 按 id 增量更新 responses/evidence，人工覆盖标记仅限工作台操作。",
        parameters: {
          project: projectParameter,
          action: {
            type: "string",
            enum: ["save", "patch", "list"],
            required: true,
            description:
              "操作：save 全量校验并写入；patch 按 id 增量更新 responses/evidence；list 只读分页读取。",
          },
          items: {
            type: "array",
            items: { type: "json" },
            description: `save 时为完整要求数组，每项含 id、kind（${REQUIREMENT_KINDS.join("|")}）、text、quote、source({ file, address })、mustRespond、responses([{ draft, address }])，可选 points、evidence；patch 时为增量数组，每项仅允许 id 及 responses/evidence 之一；禁填人工覆盖或核实字段。`,
          },
          offset: {
            type: "integer",
            description: "action=list 起始位置（>= 0，默认 0）。",
          },
          limit: {
            type: "integer",
            description: "action=list 返回条数上限（1–200，默认 50）。",
          },
        },
        output,
        async execute(
          args: Common & {
            action: string;
            items?: unknown[];
            offset?: number;
            limit?: number;
          },
          exec,
        ) {
          const project = await root(ctx, args, exec);
          if (
            args.action !== "save" &&
            args.action !== "patch" &&
            args.action !== "list"
          ) {
            throw new Error(
              "action 必须为 save、patch 或 list；人工覆盖标记仅限工作台操作。",
            );
          }
          if (args.action === "save" || args.action === "patch") {
            if (args.items === undefined) {
              throw new Error(
                args.action === "patch"
                  ? "缺少 items；请传入包含 id 与 responses/evidence 的更新数组。"
                  : "缺少 items；请传入要求对象数组（尚无草稿地址时 responses 可传 []）。",
              );
            }
            if (args.offset !== undefined || args.limit !== undefined) {
              throw new Error(
                `action=${args.action} 不接受 offset 或 limit；分页读取请改用 action=list。`,
              );
            }
            return {
              json: JSON.stringify(
                await executeProjectCommand(host, {
                  action: "requirements",
                  project,
                  subAction: args.action,
                  items: args.items,
                }),
              ),
            };
          }
          if (args.items !== undefined) {
            throw new Error(
              "action=list 为只读，不接受 items；保存请改用 action=save。",
            );
          }
          return {
            json: JSON.stringify(
              await executeProjectCommand(host, {
                action: "requirements",
                project,
                subAction: "list",
                ...(args.offset === undefined ? {} : { offset: args.offset }),
                ...(args.limit === undefined ? {} : { limit: args.limit }),
              }),
            ),
          };
        },
    }),
  );
  definitions.push(
    toolDef({
        name: "seal_outline",
        description:
          "读取、保存或增量修订项目编制大纲蓝图（outline.json）；返回当前大纲、确认状态、统计摘要与项目 materials/ 可用材料清单，大纲确认仅限工作台操作。",
        parameters: {
          project: projectParameter,
          action: {
            type: "string",
            enum: ["get", "save", "patch"],
            required: true,
            description:
              "操作：get 只读获取大纲与材料清单；save 全量校验并写入；patch 增量增删改节点或分册；禁传确认或核实字段。",
          },
          volumes: {
            type: "array",
            items: { type: "json" },
            description:
              "action=save 必填，分册规划数组 [{ name, tender?, ranges?, note? }]。",
          },
          nodes: {
            type: "array",
            items: { type: "json" },
            description:
              "action=save 必填，树节点数组（含 id、volume、parentId、level、title、kind、included，可选 number、optional、lockedTemplate、tenderSource、requirementIds、evidence、materialMissing、materialNote、note、expectedHeading）。",
          },
          upsertNodes: {
            type: "array",
            items: { type: "json" },
            description: "action=patch 可选，按 id 新增或更新节点数组。",
          },
          removeNodeIds: {
            type: "array",
            items: { type: "string" },
            description:
              "action=patch 可选，待删除节点 id 数组（连同子树删除；受非可选 lockedTemplate 保护）。",
          },
          updateVolumes: {
            type: "array",
            items: { type: "json" },
            description: "action=patch 可选，新增或更新分册配置数组。",
          },
        },
        output,
        async execute(
          args: Common & {
            action: string;
            volumes?: unknown[];
            nodes?: unknown[];
            upsertNodes?: unknown[];
            removeNodeIds?: string[];
            updateVolumes?: unknown[];
          },
          exec,
        ) {
          const project = await root(ctx, args, exec);
          if (
            args.action !== "get" &&
            args.action !== "save" &&
            args.action !== "patch"
          ) {
            throw new Error(
              "action 必须为 get、save 或 patch；确认大纲仅限工作台人工操作。",
            );
          }
          if (args.action === "get") {
            if (
              args.volumes !== undefined ||
              args.nodes !== undefined ||
              args.upsertNodes !== undefined ||
              args.removeNodeIds !== undefined ||
              args.updateVolumes !== undefined
            ) {
              throw new Error("action=get 为只读，不接受保存或修改参数。");
            }
            return {
              json: JSON.stringify(
                await executeProjectCommand(host, {
                  action: "outline",
                  project,
                  subAction: "get",
                }),
              ),
            };
          }
          if (args.action === "save") {
            if (args.volumes === undefined || args.nodes === undefined) {
              throw new Error("action=save 必须同时提供 volumes 与 nodes 数组。");
            }
            if (
              args.upsertNodes !== undefined ||
              args.removeNodeIds !== undefined ||
              args.updateVolumes !== undefined
            ) {
              throw new Error(
                "action=save 不接受 upsertNodes、removeNodeIds 或 updateVolumes；增量修改请改用 action=patch。",
              );
            }
            return {
              json: JSON.stringify(
                await executeProjectCommand(host, {
                  action: "outline",
                  project,
                  subAction: "save",
                  volumes: args.volumes,
                  nodes: args.nodes,
                }),
              ),
            };
          }
          if (args.volumes !== undefined || args.nodes !== undefined) {
            throw new Error(
              "action=patch 不接受 volumes 或 nodes；全量替换请改用 action=save。",
            );
          }
          if (
            args.upsertNodes === undefined &&
            args.removeNodeIds === undefined &&
            args.updateVolumes === undefined
          ) {
            throw new Error(
              "action=patch 至少需提供 upsertNodes、removeNodeIds 或 updateVolumes 之一。",
            );
          }
          return {
            json: JSON.stringify(
              await executeProjectCommand(host, {
                action: "outline",
                project,
                subAction: "patch",
                ...(args.upsertNodes !== undefined
                  ? { upsertNodes: args.upsertNodes }
                  : {}),
                ...(args.removeNodeIds !== undefined
                  ? { removeNodeIds: args.removeNodeIds }
                  : {}),
                ...(args.updateVolumes !== undefined
                  ? { updateVolumes: args.updateVolumes }
                  : {}),
              }),
            ),
          };
        },
    }),
  );
  definitions.push(
    toolDef({
        name: "seal_typography",
        description:
          "读取、保存或清除项目排版规范（typography.json）。仅作用于后续新增的 Markdown 段落/标题/列表/表格及新插图片，不改动招标原模板或「原文照搬（verbatim）」块。",
        parameters: {
          project: projectParameter,
          action: {
            type: "string",
            enum: ["get", "save", "clear"],
            required: true,
            description:
              "操作：get 只读获取当前排版规范；save 校验并写入排版规范；clear 删除项目 typography.json。",
          },
          spec: {
            type: "json",
            description:
              'action=save 必填，排版规范 JSON 对象（支持 JSON 对象或 JSON 字符串；严格白名单校验，禁止未列字段）。允许顶层字段：format（可选 "seal-typography-1"）、sourceNote（来源说明）、body（正文段落）、headings（对象，键为 "1".."6"）、list（列表段落）、table、image。' +
              '段落/标题/列表字段（body、headings["1".."6"]、list）：文字字段 eastAsiaFont、asciiFont、fontSizePt（5..72）、bold、italic、color（6位十六进制如 "1F4E79"）；段落字段 alignment（仅 "left"|"center"|"right"|"both"，禁止用 "justify"）、spaceBeforePt（0..120）、spaceAfterPt（0..120）、lineRule（"auto"|"exact"|"atLeast"，设置时必传 lineSpacing）、lineSpacing（auto 为 0.8..4.0 倍距；exact/atLeast 为 6..120 磅）、firstLineIndentChars（0..8）、keepNext（布尔）。' +
              'table 字段：body（文字字段 + alignment/lineRule/lineSpacing）、header（文字字段 + alignment + fillColor 6位十六进制）、borderColor（"auto" 或 6位十六进制）、borderSizeEighthPt（2..24 整数，4 表示 0.5pt）、cellPaddingVerticalPt（0..24）、cellPaddingHorizontalPt（0..36）。' +
              'image 字段：defaultAlignment（"left"|"center"|"right"）。' +
              '示例：{"body":{"eastAsiaFont":"宋体","asciiFont":"Times New Roman","fontSizePt":12,"alignment":"both","lineRule":"exact","lineSpacing":22,"firstLineIndentChars":2},"headings":{"1":{"eastAsiaFont":"黑体","fontSizePt":16,"bold":true,"keepNext":true},"2":{"eastAsiaFont":"黑体","fontSizePt":14,"bold":true}},"table":{"header":{"bold":true,"fillColor":"E8EEF5"},"body":{"fontSizePt":10.5},"borderColor":"000000","borderSizeEighthPt":4},"image":{"defaultAlignment":"center"},"sourceNote":"招标文件要求宋体小四、固定行距22磅"}',
          },
        },
        output,
        async execute(
          args: Common & { action: string; spec?: unknown },
          exec,
        ) {
          const project = await root(ctx, args, exec);
          if (
            args.action !== "get" &&
            args.action !== "save" &&
            args.action !== "clear"
          ) {
            throw new Error("action 必须为 get、save 或 clear。");
          }
          if (args.action === "get" || args.action === "clear") {
            if (args.spec !== undefined) {
              throw new Error(`action=${args.action} 不接受 spec 参数。`);
            }
            return {
              json: JSON.stringify(
                await executeProjectCommand(host, {
                  action: "typography",
                  project,
                  subAction: args.action,
                }),
              ),
            };
          }
          if (args.spec === undefined) {
            throw new Error(
              "action=save 必须提供 spec 参数（排版规范 JSON 对象）。",
            );
          }
          const parsedSpec = parseJsonObjectParam(
            args.spec,
            "spec 参数无效：不是合法 JSON。",
            "spec 参数无效：必须为 JSON 对象（或合法 JSON 对象字符串）。",
          );
          return {
            json: JSON.stringify(
              await executeProjectCommand(host, {
                action: "typography",
                project,
                subAction: "save",
                spec: parsedSpec,
              }),
            ),
          };
        },
    }),
  );

  const kbTarget = async (
    args: Common,
    exec: Execution,
  ): Promise<{ project?: string; vaultId?: string; referenceDate?: string }> => {
    exec.signal.throwIfAborted();
    const target: { project?: string; vaultId?: string; referenceDate?: string } = {};
    if (exec.agent !== undefined || args.project !== undefined) {
      const directory = await root(ctx, args, exec);
      if (
        args.project !== undefined ||
        args.vaultId === undefined ||
        (await host.stat(host.joinPath(directory, "seal-project.json"))).exists
      ) {
        target.project = directory;
      }
    }
    if (args.vaultId !== undefined) target.vaultId = args.vaultId;
    if (args.referenceDate !== undefined) {
      target.referenceDate = args.referenceDate;
    }
    return target;
  };
  const commonParameters = {
    project: {
      type: "string" as const,
      description: "项目根目录；自动关联知识库与截标日。",
    },
    vaultId: {
      type: "string" as const,
      description: "知识库 ID；无关联项目时必填。",
    },
    referenceDate: {
      type: "string" as const,
      description:
        "单库体检或按 validity 筛选时的日期（YYYY-MM-DD）；项目内自动使用截标日。",
    },
  };
  definitions.push(
    toolDef({
        name: "seal_kb_search",
        description:
          "按条件检索记录与写作素材，或按 batchId 分页列出入库候选（用 nextAfter 续读）。",
        parameters: {
          ...commonParameters,
          query: {
            type: "string",
            description: "检索关键词（与 batchId 互斥）。",
          },
          type: {
            type: "string",
            description: "按资料类型筛选（仅检索模式）。",
          },
          tags: {
            type: "array",
            items: { type: "string" },
            description: "按标签筛选（仅检索模式）。",
          },
          validity: {
            type: "string",
            enum: ["valid", "expiring_soon", "expired", "unknown"],
            description: "按效期筛选（需项目截标日或 referenceDate）。",
          },
          inclusion: {
            type: "string",
            enum: ["always", "on_demand"],
            description: "按引用策略筛选（always 表示用户标记为必须放入，on_demand 为按需选用）。",
          },
          reuseMode: {
            type: "string",
            enum: ["verbatim", "adapt"],
            description: "按复用方式筛选（verbatim 表示原文照搬仅填空/标黄，adapt 表示可按标书改写）。",
          },
          limit: {
            type: "integer",
            description: "返回条数上限（默认 20）。",
          },
          batchId: {
            type: "string",
            description: "入库批次 ID；分页列出待分类候选编号（不输出正文）。",
          },
          after: {
            type: "string",
            description: "配合 batchId 传入上页返回的 nextAfter 续读。",
          },
        },
        output,
        async execute(
          args: Common & {
            query?: string;
            type?: string;
            tags?: string[];
            validity?: string;
            inclusion?: string;
            reuseMode?: string;
            limit?: number;
            batchId?: string;
            after?: string;
          },
          exec,
        ) {
          return {
            json: JSON.stringify(
              await executeKbCommand(host, {
                command: "search",
                ...(await kbTarget(args, exec)),
                ...(args.query === undefined ? {} : { query: args.query }),
                ...(args.batchId === undefined ? {} : { batch: args.batchId }),
                ...(args.after === undefined ? {} : { after: args.after }),
                ...(args.type === undefined ? {} : { type: args.type }),
                ...(args.tags === undefined ? {} : { tags: args.tags }),
                ...(args.validity === undefined
                  ? {}
                  : { validity: args.validity }),
                ...(args.inclusion === undefined
                  ? {}
                  : { inclusion: args.inclusion }),
                ...(args.reuseMode === undefined
                  ? {}
                  : { reuseMode: args.reuseMode }),
                ...(args.limit === undefined ? {} : { limit: args.limit }),
              }),
            ),
          };
        },
    }),
  );
  definitions.push(
    toolDef({
        name: "seal_kb_get",
        description:
          "读取主体档案、证据记录、写作素材或入库候选及体检状态；长正文返回 nextOffset。",
        parameters: {
          ...commonParameters,
          id: {
            type: "string",
            description: "记录、素材或候选 ID（与 subject=true 二选一）。",
          },
          kind: {
            type: "string",
            enum: ["subject", "record", "material"],
            description: "条目类型；读普通条目时建议显式指定。",
          },
          subject: {
            type: "boolean",
            description: "设为 true 读取企业主体档案。",
          },
          offset: {
            type: "integer",
            description:
              "正文 UTF-16 字符起始位置（>= 0，不得切分代理对）；截断时传上页 nextOffset。",
          },
        },
        output,
        async execute(
          args: Common & {
            id?: string;
            kind?: string;
            subject?: boolean;
            offset?: number;
          },
          exec,
        ) {
          const target = await kbTarget(args, exec);
          if (!args.subject && args.id === undefined) {
            throw new Error(
              "请提供 id 或设 subject=true 读取主体档案。",
            );
          }
          return {
            json: JSON.stringify(
              await executeKbCommand(host, {
                command: "get",
                ...target,
                ...(args.subject ? { subject: true } : { id: args.id! }),
                ...(args.kind === undefined ? {} : { kind: args.kind }),
                ...(args.offset === undefined ? {} : { offset: args.offset }),
              }),
            ),
          };
        },
    }),
  );
  definitions.push(
    toolDef({
        name: "seal_kb_save",
        description:
          "创建、更新、删除知识库条目、附加只读原件或单条/批量清理候选；核实状态仅限工作台人工设置。",
        parameters: {
          ...commonParameters,
          action: {
            type: "string",
            enum: [
              "create",
              "update",
              "delete",
              "attach_file",
              "dismiss_candidate",
              "dismiss_candidates",
            ],
            required: true,
            description:
              "保存动作：create/update/delete/attach_file 操作条目，dismiss_candidate/dismiss_candidates 标记候选已处理。",
          },
          kind: {
            type: "string",
            enum: ["subject", "record", "material"],
            description:
              "条目类型（create/update/delete/attach_file 必填；dismiss_candidate/dismiss_candidates 可省略）。",
          },
          id: {
            type: "string",
            description:
              "条目或候选 ID（update、delete、attach_file、dismiss_candidate 必填）。",
          },
          ids: {
            type: "array",
            items: { type: "string" },
            description: "候选 ID 数组（action=dismiss_candidates 必填）。",
          },
          dismissCandidateIds: {
            type: "array",
            items: { type: "string" },
            description:
              "可选（create/update 可用）：保存条目同时批量标记已处理的关联候选 ID 数组。",
          },
          fields: {
            type: "object",
            additionalProperties: true,
            description:
              "结构化字段对象（禁止传 verified/verifiedAt/verifiedFields 或 __seal*）。subject 允许：legalName、creditCode、legalRepresentative、registeredCapital、establishedOn、address、phone、email、bankName、bankAccount、forbiddenAffiliates、thirdPartyHolders；record 允许：type（营业执照|资质证书|认证证书|许可证|人员证书|社保证明|业绩合同|验收证明|财务审计|纳税证明|信用证明|授权文件|其他）、title、number、issuedOn、holder、employer、validUntil（YYYY-MM-DD|长期|不适用；新版无固定营业期限营业执照可填长期待人核实）、client、projectName、amount、signedOn、files（库内相对路径数组如 files/<batchId>/...；凡含 Word 母本/PDF/散装扫描件的证照记录务必填写勿留空）、source、tags（以及仅 create 时可按源文件显式标记传入初始 inclusion: always|on_demand 与 applyWhen）；material 允许：title、tags、source、files、sourceDocx、sourceRange（以及仅 create 时可按源文件显式标记传入初始 inclusion: always|on_demand、reuseMode: verbatim|adapt、applyWhen；未明确标记时省略默认 on_demand/adapt；已有条目仅可在工作台修改策略）。",
          },
          body: { type: "string", description: "条目正文。" },
          filePath: {
            type: "string",
            description: "本地只读原件路径（action=attach_file 必填）。",
          },
        },
        output,
        async execute(
          args: Common & {
            action: string;
            kind?: string;
            id?: string;
            ids?: string[];
            dismissCandidateIds?: string[];
            fields?: Record<string, unknown>;
            body?: string;
            filePath?: string;
          },
          exec,
        ) {
          const isCandidateDismiss =
            args.action === "dismiss_candidate" ||
            args.action === "dismiss_candidates";
          const kind = args.kind ?? (isCandidateDismiss ? "material" : undefined);
          if (!kind) {
            throw new Error(
              `action=${args.action} 必须提供 kind（subject、record 或 material）。`,
            );
          }
          const data = {
            action: args.action,
            kind,
            ...(args.id === undefined ? {} : { id: args.id }),
            ...(args.ids === undefined ? {} : { ids: args.ids }),
            ...(args.dismissCandidateIds === undefined
              ? {}
              : { dismissCandidateIds: args.dismissCandidateIds }),
            ...(args.fields === undefined ? {} : { fields: args.fields }),
            ...(args.body === undefined ? {} : { body: args.body }),
            ...(args.filePath === undefined ? {} : { filePath: args.filePath }),
          };
          return {
            json: JSON.stringify(
              await executeKbCommand(host, {
                command: "save",
                ...(await kbTarget(args, exec)),
                data: data as SaveInput & { filePath?: string },
              }),
            ),
          };
        },
    }),
  );
  definitions.push(
    toolDef({
        name: "seal_kb_ingest",
        description:
          "只读入库多格式企业材料（Word/PDF/图片/表格/文本或本地目录）生成待分类候选，返回 batchId、sourceType、计数、skipped（如有）与首批候选 ID。",
        parameters: {
          ...commonParameters,
          files: {
            type: "array",
            items: { type: "string" },
            required: true,
            description:
              "非空本地文件或文件夹绝对路径数组（支持 .doc/.docx/.pdf/图片/.xlsx/.xls/.ods/.csv/.tsv/.txt/.md 及目录递归；原件只读）。",
          },
          limit: {
            type: "integer",
            description: "首批返回候选 ID 上限（1–100，默认 20）。",
          },
        },
        output,
        async execute(
          args: Common & { files: string[]; limit?: number },
          exec,
        ) {
          if (
            !Array.isArray(args.files) ||
            !args.files.length ||
            args.files.some((file) => typeof file !== "string")
          )
            throw new Error(
              "files 必须为非空文件或文件夹路径列表；请至少传入 1 个路径。",
            );
          return {
            json: JSON.stringify(
              await executeKbCommand(host, {
                command: "ingest",
                ...(await kbTarget(args, exec)),
                files: args.files,
                ...(args.limit === undefined ? {} : { limit: args.limit }),
              }),
            ),
          };
        },
    }),
  );
  return definitions;
}
