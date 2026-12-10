import * as path from "node:path";
import type { WorkflowMode } from "../../core/bid/project.js";
import type { HostPort } from "../../core/host.js";
import {
  clearTypographyFile,
  executeProjectCommandUnlocked,
  listProjectMaterials,
  readOutlineState,
  readProjectSnapshot,
  readTypographyState,
  serializedProject,
  writeOutlineFile,
  writeTypographyFile,
  type ProjectCommand,
} from "../project-service.js";

export {
  clearTypographyFile,
  listProjectMaterials,
  readOutlineState,
  readProjectSnapshot,
  readTypographyState,
  writeOutlineFile,
  writeTypographyFile,
};

function flag(args: string[], name: string, fallback?: string): string {
  const index = args.indexOf(`--${name}`);
  if (index >= 0 && args[index + 1] && !args[index + 1].startsWith("--")) {
    return args[index + 1];
  }
  if (fallback !== undefined) return fallback;
  throw new Error(`缺少 --${name}`);
}

function optionalFlag(args: string[], name: string): string | undefined {
  return args.includes(`--${name}`) ? flag(args, name) : undefined;
}

function parseJsonFlag(args: string[], name: string): unknown {
  const raw = flag(args, name);
  try {
    return JSON.parse(raw);
  } catch {
    throw new Error(`--${name} 必须是合法 JSON`);
  }
}

export function parseProjectCliArgs(args: string[]): ProjectCommand {
  const action = args[0];
  if (action === "init") {
    const root = path.resolve(flag(args, "root"));
    const tenders = args.flatMap((item, index) =>
      item === "--tender" && args[index + 1]
        ? [path.resolve(args[index + 1])]
        : [],
    );
    const workflowMode = args.includes("--workflow-mode")
      ? (flag(args, "workflow-mode") as WorkflowMode)
      : undefined;
    return {
      action: "init",
      root,
      name: flag(args, "name"),
      deadline: flag(args, "deadline"),
      ...(args.includes("--vault") ? { vaultId: flag(args, "vault") } : {}),
      ...(workflowMode !== undefined ? { workflowMode } : {}),
      tenders,
    };
  }

  const project = flag(args, "project");
  if (action === "read") {
    let onlyHints: boolean | undefined;
    const onlyHintsIndex = args.indexOf("--only-hints");
    if (onlyHintsIndex >= 0) {
      const raw = args[onlyHintsIndex + 1];
      if (raw === undefined || raw.startsWith("--")) onlyHints = true;
      else if (raw === "true") onlyHints = true;
      else if (raw === "false") onlyHints = false;
      else throw new Error("onlyHints 参数必须为布尔值");
    }
    const limit = optionalFlag(args, "limit");
    const maxChars = optionalFlag(args, "max-chars");
    const context = optionalFlag(args, "context");
    const cursor = optionalFlag(args, "cursor");
    let parsedCursor: unknown;
    if (cursor !== undefined) {
      try {
        parsedCursor = JSON.parse(cursor);
      } catch {
        throw new Error(
          "续读参数 cursor 必须是合法 JSON 对象；请去掉 cursor 从头重新读取。",
        );
      }
    }
    return {
      action: "read",
      project,
      file: flag(args, "file"),
      mode: flag(args, "mode", "blocks"),
      from: optionalFlag(args, "from"),
      to: optionalFlag(args, "to"),
      ...(onlyHints === undefined ? {} : { onlyHints }),
      query: optionalFlag(args, "query"),
      limit: limit === undefined ? undefined : Number(limit),
      maxChars: maxChars === undefined ? undefined : Number(maxChars),
      context: context === undefined ? undefined : Number(context),
      cursor: parsedCursor,
    };
  }

  if (action === "check") {
    return {
      action: "check",
      project,
      group: args.includes("--group") ? flag(args, "group") : undefined,
      offset: Number(flag(args, "offset", "0")),
      limit: Number(flag(args, "limit", "50")),
      draft: args.includes("--draft") ? flag(args, "draft") : undefined,
    };
  }

  if (action === "requirements") {
    const subAction = flag(args, "action");
    if (subAction === "list") {
      if (args.includes("--items")) {
        throw new Error("requirements list 不接受 items 参数");
      }
      return {
        action: "requirements",
        project,
        subAction,
        offset: Number(flag(args, "offset", "0")),
        limit: Number(flag(args, "limit", "50")),
      };
    }
    if (subAction === "save" || subAction === "patch") {
      if (args.includes("--offset") || args.includes("--limit")) {
        throw new Error(`requirements ${subAction} 不接受 offset 或 limit 参数`);
      }
      let parsedItems: unknown;
      try {
        parsedItems = JSON.parse(flag(args, "items"));
      } catch (error) {
        if (error instanceof Error && error.message.startsWith("缺少 --items")) {
          throw new Error("缺少 items；请提供要求条目数组进行保存。");
        }
        throw new Error("items 必须是合法的 JSON 数组");
      }
      return {
        action: "requirements",
        project,
        subAction,
        items: parsedItems,
      };
    }
    return { action: "requirements", project, subAction };
  }

  if (action === "outline") {
    for (const forbiddenFlag of [
      "--confirm",
      "--confirmed",
      "--confirmed-at",
      "--authorization",
      "--approved",
      "--verified",
      "--verified-fields",
    ]) {
      if (args.includes(forbiddenFlag)) {
        throw new Error(
          `outline 命令禁止设置确认或核实参数（${forbiddenFlag}）；确认大纲仅限工作台人工操作。`,
        );
      }
    }
    const subAction = flag(args, "action");
    if (subAction === "get" || subAction === "save" || subAction === "patch") {
      return {
        action: "outline",
        project,
        subAction,
        ...(args.includes("--volumes") ? { volumes: parseJsonFlag(args, "volumes") } : {}),
        ...(args.includes("--nodes") ? { nodes: parseJsonFlag(args, "nodes") } : {}),
        ...(args.includes("--upsert-nodes") ? { upsertNodes: parseJsonFlag(args, "upsert-nodes") } : {}),
        ...(args.includes("--remove-node-ids") ? { removeNodeIds: parseJsonFlag(args, "remove-node-ids") } : {}),
        ...(args.includes("--update-volumes") ? { updateVolumes: parseJsonFlag(args, "update-volumes") } : {}),
      };
    }
    return { action: "outline", project, subAction };
  }

  if (action === "typography") {
    const subAction = flag(args, "action", "get");
    if (subAction === "get" || subAction === "clear") {
      if (args.includes("--spec")) {
        throw new Error(`typography ${subAction} 不接受 --spec 参数`);
      }
      return { action: "typography", project, subAction };
    }
    if (subAction === "save") {
      let rawSpec: unknown;
      try {
        rawSpec = JSON.parse(flag(args, "spec"));
      } catch (error) {
        if (error instanceof Error && error.message.startsWith("缺少 --spec")) {
          throw new Error("缺少 --spec；请提供排版规范 JSON 对象进行保存。");
        }
        throw new Error("spec 必须是合法的 JSON");
      }
      return { action: "typography", project, subAction, spec: rawSpec };
    }
    return { action: "typography", project, subAction };
  }

  if (action === "extract") {
    return {
      action: "extract",
      project,
      draft: flag(args, "draft"),
      tender: flag(args, "tender"),
      ranges: JSON.parse(flag(args, "ranges")),
    };
  }

  if (action === "edit") {
    return {
      action: "edit",
      project,
      draft: flag(args, "draft"),
      ops: JSON.parse(flag(args, "ops")),
    };
  }

  throw new Error(
    "支持的 project 命令：init、read、extract、edit、check、requirements、outline、typography",
  );
}

export async function runProject(
  host: HostPort,
  args: string[],
): Promise<unknown> {
  const root = path.resolve(
    flag(args, args[0] === "init" ? "root" : "project"),
  );
  return serializedProject(root, () => runProjectUnlocked(host, args));
}

/** Owner transactions may compose ordinary edits while already holding the project queue. */
export async function runProjectUnlocked(
  host: HostPort,
  args: string[],
): Promise<unknown> {
  return executeProjectCommandUnlocked(host, parseProjectCliArgs(args));
}
