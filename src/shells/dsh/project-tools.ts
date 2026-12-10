import { defineTool } from "@deepseek-ai/dsh-tools";
import type { HostPort } from "../../core/host.js";
import {
  buildProjectToolDefinitions,
  type ToolContext,
} from "./project-tool-defs.js";

export type { ToolContext };

export function registerProjectTools(ctx: ToolContext, host: HostPort): void {
  for (const definition of buildProjectToolDefinitions(ctx, host)) {
    ctx.effect(() => ctx.tools.register(defineTool(definition)));
  }
}
