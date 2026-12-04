import { NodeHostPort } from "../node-host.js";
import {
  buildSealRuntimeContext,
  buildSealWorkspaceSection,
  resolveSealSessionCwd,
} from "./context-provider.js";
import { registerProjectTools, type ToolContext } from "./project-tools.js";
import { SEAL_BID_SKILL } from "./seal-bid-skill.js";
import { SEAL_KB_SKILL } from "./seal-kb-skill.js";
import {
  WorkbenchHost,
  registerWorkbenchRoutes,
  type OwnerConnection,
} from "./workbench-host.js";

export const name = "seal-workbench";
export const inject = ["tools", "workingDirectory"];

interface SkillsRegistry {
  register(skill: typeof SEAL_BID_SKILL): () => void;
}

interface SystemPromptRegistry {
  section(definition: {
    name: string;
    order: number;
    text: string | ((context: unknown) => string);
    interpolate?: boolean;
    retirement?: string;
  }): () => void;
  context(definition: {
    name: string;
    order: number;
    text: string | ((context: unknown) => string);
    interpolate?: boolean;
    required?: boolean;
  }): () => void;
}

export function apply(
  ctx: ToolContext & {
    inject(
      dependencies: ["connection"],
      operation: (context: {
        connection: OwnerConnection;
        effect(operation: () => () => Promise<void>): unknown;
      }) => void,
    ): unknown;
    inject(
      dependencies: ["skills"],
      operation: (context: {
        skills: SkillsRegistry;
        effect(operation: () => () => void): unknown;
      }) => void,
    ): unknown;
    inject(
      dependencies: ["systemPrompt"],
      operation: (context: {
        systemPrompt: SystemPromptRegistry;
        effect(operation: () => () => void): unknown;
      }) => void,
    ): unknown;
  },
): void {
  const host = new NodeHostPort();
  registerProjectTools(ctx, host);
  ctx.inject(["connection"], (context) => {
    const routes = registerWorkbenchRoutes(
      context.connection,
      new WorkbenchHost(host),
    );
    for (const dispose of routes) context.effect(() => dispose);
  });
  ctx.inject(["skills"], (context) => {
    const disposeBid = context.skills.register(SEAL_BID_SKILL);
    const disposeKb = context.skills.register(SEAL_KB_SKILL);
    context.effect(() => () => {
      disposeBid();
      disposeKb();
    });
  });
  ctx.inject(["systemPrompt"], (context) => {
    const disposeSection = context.systemPrompt.section({
      name: "seal:workspace",
      order: 650,
      interpolate: false,
      text: (assembleContext) =>
        buildSealWorkspaceSection(resolveSealSessionCwd(assembleContext)),
      retirement: "当前会话已离开 Seal 工作区，不再适用 Seal 编制规范。",
    });
    const disposeContext = context.systemPrompt.context({
      name: "seal:project-state",
      order: 250,
      interpolate: false,
      required: true,
      text: (assembleContext) =>
        buildSealRuntimeContext(resolveSealSessionCwd(assembleContext)),
    });
    context.effect(() => () => {
      disposeSection();
      disposeContext();
    });
  });
}
