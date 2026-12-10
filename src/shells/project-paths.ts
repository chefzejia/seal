import { createHash } from "node:crypto";
import { lstat, readFile, realpath } from "node:fs/promises";
import * as path from "node:path";
import type { HostPort } from "../core/host.js";
import type { BidLedger, readProject } from "../core/bid/project.js";
import { parseRequirements, type RequirementsState } from "../core/bid/requirements.js";
import { parseOutline, type OutlineState } from "../core/bid/outline.js";
import { parseTypographySpec, type TypographyState } from "../core/docx/typography.js";

export function nativeSha256Hex(data: Uint8Array | string): string {
  return createHash("sha256").update(data).digest("hex");
}

export async function physicalProjectPath(root: string): Promise<string> {
  try {
    return await realpath(root);
  } catch (error) {
    if ((error as NodeJS.ErrnoException).code !== "ENOENT") throw error;
    const parent = path.dirname(root);
    if (parent === root) throw error;
    return path.join(await physicalProjectPath(parent), path.basename(root));
  }
}

export function volume(value: string): string {
  if (!/^[\p{L}\p{N}_ -]{1,100}$/u.test(value))
    throw new Error(
      "分册名称包含非法字符；请使用 1–100 位字母、数字、空格、下划线或连字符。",
    );
  return value;
}

export async function inspectProjectJsonFile(
  root: string,
  filename: string,
): Promise<
  | { status: "missing"; target: string }
  | { status: "regular"; physicalTarget: string }
  | { status: "invalid"; reason: string }
> {
  const target = path.join(root, filename);
  try {
    const info = await lstat(target);
    if (!info.isFile() || info.isSymbolicLink()) {
      return { status: "invalid", reason: `${filename} 不是项目内的普通文件` };
    }
    const [physicalRoot, physicalTarget] = await Promise.all([
      realpath(root),
      realpath(target),
    ]);
    if (physicalTarget !== path.join(physicalRoot, filename)) {
      return { status: "invalid", reason: `${filename} 路径越界` };
    }
    return { status: "regular", physicalTarget };
  } catch (error) {
    if ((error as NodeJS.ErrnoException).code === "ENOENT") {
      return { status: "missing", target };
    }
    return {
      status: "invalid",
      reason: error instanceof Error ? error.message : String(error),
    };
  }
}

export async function readProjectJsonState<T>(
  root: string,
  filename: string,
  parse: (text: string) => T,
): Promise<T | { kind: "missing" } | { kind: "error"; reason: string }> {
  const inspected = await inspectProjectJsonFile(root, filename);
  if (inspected.status === "missing") return { kind: "missing" };
  if (inspected.status === "invalid") {
    return { kind: "error", reason: inspected.reason };
  }
  try {
    const bytes = await readFile(inspected.physicalTarget);
    const text = new TextDecoder("utf-8", { fatal: true }).decode(bytes);
    return parse(text);
  } catch (error) {
    return {
      kind: "error",
      reason: error instanceof Error ? error.message : String(error),
    };
  }
}

export async function readOutlineState(root: string): Promise<OutlineState> {
  return readProjectJsonState(root, "outline.json", parseOutline);
}

/** Read and validate project-level typography.json, failing closed on symlinks or invalid data. */
export async function readTypographyState(root: string): Promise<TypographyState> {
  return readProjectJsonState(root, "typography.json", parseTypographySpec);
}

export async function readRequirementsState(root: string): Promise<RequirementsState> {
  return readProjectJsonState(root, "requirements.json", parseRequirements);
}

export async function registeredTenderSources(
  root: string,
  project: Awaited<ReturnType<typeof readProject>>,
  ledger: BidLedger,
): Promise<Map<string, Uint8Array>> {
  const sources = new Map<string, Uint8Array>();
  for (const tender of project.tenders) {
    try {
      const bytes = await readFile(await existing(root, tender.copy));
      if (ledger.tenders?.[tender.copy] === nativeSha256Hex(bytes))
        sources.set(tender.copy, bytes);
    } catch {
      /* A registered but unavailable source is reported by C14 or save validation. */
    }
  }
  return sources;
}

export function inside(root: string, target: string): boolean {
  const relative = path.relative(root, target);
  return (
    relative !== "" &&
    relative !== ".." &&
    !relative.startsWith(`..${path.sep}`) &&
    !path.isAbsolute(relative)
  );
}

export async function existing(root: string, relative: string): Promise<string> {
  if (path.isAbsolute(relative)) throw new Error("文件必须位于项目目录内");
  const result = await realpath(path.resolve(root, relative));
  if (!inside(root, result)) throw new Error("文件必须位于项目目录内");
  return result;
}

export async function draftPath(
  root: string,
  name: string,
  base = false,
): Promise<string> {
  const directory = await realpath(path.join(root, "draft"));
  if (!inside(root, directory)) throw new Error("分册目录不在项目内");
  return path.join(directory, `${volume(name)}${base ? ".base" : ""}.docx`);
}

export async function ledgerAt(root: string): Promise<unknown> {
  let content: string;
  try {
    content = await readFile(await existing(root, "ledger.json"), "utf8");
  } catch (error) {
    if ((error as NodeJS.ErrnoException).code === "ENOENT") return null;
    throw error;
  }
  try {
    return JSON.parse(content);
  } catch {
    return { malformed: content };
  }
}

export async function readBase(root: string, file: string): Promise<Uint8Array> {
  try {
    return await readFile(await existing(root, path.relative(root, file)));
  } catch (error) {
    if ((error as NodeJS.ErrnoException).code === "ENOENT")
      return new Uint8Array();
    throw error;
  }
}

export async function ledgerKey(host: HostPort): Promise<Uint8Array> {
  const key = await host.authorizationKey?.(true);
  if (!key) throw new Error("宿主不支持台账密钥");
  return key;
}

export function asStringList(value: unknown): string[] {
  if (Array.isArray(value))
    return value.filter((item): item is string => typeof item === "string");
  return typeof value === "string" && value ? [value] : [];
}

export async function anchorAt(
  host: HostPort,
  root: string,
  create: boolean,
): Promise<{ path: string; value: unknown }> {
  if (!host.ledgerAnchorPath) throw new Error("宿主不支持台账锚点");
  const file = await host.ledgerAnchorPath(root, create);
  try {
    const info = await lstat(file);
    if (!info.isFile() || info.isSymbolicLink())
      throw new Error("台账锚点不是普通文件");
    const content = await readFile(file, "utf8");
    try {
      return { path: file, value: JSON.parse(content) };
    } catch {
      return { path: file, value: null };
    }
  } catch (error) {
    if ((error as NodeJS.ErrnoException).code === "ENOENT")
      return { path: file, value: null };
    throw error;
  }
}

export function projectMutationIsolationTargets(
  root: string,
  project: Awaited<ReturnType<typeof readProject>>,
) {
  return {
    files: project.tenders.map((item) => path.resolve(root, item.copy)),
    directories: [path.join(root, "tender"), path.join(root, "draft")],
  };
}
