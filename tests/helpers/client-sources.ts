import fs from "node:fs/promises";
import path from "node:path";

/** List and concatenate `src/shells/dsh/client.ts` plus every module under `src/shells/dsh/client/`. */
export async function listDshClientFiles(): Promise<string[]> {
  const entry = path.resolve("src/shells/dsh/client.ts");
  const dir = path.resolve("src/shells/dsh/client");
  const entries = await fs.readdir(dir, { withFileTypes: true });
  const modules = entries
    .filter((item) => item.isFile() && item.name.endsWith(".ts"))
    .map((item) => path.join(dir, item.name))
    .sort();
  return [entry, ...modules];
}

export async function readDshClientSources(): Promise<string> {
  const files = await listDshClientFiles();
  const contents = await Promise.all(
    files.map((file) => fs.readFile(file, "utf8")),
  );
  return contents.join("\n");
}
