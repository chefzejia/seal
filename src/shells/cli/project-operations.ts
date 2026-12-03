import path from "node:path";
import fs from "node:fs/promises";
import { createPathMutex } from "../shell-shared.js";

/** Tools and owner UI share this queue for a physical project. */
export const serializedProject = createPathMutex((root) =>
  physicalPath(path.resolve(root)),
);

async function physicalPath(root: string): Promise<string> {
  try {
    return await fs.realpath(root);
  } catch (error) {
    if ((error as NodeJS.ErrnoException).code !== "ENOENT") throw error;
    const parent = path.dirname(root);
    if (parent === root) throw error;
    return path.join(await physicalPath(parent), path.basename(root));
  }
}
