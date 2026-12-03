/** Shared shell-layer synchronization, concurrency, and media/MIME definitions. */

/** Map items with bounded concurrency while preserving exact input order. */
export async function mapWithConcurrency<T, R>(
  items: readonly T[],
  concurrency: number,
  worker: (item: T, index: number) => Promise<R>,
): Promise<R[]> {
  if (items.length === 0) return [];
  const limit = Math.max(1, Math.floor(concurrency));
  const results = new Array<R>(items.length);
  let nextIndex = 0;
  const runWorker = async () => {
    while (nextIndex < items.length) {
      const index = nextIndex++;
      results[index] = await worker(items[index], index);
    }
  };
  await Promise.all(
    Array.from({ length: Math.min(limit, items.length) }, () => runWorker()),
  );
  return results;
}

export function createPathMutex(
  normalizeKey: (root: string) => Promise<string> | string,
): <T>(root: string, operation: () => Promise<T>) => Promise<T> {
  const queues = new Map<string, Promise<unknown>>();
  return async <T>(root: string, operation: () => Promise<T>): Promise<T> => {
    const key = await normalizeKey(root);
    const previous = queues.get(key) ?? Promise.resolve();
    const next = previous.catch(() => {}).then(operation);
    queues.set(key, next);
    try {
      return await next;
    } finally {
      if (queues.get(key) === next) queues.delete(key);
    }
  };
}

export const BASIC_IMAGE_MIMES: Readonly<Record<string, string>> = {
  ".png": "image/png",
  ".jpg": "image/jpeg",
  ".jpeg": "image/jpeg",
  ".gif": "image/gif",
  ".bmp": "image/bmp",
  ".tif": "image/tiff",
  ".tiff": "image/tiff",
  ".webp": "image/webp",
};

export const BASIC_IMAGE_EXTS: ReadonlySet<string> = new Set(
  Object.keys(BASIC_IMAGE_MIMES),
);

export const VECTOR_AND_IMAGE_MIMES: Readonly<Record<string, string>> = {
  ...BASIC_IMAGE_MIMES,
  ".svg": "image/svg+xml",
  ".wmf": "image/x-wmf",
  ".emf": "image/x-emf",
};

export const DOCUMENT_ASSET_MIMES: Readonly<Record<string, string>> = {
  ...BASIC_IMAGE_MIMES,
  ".svg": "image/svg+xml",
  ".pdf": "application/pdf",
};

export const OUTLINE_MATERIAL_MIMES: Readonly<Record<string, string>> = {
  ...DOCUMENT_ASSET_MIMES,
  ".docx":
    "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
  ".txt": "text/plain; charset=utf-8",
  ".md": "text/markdown; charset=utf-8",
};

export const ALLOWED_OUTLINE_MATERIAL_EXTS: ReadonlySet<string> = new Set([
  ...BASIC_IMAGE_EXTS,
  ".pdf",
  ".docx",
  ".txt",
  ".md",
]);

export const OUTLINE_IMAGE_EXTENSIONS: ReadonlySet<string> = new Set([
  ...Object.keys(VECTOR_AND_IMAGE_MIMES),
  ".avif",
  ".heic",
]);
