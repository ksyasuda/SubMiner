import { createHash } from 'node:crypto';
import { stat, open } from 'node:fs/promises';
import path from 'node:path';
export { readNfo } from '../../core/services/library-nfo';
import { compactCover, detectImageContentType } from '../../core/services/cover-thumbnail';
export type { LocalDetails } from '../../core/services/immersion-tracker/library-catalog';
export function findPoster(files: Map<string, string>, bases: string[], thumb?: string) {
  // Only regular files enumerated in this folder are eligible, never a path
  // or network URL supplied by a sidecar.
  for (const base of bases) {
    for (const ext of ['jpg', 'png', 'webp', 'jpeg']) {
      const file = files.get(base.toLowerCase() + '.' + ext);
      if (file) return file;
    }
  }
  if (thumb && /\.(jpg|jpeg|webp|png)$/i.test(thumb)) return files.get(thumb.toLowerCase());
  return undefined;
}

export async function localPoster(
  file: string,
  has: (key: string) => boolean,
  save: (key: string, image: Buffer) => void,
) {
  try {
    const { size, mtimeMs } = await stat(file);
    const limit = 16 * 1024 * 1024;
    if (!size || size > limit) return;
    const key =
      'local:' +
      createHash('sha256')
        .update(JSON.stringify([path.resolve(file), size, mtimeMs]))
        .digest('hex');
    if (!has(key)) {
      const handle = await open(file, 'r');
      const image = Buffer.allocUnsafe(size + 1);
      let offset = 0;
      try {
        while (offset < image.length) {
          const { bytesRead } = await handle.read(image, offset, image.length - offset);
          if (!bytesRead) break;
          offset += bytesRead;
        }
      } finally {
        await handle.close();
      }
      if (offset !== size) return;
      const bytes = image.subarray(0, size);
      if (detectImageContentType(bytes) === 'application/octet-stream') return;
      const cover = await compactCover(bytes);
      if (cover.length > 1024 * 1024) return;
      save(key, cover);
    }
    return key;
  } catch {
    return;
  }
}
