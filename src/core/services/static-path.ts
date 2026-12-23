import { resolve, sep } from 'node:path';

/**
 * Maps a URL path to a file path inside `rootDir`, or null when it is malformed or points
 * outside that folder. `/` maps to index.html. The file itself may not exist.
 */
export function resolveStaticPath(rootDir: string, requestPath: string): string | null {
  const absoluteRoot = resolve(rootDir);
  let decodedPath: string;
  try {
    decodedPath = decodeURIComponent(requestPath.replace(/^\/+/, '') || 'index.html');
  } catch {
    return null;
  }
  if (decodedPath.includes('\0')) return null;
  const absolutePath = resolve(absoluteRoot, decodedPath);
  return absolutePath.startsWith(`${absoluteRoot}${sep}`) ? absolutePath : null;
}
