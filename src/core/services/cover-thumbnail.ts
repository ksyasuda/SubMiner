import { spawn } from 'node:child_process';

export function detectImageContentType(bytes: Uint8Array): string {
  if (
    bytes.length >= 8 &&
    bytes[0] === 0x89 &&
    bytes[1] === 0x50 &&
    bytes[2] === 0x4e &&
    bytes[3] === 0x47 &&
    bytes[4] === 0x0d &&
    bytes[5] === 0x0a &&
    bytes[6] === 0x1a &&
    bytes[7] === 0x0a
  ) {
    return 'image/png';
  }
  if (bytes.length >= 3 && bytes[0] === 0xff && bytes[1] === 0xd8 && bytes[2] === 0xff) {
    return 'image/jpeg';
  }
  if (
    bytes.length >= 12 &&
    bytes[0] === 0x52 &&
    bytes[1] === 0x49 &&
    bytes[2] === 0x46 &&
    bytes[3] === 0x46 &&
    bytes[8] === 0x57 &&
    bytes[9] === 0x45 &&
    bytes[10] === 0x42 &&
    bytes[11] === 0x50
  ) {
    return 'image/webp';
  }
  return 'application/octet-stream';
}

export function isProviderCover(value: unknown, provider?: 'anilist' | 'tmdb'): value is string {
  if (typeof value !== 'string' || value.length > 2048 || !URL.canParse(value)) return false;
  const url = new URL(value);
  if (url.protocol !== 'https:' || url.port || url.username || url.password) return false;
  return (
    (provider !== 'tmdb' && /^[a-z0-9-]+\.anilist\.co$/.test(url.hostname)) ||
    (provider !== 'anilist' && url.hostname === 'image.tmdb.org')
  );
}

const MAX_COVER_BYTES = 10 * 1024 * 1024;

export async function fetchCover(url: string, signal?: AbortSignal): Promise<Buffer> {
  if (!isProviderCover(url)) throw new Error('Invalid provider cover URL');
  const timeout = AbortSignal.timeout(12000);
  const response = await fetch(url, {
    redirect: 'error',
    signal: signal ? AbortSignal.any([signal, timeout]) : timeout,
  });
  return compactCover(await readCoverImage(response));
}

export async function readCoverImage(response: Response): Promise<Buffer> {
  const type = response.headers.get('content-type');
  if (
    !response.ok ||
    !response.body ||
    (type && !/^image\//i.test(type)) ||
    Number(response.headers.get('content-length')) > MAX_COVER_BYTES
  ) {
    await response.body?.cancel();
    throw new Error('Invalid cover response');
  }
  const chunks: Uint8Array[] = [];
  let size = 0;
  const reader = response.body.getReader();
  while (true) {
    const { done, value } = await reader.read();
    if (done) break;
    size += value.byteLength;
    if (size > MAX_COVER_BYTES) {
      await reader.cancel();
      throw new Error('Cover too large');
    }
    chunks.push(value);
  }
  const image = Buffer.concat(chunks, size);
  if (detectImageContentType(image) === 'application/octet-stream')
    throw new Error('Invalid cover image');
  return image;
}

export const COVER_THRESHOLD = 12 * 1024;
let retryAfter = 0;

// Keep small covers intact. Only replace a larger source if encoding saves space.
export async function compactCover(original: Buffer): Promise<Buffer> {
  if (original.length <= COVER_THRESHOLD || Date.now() < retryAfter) return original;
  const type = detectImageContentType(original);
  if (type === 'application/octet-stream') return original;
  // Our lossy WebP thumbnails are already sized for the cards.
  if (
    type === 'image/webp' &&
    original.toString('ascii', 12, 16) === 'VP8 ' &&
    original.readUIntBE(23, 3) === 0x9d012a &&
    (original.readUInt16LE(26) & 0x3fff) <= 320 &&
    (original.readUInt16LE(28) & 0x3fff) <= 448
  )
    return original;
  const codec = type === 'image/jpeg' ? 'mjpeg' : type === 'image/webp' ? 'webp' : 'png';
  return new Promise((resolve) => {
    const proc = spawn(
      'ffmpeg',
      [
        '-v',
        'error',
        '-threads',
        '1',
        '-max_pixels',
        '25000000',
        '-f',
        'image2pipe',
        '-c:v',
        codec,
        '-i',
        'pipe:0',
        '-frames:v',
        '1',
        '-filter_threads',
        '1',
        '-vf',
        "scale='min(320,iw)':'min(448,ih)':force_original_aspect_ratio=decrease:flags=lanczos",
        '-map_metadata',
        '-1',
        '-c:v',
        'libwebp',
        '-quality',
        '74',
        '-threads',
        '1',
        '-f',
        'webp',
        'pipe:1',
      ],
      { stdio: ['pipe', 'pipe', 'ignore'], timeout: 5000, windowsHide: true },
    );
    const chunks: Buffer[] = [];
    let size = 0;
    proc.stdout.on('data', (chunk: Buffer) => {
      size += chunk.length;
      if (size >= original.length) proc.kill();
      else chunks.push(chunk);
    });
    proc.on('error', () => {
      retryAfter = Date.now() + 60000;
      resolve(original);
    });
    proc.on('close', (code) =>
      resolve(code === 0 && size > 0 && size < original.length ? Buffer.concat(chunks) : original),
    );
    proc.stdin.on('error', () => {}); // The decoder can exit before consuming a malformed image.
    proc.stdin.end(original);
  });
}
