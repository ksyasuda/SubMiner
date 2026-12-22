import fs from 'node:fs';
import path from 'node:path';

type JellyfinSubtitleCacheTrack = {
  index: number;
  deliveryUrl?: string | null;
};

type FetchResponseLike = {
  ok: boolean;
  status: number;
  arrayBuffer: () => Promise<ArrayBuffer>;
};

const CACHE_PREFIX = 'subminer-jellyfin-subtitles-';

function getSubtitleExtension(deliveryUrl: string): string {
  const urlPath = (() => {
    try {
      return new URL(deliveryUrl).pathname;
    } catch {
      return deliveryUrl;
    }
  })();
  return path.extname(urlPath).slice(0, 16) || '.srt';
}

export function isMissingJellyfinSubtitle(filename: string): boolean {
  return (
    /[\\/]subminer-jellyfin-subtitles-[^\\/]+[\\/]track-\d+\.[^\\/]+$/i.test(filename) &&
    !fs.existsSync(filename)
  );
}

export function createJellyfinSubtitleCacheIo(deps: {
  userDataPath: string;
  fetch: (url: string) => Promise<FetchResponseLike>;
}) {
  // mpv can outlive SubMiner. Only prune directories in this profile's own cache.
  const root = path.join(deps.userDataPath, 'jellyfin-subtitles');
  let loadedDirs: Set<string> | null = null;
  const pending = new Set<string>();

  function handleTrackListChange(tracks: unknown[] | null): void {
    if (!tracks) {
      loadedDirs = null;
      return;
    }
    loadedDirs = new Set();
    for (const track of tracks) {
      if (!track || typeof track !== 'object' || !('external-filename' in track)) continue;
      const filename = track['external-filename'];
      if (typeof filename === 'string') {
        // mpv can normalize path separators and casing on Windows.
        loadedDirs.add(path.basename(path.dirname(filename)).toLowerCase());
      }
    }
  }

  function cleanupCachedSubtitles(): void {
    if (!loadedDirs || !fs.existsSync(root)) return;
    for (const entry of fs.readdirSync(root, { withFileTypes: true })) {
      if (!entry.isDirectory() || !entry.name.startsWith(CACHE_PREFIX)) continue;
      const dir = path.join(root, entry.name);
      if (!loadedDirs.has(entry.name.toLowerCase()) && !pending.has(dir)) {
        fs.rmSync(dir, { recursive: true, force: true });
      }
    }
  }

  async function cacheSubtitleTrack(track: JellyfinSubtitleCacheTrack): Promise<{ path: string }> {
    if (!track.deliveryUrl) throw new Error('Jellyfin subtitle track has no delivery URL');
    const response = await deps.fetch(track.deliveryUrl);
    if (!response.ok) {
      throw new Error(`Failed to download Jellyfin subtitle (HTTP ${response.status})`);
    }
    const bytes = new Uint8Array(await response.arrayBuffer());
    await fs.promises.mkdir(root, { recursive: true });
    const dir = await fs.promises.mkdtemp(path.join(root, CACHE_PREFIX));
    pending.add(dir);
    const filename = path.join(
      dir,
      `track-${track.index}${getSubtitleExtension(track.deliveryUrl)}`,
    );
    try {
      await fs.promises.writeFile(filename, bytes);
      return { path: filename };
    } catch (error) {
      await fs.promises.rm(dir, { recursive: true, force: true }).catch(() => {});
      throw error;
    } finally {
      pending.delete(dir);
    }
  }

  return { cacheSubtitleTrack, handleTrackListChange, cleanupCachedSubtitles };
}
