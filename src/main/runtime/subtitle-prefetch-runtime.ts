import type { SubtitlePrefetchInitController } from './subtitle-prefetch-init';
import { isMissingJellyfinSubtitle } from './jellyfin-subtitle-cache-io';
import { buildSubtitleSidebarSourceKey } from './subtitle-prefetch-source';

type MpvSubtitleTrackLike = {
  type?: unknown;
  id?: unknown;
  selected?: unknown;
  external?: unknown;
  codec?: unknown;
  'ff-index'?: unknown;
  'external-filename'?: unknown;
};

type ActiveSubtitleSidebarSource = {
  path: string;
  sourceKey: string;
  cleanup?: () => Promise<void>;
};

function parseTrackId(value: unknown): number | null {
  if (typeof value === 'number' && Number.isInteger(value)) {
    return value;
  }
  if (typeof value === 'string') {
    const parsed = Number(value.trim());
    return Number.isInteger(parsed) ? parsed : null;
  }
  return null;
}

function isRemoteMediaUrl(value: string): boolean {
  try {
    const url = new URL(value);
    return url.protocol === 'http:' || url.protocol === 'https:';
  } catch {
    return false;
  }
}

function getActiveSubtitleTrack(
  currentTrackRaw: unknown,
  trackListRaw: unknown,
  sidRaw: unknown,
  allowSelectedFallback: boolean,
): MpvSubtitleTrackLike | null {
  if (currentTrackRaw && typeof currentTrackRaw === 'object') {
    const track = currentTrackRaw as MpvSubtitleTrackLike;
    if (track.type === undefined || track.type === 'sub') {
      return track;
    }
  }

  const sid = parseTrackId(sidRaw);
  if (!Array.isArray(trackListRaw)) {
    return null;
  }

  const bySid =
    sid === null
      ? null
      : ((trackListRaw.find((entry: unknown) => {
          if (!entry || typeof entry !== 'object') {
            return false;
          }
          const track = entry as MpvSubtitleTrackLike;
          return track.type === 'sub' && parseTrackId(track.id) === sid;
        }) as MpvSubtitleTrackLike | undefined) ?? null);
  if (bySid) {
    return bySid;
  }

  if (!allowSelectedFallback) {
    return null;
  }

  return (
    (trackListRaw.find((entry: unknown) => {
      if (!entry || typeof entry !== 'object') {
        return false;
      }
      const track = entry as MpvSubtitleTrackLike;
      return track.type === 'sub' && track.selected === true;
    }) as MpvSubtitleTrackLike | undefined) ?? null
  );
}

export function createResolveActiveSubtitleSidebarSourceHandler(deps: {
  getFfmpegPath: () => string;
  extractInternalSubtitleTrack: (
    ffmpegPath: string,
    videoPath: string,
    track: MpvSubtitleTrackLike,
  ) => Promise<{ path: string; cleanup: () => Promise<void> } | null>;
  logDebug?: (message: string) => void;
}) {
  return async (input: {
    currentExternalFilenameRaw: unknown;
    currentTrackRaw: unknown;
    trackListRaw: unknown;
    sidRaw: unknown;
    videoPath: string;
    allowSelectedFallback?: boolean;
  }): Promise<ActiveSubtitleSidebarSource | null> => {
    const currentExternalFilename =
      typeof input.currentExternalFilenameRaw === 'string'
        ? input.currentExternalFilenameRaw.trim()
        : '';
    const track = getActiveSubtitleTrack(
      input.currentTrackRaw,
      input.trackListRaw,
      input.sidRaw,
      input.allowSelectedFallback !== false,
    );
    const externalFilename =
      currentExternalFilename ||
      (typeof track?.['external-filename'] === 'string' ? track['external-filename'].trim() : '');
    if (externalFilename) {
      if (isMissingJellyfinSubtitle(externalFilename)) return null;
      return { path: externalFilename, sourceKey: externalFilename };
    }
    if (!track) {
      deps.logDebug?.('[subtitle-prefetch] no active subtitle track selected yet');
      return null;
    }

    // Network-mounted files extract like local ones: demuxing reads the whole
    // container (~10s/GB on gigabit), which a LAN handles alongside playback.
    // Only true remote URLs have no on-disk container to demux.
    if (isRemoteMediaUrl(input.videoPath)) {
      deps.logDebug?.('[subtitle-prefetch] skipping internal subtitle extraction for remote media');
      return null;
    }

    const extracted = await deps.extractInternalSubtitleTrack(
      deps.getFfmpegPath(),
      input.videoPath,
      track,
    );
    if (!extracted) {
      deps.logDebug?.(
        `[subtitle-prefetch] internal subtitle extraction unavailable (codec=${String(track.codec ?? 'unknown')}, ff-index=${String(track['ff-index'] ?? 'unknown')})`,
      );
      return null;
    }

    return {
      ...extracted,
      sourceKey: buildSubtitleSidebarSourceKey(input.videoPath, track, extracted.path),
    };
  };
}

export function createRefreshSubtitlePrefetchFromActiveTrackHandler(deps: {
  getMpvClient: () => {
    connected?: boolean;
    requestProperty: (name: string) => Promise<unknown>;
  } | null;
  getLastObservedTimePos: () => number;
  shouldKeepExistingCuesOnMissingSource?: (videoPath: string) => boolean | Promise<boolean>;
  subtitlePrefetchInitController: SubtitlePrefetchInitController;
  resolveActiveSubtitleSidebarSource: (
    input: Parameters<ReturnType<typeof createResolveActiveSubtitleSidebarSourceHandler>>[0],
  ) => Promise<ActiveSubtitleSidebarSource | null>;
  logDebug?: (message: string) => void;
  logWarn?: (message: string) => void;
}) {
  return async (): Promise<void> => {
    const client = deps.getMpvClient();
    if (!client?.connected) {
      deps.logDebug?.('[subtitle-prefetch] skipped refresh: mpv client not connected');
      return;
    }

    try {
      const [currentExternalFilenameRaw, currentTrackRaw, trackListRaw, sidRaw, videoPathRaw] =
        await Promise.all([
          client.requestProperty('current-tracks/sub/external-filename').catch(() => null),
          client.requestProperty('current-tracks/sub').catch(() => null),
          client.requestProperty('track-list'),
          client.requestProperty('sid'),
          client.requestProperty('path'),
        ]);
      const videoPath = typeof videoPathRaw === 'string' ? videoPathRaw : '';
      if (!videoPath) {
        deps.logDebug?.('[subtitle-prefetch] skipped refresh: no media path');
        deps.subtitlePrefetchInitController.cancelPendingInit();
        return;
      }

      const resolvedSource = await deps.resolveActiveSubtitleSidebarSource({
        currentExternalFilenameRaw,
        currentTrackRaw,
        trackListRaw,
        sidRaw,
        videoPath,
      });
      if (!resolvedSource) {
        if ((await deps.shouldKeepExistingCuesOnMissingSource?.(videoPath)) === true) {
          deps.logDebug?.(
            '[subtitle-prefetch] no active subtitle source resolved; keeping existing cues',
          );
          return;
        }
        deps.logDebug?.(
          '[subtitle-prefetch] no active subtitle source resolved; cancelling prefetch',
        );
        deps.subtitlePrefetchInitController.cancelPendingInit();
        return;
      }

      try {
        await deps.subtitlePrefetchInitController.initSubtitlePrefetch(
          resolvedSource.path,
          deps.getLastObservedTimePos(),
          resolvedSource.sourceKey,
        );
      } finally {
        await resolvedSource.cleanup?.();
      }
    } catch (error) {
      deps.logWarn?.(
        `[subtitle-prefetch] failed to refresh from active track: ${
          error instanceof Error ? error.message : String(error)
        }`,
      );
    }
  };
}
