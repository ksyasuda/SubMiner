import { toMediaIdentityPath } from '../../shared/media-identity';

type ResolvedConfigLike = {
  immersionTracking?: {
    dbPath?: string | null;
  };
};

type ImmersionTrackerLike = {
  handleMediaChange: (path: string | null, title: string | null) => void;
};

type MpvClientLike = {
  currentVideoPath?: string | null;
  connected?: boolean;
  requestProperty?: (name: string) => Promise<unknown>;
};

type ImmersionMediaState = {
  path: string | null;
  title: string | null;
};

export type ImmersionMediaRuntimeDeps = {
  getResolvedConfig: () => ResolvedConfigLike;
  defaultImmersionDbPath: string;
  getTracker: () => ImmersionTrackerLike | null;
  getMpvClient: () => MpvClientLike | null;
  getCurrentMediaPath: () => string | null | undefined;
  getCurrentMediaTitle: () => string | null | undefined;
  sleep?: (ms: number) => Promise<void>;
  seedWaitMs?: number;
  seedAttempts?: number;
  clearDelayMs?: number;
  logDebug: (message: string) => void;
  logInfo: (message: string) => void;
};

function trimToNull(value: string | null | undefined): string | null {
  if (typeof value !== 'string') return null;
  const trimmed = value.trim();
  return trimmed.length > 0 ? trimmed : null;
}

async function readMpvPropertyAsString(
  mpvClient: MpvClientLike | null | undefined,
  propertyName: string,
): Promise<string | null> {
  if (!mpvClient?.requestProperty) {
    return null;
  }
  try {
    const value = await mpvClient.requestProperty(propertyName);
    return typeof value === 'string' ? trimToNull(value) : null;
  } catch {
    return null;
  }
}

export function createImmersionMediaRuntime(deps: ImmersionMediaRuntimeDeps): {
  getConfiguredDbPath: () => string;
  seedFromCurrentMedia: () => Promise<void>;
  syncFromCurrentMediaState: () => void;
} {
  const sleep = deps.sleep ?? ((ms: number) => new Promise((resolve) => setTimeout(resolve, ms)));
  const waitMs = deps.seedWaitMs ?? 250;
  const attempts = deps.seedAttempts ?? 120;
  let seed: AbortController | undefined;
  let activeTracker: ImmersionTrackerLike | undefined;
  let clearTimer: ReturnType<typeof setTimeout> | undefined;

  const endPlayback = () => {
    clearTimeout(clearTimer);
    clearTimer = undefined;
    const tracker = activeTracker;
    try {
      if (tracker && tracker === deps.getTracker()) tracker.handleMediaChange(null, null);
      activeTracker = undefined;
    } catch (error) {
      deps.logInfo(`Could not end playback. Retrying in one second. ${String(error)}`);
      clearTimer = setTimeout(endPlayback, 1000);
      clearTimer.unref();
    }
  };

  const startPlayback = (tracker: ImmersionTrackerLike, path: string, title: string | null) => {
    clearTimeout(clearTimer);
    clearTimer = undefined;
    seed?.abort();
    tracker.handleMediaChange(path, title);
    activeTracker = tracker;
  };

  const getConfiguredDbPath = (): string => {
    const configuredDbPath = trimToNull(deps.getResolvedConfig().immersionTracking?.dbPath);
    return configuredDbPath ?? deps.defaultImmersionDbPath;
  };

  const getCurrentMpvMediaStateForTracker = async (): Promise<ImmersionMediaState> => {
    const statePath = trimToNull(deps.getCurrentMediaPath());
    const stateTitle = trimToNull(deps.getCurrentMediaTitle());
    if (statePath) {
      return {
        path: statePath,
        title: stateTitle,
      };
    }

    const mpvClient = deps.getMpvClient();
    const trackedPath = trimToNull(mpvClient?.currentVideoPath);
    if (trackedPath) {
      return {
        path: trackedPath,
        title: stateTitle,
      };
    }

    const [pathFromProperty, filenameFromProperty, titleFromProperty] = await Promise.all([
      readMpvPropertyAsString(mpvClient, 'path'),
      readMpvPropertyAsString(mpvClient, 'filename'),
      readMpvPropertyAsString(mpvClient, 'media-title'),
    ]);

    return {
      path: pathFromProperty || filenameFromProperty || null,
      title: stateTitle || titleFromProperty || null,
    };
  };

  const seedFromCurrentMedia = async (): Promise<void> => {
    const tracker = deps.getTracker();
    if (!tracker) {
      deps.logDebug('Immersion tracker seeding skipped: tracker not initialized.');
      return;
    }
    if (seed && !seed.signal.aborted) {
      deps.logDebug('Immersion tracker seeding already in progress; skipping duplicate call.');
      return;
    }
    deps.logDebug('Starting immersion tracker media-state seed loop.');
    const current = new AbortController();
    seed = current;

    try {
      for (let attempt = 0; attempt < attempts; attempt += 1) {
        if (current.signal.aborted) return;
        const mediaState = await getCurrentMpvMediaStateForTracker();
        if (current.signal.aborted) return;
        if (mediaState.path && deps.getMpvClient()?.connected !== false) {
          deps.logInfo(
            `Seeded immersion tracker media state at attempt ${attempt + 1}/${attempts}: ${toMediaIdentityPath(mediaState.path)}`,
          );
          startPlayback(tracker, mediaState.path, mediaState.title);
          return;
        }

        const mpvClient = deps.getMpvClient();
        if (!mpvClient || !mpvClient.connected) {
          await sleep(waitMs);
          continue;
        }
        if (attempt < attempts - 1) {
          await sleep(waitMs);
        }
      }

      deps.logInfo(
        'Immersion tracker seed failed: media path still unavailable after startup warmup',
      );
    } finally {
      if (seed === current) seed = undefined;
    }
  };

  const syncFromCurrentMediaState = (): void => {
    const tracker = deps.getTracker();
    if (!tracker) {
      deps.logDebug('Immersion tracker sync skipped: tracker not initialized yet.');
      return;
    }

    const client = deps.getMpvClient();
    if (client?.connected === false) {
      seed?.abort();
      endPlayback();
      return;
    }
    const path = trimToNull(deps.getCurrentMediaPath()) || trimToNull(client?.currentVideoPath);
    if (path) {
      startPlayback(tracker, path, trimToNull(deps.getCurrentMediaTitle()));
    } else if (activeTracker) {
      // mpv briefly clears the path while advancing a playlist.
      if (!clearTimer) clearTimer = setTimeout(endPlayback, deps.clearDelayMs ?? 500);
    } else {
      void seedFromCurrentMedia();
    }
  };

  return {
    getConfiguredDbPath,
    seedFromCurrentMedia,
    syncFromCurrentMediaState,
  };
}
