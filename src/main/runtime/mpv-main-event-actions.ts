import type { SubtitleData } from '../../types';

type AnilistPostWatchRunOptions = {
  watchedSeconds?: number;
};

type TimePosUpdateKind = 'initial' | 'playback' | 'seek';

/** Jump size that marks a time-pos change as a seek rather than normal playback. */
export const SEEK_LIKE_TIME_DELTA_SECONDS = 2.5;

function isSeekLikeTimeChange(previousTime: number | null, nextTime: number): boolean {
  if (previousTime === null || !Number.isFinite(previousTime) || !Number.isFinite(nextTime)) {
    return false;
  }
  return Math.abs(nextTime - previousTime) >= SEEK_LIKE_TIME_DELTA_SECONDS;
}

export function createHandleMpvSubtitleChangeHandler(deps: {
  resolveSubtitleText?: (text: string) => string;
  setCurrentSubText: (text: string) => void;
  getImmediateSubtitlePayload?: (text: string) => SubtitleData | null;
  emitImmediateSubtitle?: (payload: SubtitleData) => void;
  broadcastSubtitle: (payload: SubtitleData) => void;
  onSubtitleChange: (text: string) => void;
  refreshDiscordPresence: () => void;
  logDebug?: (message: string) => void;
}) {
  return ({ text: liveText }: { text: string }): void => {
    const text = deps.resolveSubtitleText?.(liveText) ?? liveText;
    deps.setCurrentSubText(text);
    const immediatePayload = deps.getImmediateSubtitlePayload?.(text) ?? null;
    if (immediatePayload) {
      deps.logDebug?.(
        `[subtitle-processing] emitted cached subtitle immediately (${text.length} chars)`,
      );
      deps.onSubtitleChange(text);
      (deps.emitImmediateSubtitle ?? deps.broadcastSubtitle)(immediatePayload);
    } else {
      if (!text.trim()) {
        deps.broadcastSubtitle({
          text,
          tokens: null,
        });
      }
      deps.onSubtitleChange(text);
    }
    deps.refreshDiscordPresence();
  };
}

export function createHandleMpvSecondarySubtitleChangeHandler(deps: {
  broadcastSecondarySubtitle: (text: string) => void;
}) {
  return ({ text }: { text: string }): void => {
    deps.broadcastSecondarySubtitle(text);
  };
}

/**
 * Schedules a character dictionary sync once per media identity. The identity is what the
 * dictionary guesses the anime from: a local file's path, or a stream's media title. mpv reports
 * a stream's title only after yt-dlp, Jellyfin or the anime browser resolves it, so the path
 * change finds no identity yet and the title change schedules the sync instead.
 */
export function createCharacterDictionarySyncTrigger(deps: {
  /** Null while the current media has no usable identity (a stream still on its URL). */
  getSyncTarget: () => string | null;
  scheduleSync: () => void;
}) {
  let lastTarget: string | null = null;
  return {
    /** Forgets the last identity, so replaying the same media syncs again. */
    reset: (): void => {
      lastTarget = null;
    },
    maybeSchedule: (): void => {
      const target = deps.getSyncTarget();
      if (!target) {
        // A file switch whose empty path mpv coalesced away still forgets the previous identity.
        lastTarget = null;
        return;
      }
      if (target === lastTarget) return;
      lastTarget = target;
      deps.scheduleSync();
    },
  };
}

export type CharacterDictionarySyncTrigger = ReturnType<
  typeof createCharacterDictionarySyncTrigger
>;

export function createHandleMpvMediaPathChangeHandler(deps: {
  updateCurrentMediaPath: (path: string) => void;
  reportJellyfinRemoteStopped: () => void;
  restoreMpvSubVisibility: () => void;
  resetSubtitleSidebarEmbeddedLayout: () => void;
  getCurrentAnilistMediaKey: () => string | null;
  resetAnilistMediaTracking: (mediaKey: string | null) => void;
  maybeProbeAnilistDuration: (mediaKey: string) => void;
  ensureAnilistMediaGuess: (mediaKey: string) => void;
  syncImmersionMediaState: () => void;
  characterDictionarySync?: CharacterDictionarySyncTrigger;
  signalAutoplayReadyIfWarm?: (path: string) => void;
  handleJellyfinMediaPathLoaded?: (path: string) => void;
  flushPlaybackPositionOnMediaPathClear?: (mediaPath: string) => void;
  refreshDiscordPresence: () => void;
}) {
  return ({ path }: { path: string | null }): void => {
    const normalizedPath = typeof path === 'string' ? path : '';
    const trimmedPath = normalizedPath.trim();
    if (!trimmedPath) {
      deps.characterDictionarySync?.reset();
      deps.flushPlaybackPositionOnMediaPathClear?.(normalizedPath);
    }
    deps.updateCurrentMediaPath(normalizedPath);
    deps.resetSubtitleSidebarEmbeddedLayout();
    if (!normalizedPath) {
      deps.reportJellyfinRemoteStopped();
      deps.restoreMpvSubVisibility();
    }
    const mediaKey = deps.getCurrentAnilistMediaKey();
    deps.resetAnilistMediaTracking(mediaKey);
    if (mediaKey) {
      deps.maybeProbeAnilistDuration(mediaKey);
      deps.ensureAnilistMediaGuess(mediaKey);
    }
    // Runs before the immersion sync: a Jellyfin episode mpv started from its playlist records
    // its stats metadata here, and the session that sync starts must already see it.
    if (trimmedPath.length > 0) {
      deps.handleJellyfinMediaPathLoaded?.(normalizedPath);
    }
    deps.syncImmersionMediaState();
    if (trimmedPath.length > 0) {
      deps.characterDictionarySync?.maybeSchedule();
      deps.signalAutoplayReadyIfWarm?.(normalizedPath);
    }
    deps.refreshDiscordPresence();
  };
}

export function createHandleMpvMediaTitleChangeHandler(deps: {
  updateCurrentMediaTitle: (title: string) => void;
  resetAnilistMediaGuessState: () => void;
  notifyImmersionTitleUpdate: (title: string) => void;
  syncImmersionMediaState: () => void;
  characterDictionarySync?: Pick<CharacterDictionarySyncTrigger, 'maybeSchedule'>;
  refreshDiscordPresence: () => void;
}) {
  return ({ title }: { title: string | null }): void => {
    const normalizedTitle = typeof title === 'string' ? title : '';
    deps.updateCurrentMediaTitle(normalizedTitle);
    deps.resetAnilistMediaGuessState();
    deps.notifyImmersionTitleUpdate(normalizedTitle);
    deps.syncImmersionMediaState();
    deps.characterDictionarySync?.maybeSchedule();
    deps.refreshDiscordPresence();
  };
}

export function createHandleMpvTimePosChangeHandler(deps: {
  recordPlaybackPosition: (time: number) => void;
  reportJellyfinRemoteProgress: (forceImmediate: boolean) => void;
  refreshDiscordPresence: () => void;
  maybeRunAnilistPostWatchUpdate?: (options?: AnilistPostWatchRunOptions) => Promise<void>;
  logError?: (message: string, error: unknown) => void;
  onTimePosUpdate?: (time: number, kind: TimePosUpdateKind) => void;
  consumeExplicitSeek?: () => boolean;
}) {
  let lastObservedTime: number | null = null;

  return ({ time }: { time: number }): void => {
    const explicitSeek = deps.consumeExplicitSeek?.() ?? false;
    const updateKind: TimePosUpdateKind =
      lastObservedTime === null
        ? 'initial'
        : explicitSeek || isSeekLikeTimeChange(lastObservedTime, time)
          ? 'seek'
          : 'playback';
    const forceImmediate = updateKind === 'seek';
    if (Number.isFinite(time)) {
      lastObservedTime = time;
    }
    deps.recordPlaybackPosition(time);
    deps.reportJellyfinRemoteProgress(forceImmediate);
    deps.refreshDiscordPresence();
    void deps.maybeRunAnilistPostWatchUpdate?.({ watchedSeconds: time }).catch((error) => {
      deps.logError?.('AniList post-watch update failed unexpectedly', error);
    });
    deps.onTimePosUpdate?.(time, updateKind);
  };
}

export function createHandleMpvPauseChangeHandler(deps: {
  recordPauseState: (paused: boolean) => void;
  reportJellyfinRemoteProgress: (forceImmediate: boolean) => void;
  refreshDiscordPresence: () => void;
}) {
  return ({ paused }: { paused: boolean }): void => {
    deps.recordPauseState(paused);
    deps.reportJellyfinRemoteProgress(true);
    deps.refreshDiscordPresence();
  };
}

export function createHandleMpvSubtitleMetricsChangeHandler(deps: {
  updateSubtitleRenderMetrics: (patch: Record<string, unknown>) => void;
}) {
  return ({ patch }: { patch: Record<string, unknown> }): void => {
    deps.updateSubtitleRenderMetrics(patch);
  };
}

export function createHandleMpvSecondarySubtitleVisibilityHandler(deps: {
  setPreviousSecondarySubVisibility: (visible: boolean) => void;
}) {
  return ({ visible }: { visible: boolean }): void => {
    deps.setPreviousSecondarySubVisibility(visible);
  };
}
