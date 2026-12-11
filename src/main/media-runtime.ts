import { updateCurrentMediaPath } from '../core/services';
import { sanitizeMediaTitle } from '../shared/media-identity';

import type { SubtitlePosition } from '../types';

export interface MediaRuntimeDeps {
  isRemoteMediaPath: (mediaPath: string) => boolean;
  loadSubtitlePosition: () => SubtitlePosition | null;
  getCurrentMediaPath: () => string | null;
  getPendingSubtitlePosition: () => SubtitlePosition | null;
  getSubtitlePositionsDir: () => string;
  setCurrentMediaPath: (mediaPath: string | null) => void;
  clearPendingSubtitlePosition: () => void;
  setSubtitlePosition: (position: SubtitlePosition | null) => void;
  broadcastSubtitlePosition: (position: SubtitlePosition | null) => void;
  getCurrentMediaTitle: () => string | null;
  setCurrentMediaTitle: (title: string | null) => void;
}

export interface MediaRuntimeService {
  updateCurrentMediaPath: (mediaPath: unknown) => void;
  updateCurrentMediaTitle: (mediaTitle: unknown) => void;
  resolveMediaPathForJimaku: (mediaPath: string | null) => string | null;
  /** The identity the character dictionary syncs against, or null while it is unknown. */
  resolveCurrentMediaIdentity: () => string | null;
}

export function createMediaRuntimeService(deps: MediaRuntimeDeps): MediaRuntimeService {
  const resolveMediaPathForJimaku = (mediaPath: string | null): string | null =>
    mediaPath && deps.isRemoteMediaPath(mediaPath)
      ? sanitizeMediaTitle(deps.getCurrentMediaTitle())
      : sanitizeMediaTitle(mediaPath);

  return {
    updateCurrentMediaPath(mediaPath: unknown): void {
      // A remote path keeps a title set before mpv loaded it (Jellyfin sets one ahead), but a
      // title that outlived a different path belongs to the media before it. mpv usually reports
      // an empty path between files, which clears it too, but that update can be coalesced away.
      // A forced title cleared here is not lost: the mpv protocol re-reads media-title after
      // every non-empty path change (applyMediaPath in mpv-protocol.ts).
      const previousPath = deps.getCurrentMediaPath();
      if (
        typeof mediaPath !== 'string' ||
        !deps.isRemoteMediaPath(mediaPath) ||
        (previousPath !== null && previousPath !== mediaPath)
      ) {
        deps.setCurrentMediaTitle(null);
      }

      updateCurrentMediaPath({
        mediaPath,
        currentMediaPath: deps.getCurrentMediaPath(),
        pendingSubtitlePosition: deps.getPendingSubtitlePosition(),
        subtitlePositionsDir: deps.getSubtitlePositionsDir(),
        loadSubtitlePosition: () => deps.loadSubtitlePosition(),
        setCurrentMediaPath: (nextPath: string | null) => {
          deps.setCurrentMediaPath(nextPath);
        },
        clearPendingSubtitlePosition: () => {
          deps.clearPendingSubtitlePosition();
        },
        setSubtitlePosition: (position: SubtitlePosition | null) => {
          deps.setSubtitlePosition(position);
        },
        broadcastSubtitlePosition: (position: SubtitlePosition | null) => {
          deps.broadcastSubtitlePosition(position);
        },
      });
    },

    updateCurrentMediaTitle(mediaTitle: unknown): void {
      if (typeof mediaTitle === 'string') {
        const sanitized = sanitizeMediaTitle(mediaTitle);
        if (mediaTitle.trim() && !sanitized) return;
        deps.setCurrentMediaTitle(sanitized);
        return;
      }
      deps.setCurrentMediaTitle(null);
    },

    resolveMediaPathForJimaku,

    // A stream resolves to its media title, which arrives after the path. A local path the
    // resolver rejects (a credential-looking directory) falls back to the title too.
    resolveCurrentMediaIdentity(): string | null {
      return (
        resolveMediaPathForJimaku(deps.getCurrentMediaPath()?.trim() || null) ??
        sanitizeMediaTitle(deps.getCurrentMediaTitle())
      );
    },
  };
}
