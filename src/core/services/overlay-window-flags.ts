import type { BrowserWindow } from 'electron';

export const OVERLAY_WINDOW_CONTENT_READY_FLAG = '__subminerOverlayContentReady';
export const OVERLAY_WINDOW_DOCUMENT_LOADED_FLAG = '__subminerOverlayDocumentLoaded';

/**
 * Hides an overlay window, unless it is still waiting to be shown for the first time. On Linux and
 * Windows, hide() stops such a window from painting, so `ready-to-show` never fires and the
 * overlay, which waits for that event, never appears.
 */
export function hideOverlayWindow(window: BrowserWindow): void {
  const contentReady = (
    window as BrowserWindow & { [OVERLAY_WINDOW_CONTENT_READY_FLAG]?: boolean }
  )[OVERLAY_WINDOW_CONTENT_READY_FLAG];
  if (contentReady === false && !window.isVisible()) return;
  window.hide();
}
