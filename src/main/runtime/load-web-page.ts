import type { WebContents } from 'electron';

// A main-frame navigation can be handled outside Chromium without loading a document.
export const NAVIGATION_HANDLED = Symbol('navigation handled');

// Client redirects can abort the initial loadURL promise. Follow the main frame
// until it reaches a document or fails, before Chromium paints its error page.
export function loadWebPage(
  contents: WebContents,
  url: string,
  signal?: AbortSignal,
): Promise<void> {
  return new Promise((resolve, reject) => {
    if (contents.isDestroyed() || signal?.aborted) return reject(new Error('Page closed'));
    const timeout = setTimeout(() => finish(new Error('Page load timed out')), 30000);
    function finish(error?: Error) {
      clearTimeout(timeout);
      signal?.removeEventListener('abort', blocked);
      contents.off('did-finish-load', loaded);
      contents.off('did-fail-load', failed);
      contents.off('destroyed', destroyed);
      if (error) reject(error);
      else resolve();
    }
    function blocked() {
      finish(signal?.reason === NAVIGATION_HANDLED ? undefined : new Error('Navigation blocked'));
    }
    function loaded() {
      finish();
    }
    function destroyed() {
      finish(new Error('Page closed'));
    }
    function failed(_: Electron.Event, code: number, message: string, _url: string, main: boolean) {
      if (main && code !== -3) finish(new Error(message));
    }
    signal?.addEventListener('abort', blocked);
    contents.once('did-finish-load', loaded);
    contents.on('did-fail-load', failed);
    contents.once('destroyed', destroyed);
    try {
      void contents.loadURL(url).catch((error: Error & { code?: string }) => {
        if (error.code !== 'ERR_ABORTED') finish(error);
      });
    } catch (error) {
      finish(error instanceof Error ? error : new Error(String(error)));
    }
  });
}
