import type { WebContents } from 'electron';

// Client redirects can abort the initial loadURL promise. Follow the main frame
// until it reaches a document or fails, before Chromium paints its error page.
export function loadWebPage(contents: WebContents, url: string): Promise<void> {
  return new Promise((resolve, reject) => {
    function finish(error?: Error) {
      contents.off('did-finish-load', loaded);
      contents.off('did-fail-load', failed);
      contents.off('destroyed', destroyed);
      if (error) reject(error);
      else resolve();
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
    contents.once('did-finish-load', loaded);
    contents.on('did-fail-load', failed);
    contents.once('destroyed', destroyed);
    void contents.loadURL(url).catch((error: Error & { code?: string }) => {
      if (error.code !== 'ERR_ABORTED') finish(error);
    });
  });
}
