import { WebContentsView, type BrowserWindow, type WebPreferences } from 'electron';

// Web tabs share the Home header until the embedded page enters fullscreen.
export function createWebTab(window: BrowserWindow, webPreferences: WebPreferences) {
  const view = new WebContentsView({ webPreferences });
  view.setBackgroundColor('#24273a');
  view.setVisible(false);
  let fullscreen = false;
  window.contentView.addChildView(view);
  function resize() {
    if (!view.getVisible()) return;
    const { width, height } = window.getContentBounds();
    const top = fullscreen ? 0 : Math.round(70 * window.webContents.getZoomFactor());
    view.setBounds({ x: 0, y: top, width, height: Math.max(0, height - top) });
  }
  function exitFullscreen() {
    if (!fullscreen || window.isDestroyed()) return;
    fullscreen = false;
    if (!view.webContents.isDestroyed()) {
      void view.webContents
        .executeJavaScript('document.fullscreenElement && document.exitFullscreen()')
        .catch(() => {});
    }
    if (window.isFullScreen()) window.setFullScreen(false);
  }
  function dispose() {
    exitFullscreen();
    window.off('resize', resize);
    window.off('closed', dispose);
    if (!window.isDestroyed()) window.contentView.removeChildView(view);
    if (!view.webContents.isDestroyed()) view.webContents.close({ waitForBeforeUnload: false });
  }
  view.webContents.on('enter-html-full-screen', () => {
    fullscreen = true;
    resize();
  });
  view.webContents.on('leave-html-full-screen', () => {
    fullscreen = false;
    resize();
  });
  window.on('resize', resize);
  window.once('closed', dispose);
  return {
    contents: view.webContents,
    dispose,
    show(visible: boolean) {
      if (!visible) exitFullscreen();
      view.setVisible(visible);
      if (!visible) return;
      resize();
      view.webContents.focus();
    },
  };
}
