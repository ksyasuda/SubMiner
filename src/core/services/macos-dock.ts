import type { App, BrowserWindow, VisibleOnAllWorkspacesOptions } from 'electron';

let desktopOwnsDock = false;

export function attachHomeDock(app: App, window: BrowserWindow, activate: () => void): void {
  desktopOwnsDock = true;
  app.setActivationPolicy('regular');
  app.on('activate', activate);
  window.once('closed', () => {
    app.off('activate', activate);
    app.setActivationPolicy('accessory');
  });
}

// Electron normally hides or shows the entire app in the Dock when a window
// joins or leaves fullscreen Spaces. After Home opens, its lifecycle owns both
// transitions, including the return to the tray when Home closes.
export function workspaceOptions(visibleOnFullScreen: boolean): VisibleOnAllWorkspacesOptions {
  return { visibleOnFullScreen, skipTransformProcessType: desktopOwnsDock };
}
