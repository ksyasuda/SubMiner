type LinuxMpvFullscreenOverlayWindow = {
  hide: () => void;
  isDestroyed: () => boolean;
  isVisible: () => boolean;
  setIgnoreMouseEvents: (ignore: boolean, options?: { forward?: boolean }) => void;
  showInactive: () => void;
};

export type LinuxMpvFullscreenOverlayRefreshDeps = {
  overlayManager: {
    getMainWindow: () => LinuxMpvFullscreenOverlayWindow | null;
    getVisibleOverlayVisible: () => boolean;
  };
  overlayVisibilityRuntime: {
    updateVisibleOverlayVisibility: () => void;
  };
  syncVisibleOverlayMpvFullscreenMode?: (fullscreen: boolean) => void;
  getOverlayInteractionActive?: () => boolean;
  ensureOverlayWindowLevel: (window: LinuxMpvFullscreenOverlayWindow) => void;
  setTimeout?: (callback: () => void, delayMs: number) => ReturnType<typeof setTimeout>;
  clearTimeout?: (timeout: ReturnType<typeof setTimeout>) => void;
};
export type CancelLinuxMpvFullscreenOverlayRefreshBurst = () => void;

const LINUX_MPV_FULLSCREEN_OVERLAY_REFRESH_DELAYS_MS = [0, 50, 150, 300, 600] as const;
let linuxMpvFullscreenOverlayRefreshTimeouts: Array<{
  timeout: ReturnType<typeof setTimeout>;
  clear: (timeout: ReturnType<typeof setTimeout>) => void;
}> = [];

function clearLinuxMpvFullscreenOverlayRefreshTimeouts(): void {
  for (const entry of linuxMpvFullscreenOverlayRefreshTimeouts) {
    entry.clear(entry.timeout);
  }
  linuxMpvFullscreenOverlayRefreshTimeouts = [];
}

function refreshLinuxVisibleOverlayAfterMpvFullscreenChange(
  fullscreen: boolean,
  deps: LinuxMpvFullscreenOverlayRefreshDeps,
): void {
  if (process.platform !== 'linux') {
    return;
  }

  deps.syncVisibleOverlayMpvFullscreenMode?.(fullscreen);
  if (!deps.overlayManager.getVisibleOverlayVisible()) {
    return;
  }
  deps.overlayVisibilityRuntime.updateVisibleOverlayVisibility();
  if (!fullscreen) {
    return;
  }

  const mainWindow = deps.overlayManager.getMainWindow();
  if (!mainWindow || mainWindow.isDestroyed() || !mainWindow.isVisible()) {
    return;
  }

  // Hyprland placement can restack in place. Remapping the overlay can
  // take focus from mpv and make Hyprland cancel the fullscreen transition.
  if (!process.env.HYPRLAND_INSTANCE_SIGNATURE) {
    mainWindow.hide();
    mainWindow.showInactive();
  }
  if (deps.getOverlayInteractionActive?.() === true) {
    mainWindow.setIgnoreMouseEvents(false);
  } else {
    mainWindow.setIgnoreMouseEvents(true, { forward: true });
  }
  deps.ensureOverlayWindowLevel(mainWindow);
}

export function scheduleLinuxVisibleOverlayFullscreenRefreshBurst(
  isFullscreen: boolean,
  deps: LinuxMpvFullscreenOverlayRefreshDeps,
): CancelLinuxMpvFullscreenOverlayRefreshBurst {
  if (process.platform !== 'linux') {
    return () => {};
  }

  clearLinuxMpvFullscreenOverlayRefreshTimeouts();
  const schedule = deps.setTimeout ?? setTimeout;
  const clear = deps.clearTimeout ?? clearTimeout;
  for (const delayMs of LINUX_MPV_FULLSCREEN_OVERLAY_REFRESH_DELAYS_MS) {
    const entry: {
      timeout: ReturnType<typeof setTimeout>;
      clear: (timeout: ReturnType<typeof setTimeout>) => void;
    } = {
      timeout: undefined as unknown as ReturnType<typeof setTimeout>,
      clear,
    };
    const refreshTimeout = schedule(() => {
      linuxMpvFullscreenOverlayRefreshTimeouts = linuxMpvFullscreenOverlayRefreshTimeouts.filter(
        (item) => item !== entry,
      );
      refreshLinuxVisibleOverlayAfterMpvFullscreenChange(isFullscreen, deps);
    }, delayMs);
    refreshTimeout?.unref?.();
    entry.timeout = refreshTimeout;
    linuxMpvFullscreenOverlayRefreshTimeouts.push(entry);
  }
  return clearLinuxMpvFullscreenOverlayRefreshTimeouts;
}

export function updateLinuxMpvFullscreenOverlayRefreshBurst(
  isFullscreen: boolean,
  deps: LinuxMpvFullscreenOverlayRefreshDeps,
  cancelCurrentBurst: CancelLinuxMpvFullscreenOverlayRefreshBurst | null,
): CancelLinuxMpvFullscreenOverlayRefreshBurst | null {
  cancelCurrentBurst?.();

  return scheduleLinuxVisibleOverlayFullscreenRefreshBurst(isFullscreen, deps);
}

export { clearLinuxMpvFullscreenOverlayRefreshTimeouts };
