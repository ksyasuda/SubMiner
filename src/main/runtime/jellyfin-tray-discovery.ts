type JellyfinTrayConfig = {
  enabled?: boolean;
  serverUrl?: string | null;
  accessToken?: string | null;
  userId?: string | null;
};

type JellyfinTrayRemoteSession = {
  advertiseNow: () => Promise<boolean>;
};

type JellyfinTrayLogger = {
  info: (message: string) => void;
  warn: (message: string) => void;
  error: (message: string, error?: unknown) => void;
};

type JellyfinTrayDiscoveryDeps<TSession extends JellyfinTrayRemoteSession> = {
  getResolvedJellyfinConfig: () => JellyfinTrayConfig;
  getRemoteSession: () => TSession | null;
  clearStoredSession: () => void;
  stopRemoteSession: () => void;
  startRemoteSession: (options: { explicit: true }) => Promise<void>;
  refreshTrayMenu: () => void;
  logger: JellyfinTrayLogger;
  showMpvOsd: (message: string) => void;
};

export function isJellyfinConfiguredForTray(
  deps: Pick<JellyfinTrayDiscoveryDeps<JellyfinTrayRemoteSession>, 'getResolvedJellyfinConfig'>,
): boolean {
  const jellyfin = deps.getResolvedJellyfinConfig();
  return Boolean(jellyfin.enabled !== false && jellyfin.serverUrl);
}

export function clearJellyfinAuthSessionAndRefreshTray<TSession extends JellyfinTrayRemoteSession>(
  deps: Pick<
    JellyfinTrayDiscoveryDeps<TSession>,
    'clearStoredSession' | 'getRemoteSession' | 'stopRemoteSession' | 'refreshTrayMenu' | 'logger'
  >,
): void {
  try {
    deps.clearStoredSession();
  } catch (error) {
    deps.logger.error('Failed to clear Jellyfin auth session.', error);
  }

  try {
    if (deps.getRemoteSession()) {
      deps.stopRemoteSession();
    }
  } catch (error) {
    deps.logger.error('Failed to stop Jellyfin discovery while clearing auth session.', error);
  } finally {
    deps.refreshTrayMenu();
  }
}

type ToggleDeps = Pick<
  JellyfinTrayDiscoveryDeps<JellyfinTrayRemoteSession>,
  | 'getRemoteSession'
  | 'stopRemoteSession'
  | 'startRemoteSession'
  | 'refreshTrayMenu'
  | 'logger'
  | 'showMpvOsd'
>;

export function createJellyfinTrayDiscovery(getDeps: () => ToggleDeps) {
  let paused = false;
  let generation = 0;
  return {
    isPaused: () => paused,
    toggle(desiredActive: boolean) {
      paused = !desiredActive;
      const request = ++generation;
      return toggleJellyfinDiscoveryFromTray(getDeps(), {
        desiredActive,
        isCurrent: () => request === generation,
      });
    },
  };
}

export async function toggleJellyfinDiscoveryFromTray(
  deps: ToggleDeps,
  {
    desiredActive,
    isCurrent = () => true,
  }: { desiredActive?: boolean; isCurrent?: () => boolean } = {},
): Promise<void> {
  try {
    const activeSession = deps.getRemoteSession();
    if (desiredActive === false) {
      if (activeSession) {
        deps.stopRemoteSession();
        deps.logger.info('Jellyfin discovery stopped.');
        deps.showMpvOsd('Jellyfin discovery stopped');
      }
      return;
    }

    if (activeSession) {
      const visible = await activeSession.advertiseNow().catch(() => false);
      if (!isCurrent() || deps.getRemoteSession() !== activeSession) return;
      if (visible) {
        if (desiredActive === true) {
          deps.logger.info('Jellyfin discovery already active.');
        } else {
          deps.stopRemoteSession();
          deps.logger.info('Jellyfin discovery stopped.');
          deps.showMpvOsd('Jellyfin discovery stopped');
        }
        return;
      }

      deps.logger.warn('Jellyfin discovery was active but not visible; restarting.');
      deps.stopRemoteSession();
    }

    await deps.startRemoteSession({ explicit: true });
    if (!isCurrent()) return;
    const remoteSession = deps.getRemoteSession();
    if (!remoteSession) {
      deps.logger.warn('Jellyfin discovery could not start. Configure Jellyfin first.');
      deps.showMpvOsd('Jellyfin discovery unavailable');
      return;
    }

    const visible = await remoteSession.advertiseNow();
    if (!isCurrent() || deps.getRemoteSession() !== remoteSession) return;
    if (visible) {
      deps.logger.info('Jellyfin discovery started; cast target is visible in server sessions.');
      deps.showMpvOsd('Jellyfin discovery started');
    } else {
      deps.logger.warn('Jellyfin discovery started, but cast target is not visible yet.');
      deps.showMpvOsd('Jellyfin discovery started; waiting for visibility');
    }
  } catch (error) {
    if (!isCurrent()) return;
    deps.logger.error('Failed to toggle Jellyfin discovery.', error);
    deps.showMpvOsd('Jellyfin discovery failed');
  } finally {
    deps.refreshTrayMenu();
  }
}
