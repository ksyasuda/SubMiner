import type { CliArgs } from '../../cli/args';
import type { RawConfig } from '../../types/config';
import type { JellyfinCastingMode } from '../../types/integrations';

type JellyfinConfig = {
  serverUrl: string;
  username: string;
  recentServers?: string[];
};

type JellyfinClientInfo = {
  deviceId: string;
  clientName: string;
  clientVersion: string;
};

type JellyfinSession = {
  serverUrl: string;
  username: string;
  accessToken: string;
  userId: string;
};

const MAX_RECENT_JELLYFIN_SERVERS = 5;
export const JELLYFIN_LOGIN_REPLACED_MESSAGE =
  'Jellyfin login was cancelled by a logout or another login.';

export function normalizeJellyfinServerUrl(value: string): string {
  const trimmed = value.trim();
  const normalized = URL.canParse(trimmed) ? new URL(trimmed).href : trimmed;
  return normalized.replace(/\/+$/, '');
}

export function normalizeJellyfinRecentServers(values: unknown[]): string[] {
  const seen = new Set<string>();
  const servers: string[] = [];
  for (const value of values) {
    if (typeof value !== 'string') continue;
    const normalized = normalizeJellyfinServerUrl(value);
    if (!normalized || seen.has(normalized)) continue;
    seen.add(normalized);
    servers.push(normalized);
    if (servers.length >= MAX_RECENT_JELLYFIN_SERVERS) break;
  }
  return servers;
}

export function mergeJellyfinRecentServers(serverUrl: string, existing: unknown[]): string[] {
  return normalizeJellyfinRecentServers([serverUrl, ...existing]);
}

// Older versions wrote jellyfinRemoteSession: false into every new config, which keeps
// casting off after an upgrade. On a first sign-in nobody chose that, so use the default.
function isCastingOffOnlyByOldDefault({ jellyfin, startupWarmups }: RawConfig): boolean {
  const usedBefore = Boolean(
    jellyfin?.serverUrl || jellyfin?.username || jellyfin?.recentServers?.length,
  );
  return (
    !usedBefore &&
    startupWarmups?.jellyfinRemoteSession === false &&
    jellyfin?.castingMode === undefined &&
    jellyfin?.autoCastToThisComputer === undefined &&
    jellyfin?.remoteControlEnabled !== false &&
    jellyfin?.remoteControlAutoConnect !== false
  );
}

/** Saves the session, then the config. Throws without touching the config if a logout got in first. */
export async function persistJellyfinAuthSession(deps: {
  session: JellyfinSession;
  clientInfo: JellyfinClientInfo;
  rawConfig: RawConfig;
  existingRecentServers?: unknown[];
  saveStoredSession: (session: {
    serverUrl: string;
    accessToken: string;
    userId: string;
  }) => Promise<boolean>;
  patchRawConfig: (patch: {
    jellyfin: Partial<{
      enabled: boolean;
      serverUrl: string;
      username: string;
      recentServers: string[];
      castingMode: JellyfinCastingMode;
    }>;
  }) => void;
}): Promise<void> {
  const saved = await deps.saveStoredSession({
    serverUrl: deps.session.serverUrl,
    accessToken: deps.session.accessToken,
    userId: deps.session.userId,
  });
  if (!saved) throw new Error(JELLYFIN_LOGIN_REPLACED_MESSAGE);
  deps.patchRawConfig({
    jellyfin: {
      enabled: true,
      serverUrl: deps.session.serverUrl,
      username: deps.session.username,
      recentServers: mergeJellyfinRecentServers(
        deps.session.serverUrl,
        deps.existingRecentServers || [],
      ),
      ...(isCastingOffOnlyByOldDefault(deps.rawConfig) && { castingMode: 'auto' }),
    },
  });
}

export function createHandleJellyfinAuthCommands(deps: {
  getRawConfig: () => RawConfig;
  patchRawConfig: (patch: {
    jellyfin: Partial<{
      enabled: boolean;
      serverUrl: string;
      username: string;
    }>;
  }) => void;
  authenticateWithPassword: (
    serverUrl: string,
    username: string,
    password: string,
    clientInfo: JellyfinClientInfo,
  ) => Promise<JellyfinSession>;
  saveStoredSession: (session: {
    serverUrl: string;
    accessToken: string;
    userId: string;
  }) => Promise<boolean>;
  clearStoredSession: () => void;
  logInfo: (message: string) => void;
}) {
  return async (params: {
    args: CliArgs;
    jellyfinConfig: JellyfinConfig;
    serverUrl: string;
    clientInfo: JellyfinClientInfo;
  }): Promise<boolean> => {
    if (params.args.jellyfinLogout) {
      deps.clearStoredSession();
      deps.patchRawConfig({
        jellyfin: {},
      });
      deps.logInfo('Cleared stored Jellyfin auth session.');
      return true;
    }

    if (!params.args.jellyfinLogin) {
      return false;
    }

    const username = (params.args.jellyfinUsername || params.jellyfinConfig.username).trim();
    const password = params.args.jellyfinPassword || '';
    const session = await deps.authenticateWithPassword(
      params.serverUrl,
      username,
      password,
      params.clientInfo,
    );
    await persistJellyfinAuthSession({
      session,
      clientInfo: params.clientInfo,
      rawConfig: deps.getRawConfig(),
      existingRecentServers: params.jellyfinConfig.recentServers || [],
      saveStoredSession: (storedSession) => deps.saveStoredSession(storedSession),
      patchRawConfig: (patch) => deps.patchRawConfig(patch),
    });
    deps.logInfo(`Jellyfin login succeeded for ${session.username}.`);
    return true;
  };
}
