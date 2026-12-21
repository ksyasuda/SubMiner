import { parseJellyfinServer } from '../../shared/jellyfin-server';
import { createHash } from 'node:crypto';
import { setTimeout as delay } from 'node:timers/promises';
import { createAuthorizationHeader, type JellyfinClientInfo } from '../../core/services/jellyfin';
import type { JellyfinStoredSession } from '../../core/services/jellyfin-token-store';

export type JellyfinWebConfig = {
  config: {
    enabled: boolean;
    serverUrl: string;
    homeLibraryIds?: string[];
  } & Partial<JellyfinStoredSession>;
  client: JellyfinClientInfo;
  castSession?: { isConnected: () => boolean } | null;
};

export function webTarget({ config, client, castSession }: JellyfinWebConfig) {
  const url = config.enabled && parseJellyfinServer(config.serverUrl);
  if (!url) return null;
  url.search = '';
  url.hash = '';
  url.pathname =
    url.pathname.replace(/\/+$/, '').replace(/\/web(?:\/index\.html)?$/i, '') + '/web/index.html';
  const base = url.href.slice(0, -'/web/index.html'.length);
  const { accessToken, userId, homeLibraryIds = ['*'] } = config;
  const key = createHash('sha256')
    .update(JSON.stringify([base, userId, accessToken]))
    .digest('hex');
  return { url: url.href, base, key, client, accessToken, userId, castSession, homeLibraryIds };
}

type Target = NonNullable<ReturnType<typeof webTarget>>;

// Jellyfin Web saves the server's session ID as its default player. Wait briefly
// for discovery to advertise, but keep the tab usable if casting is unavailable.
async function findCastPlayer(
  { base, client, castSession, userId }: Target,
  authorization: string,
  abort: AbortSignal,
  request: typeof fetch,
): Promise<string | undefined> {
  if (!castSession || !userId) return;
  const signal = AbortSignal.any([abort, AbortSignal.timeout(3000)]);
  const query = new URLSearchParams({ ControllableByUserId: userId, DeviceId: client.deviceId });
  try {
    for (const wait of [0, 150, 300, 600, 1000]) {
      if (wait) await delay(wait, undefined, { signal });
      if (!castSession.isConnected()) continue;
      const response = await request(`${base}/Sessions?${query}`, {
        headers: { Authorization: authorization },
        redirect: 'error',
        signal,
      });
      if (!response.ok) return;
      const sessions: Record<string, unknown>[] = await response.json();
      if (!Array.isArray(sessions)) return;
      for (const session of sessions) {
        if (
          session?.DeviceId === client.deviceId &&
          session.Client === client.clientName &&
          session.UserId === userId &&
          session.SupportsRemoteControl !== false &&
          typeof session.Id === 'string' &&
          session.Id &&
          castSession.isConnected()
        )
          return session.Id;
      }
    }
  } catch {
    // Discovery can time out independently of a successful web login.
  }
}

// Only approve a challenge we obtained directly from the configured server.
// No codes, secrets or destinations come from the embedded page.
export async function webLogin(target: Target, abort: AbortSignal, request = fetch) {
  const { base, client, userId, accessToken } = target;
  if (!accessToken) return null;
  const signal = AbortSignal.any([abort, AbortSignal.timeout(12000)]);
  const webClient = {
    ...client,
    clientName: 'Jellyfin Web',
    deviceId: createHash('sha256')
      .update(JSON.stringify(['SubMiner Web', client.deviceId, base, userId]))
      .digest('hex'),
  };
  const webAuth = createAuthorizationHeader(webClient);
  const appAuth = createAuthorizationHeader(client, accessToken);
  function call(path: string, authorization: string, method = 'POST', body?: string) {
    return request(base + path, {
      method,
      redirect: 'error',
      signal,
      headers: { Authorization: authorization, 'Content-Type': 'application/json' },
      body,
    });
  }
  async function credentials(serverId: string, id: string, token: string, deviceId: string) {
    if (!id || !serverId || !token || (userId && userId !== id))
      throw new Error('Unexpected Jellyfin session');
    const authorization = createAuthorizationHeader(webClient, token);
    const lookup = (signal: AbortSignal) => findCastPlayer(target, authorization, signal, request);
    const castPlayerId = await lookup(abort);
    return {
      retryCast: target.castSession && userId && !castPlayerId ? lookup : undefined,
      login: {
        deviceId,
        castPlayerId,
        server: {
          Id: serverId,
          UserId: id,
          AccessToken: token,
          ManualAddress: base,
          LastConnectionMode: 2,
          DateLastAccessed: Date.now(),
        },
      },
    };
  }
  const init = await call('/QuickConnect/Initiate', webAuth);
  if ([401, 403, 404, 405].includes(init.status)) {
    // Older or Quick Connect-disabled servers can still resume a verified
    // existing session. Its credentials stay in an in-memory browser partition.
    const me = await call('/Users/Me', appAuth, 'GET');
    if (me.status === 401 || me.status === 403) return null;
    if (!me.ok) throw new Error('Could not verify Jellyfin session');
    const user = (await me.json()) as { ServerId: string; Id: string };
    // Jellyfin Web excludes its own device ID from the cast menu, even
    // when it shares the app's token instead of using Quick Connect.
    return credentials(user.ServerId, user.Id, accessToken, webClient.deviceId);
  }
  if (!init.ok) throw new Error('Could not start Jellyfin Quick Connect');
  const challenge = (await init.json()) as { Code: string; Secret: string };
  if (!challenge.Code || !challenge.Secret) throw new Error('Incomplete Jellyfin challenge');
  const approved = await call(
    '/QuickConnect/Authorize?code=' + encodeURIComponent(challenge.Code),
    appAuth,
  );
  if (approved.status === 401 || approved.status === 403) return null;
  if (!approved.ok || (await approved.json()) !== true)
    throw new Error('Jellyfin authorization failed');
  const result = await call(
    '/Users/AuthenticateWithQuickConnect',
    webAuth,
    'POST',
    JSON.stringify({ Secret: challenge.Secret }),
  );
  if (!result.ok) throw new Error('Could not sign into Jellyfin Web');
  const login = (await result.json()) as {
    ServerId: string;
    User: { Id: string };
    AccessToken: string;
  };
  return credentials(login.ServerId, login.User.Id, login.AccessToken, webClient.deviceId);
}

export type WebSession = NonNullable<Awaited<ReturnType<typeof webLogin>>>;
export type WebLogin = WebSession['login'] | null;
