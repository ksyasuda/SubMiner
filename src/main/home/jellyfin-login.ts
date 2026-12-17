import { createHash } from 'node:crypto';
import { createAuthorizationHeader, type JellyfinClientInfo } from '../../core/services/jellyfin';
import type { JellyfinStoredSession } from '../../core/services/jellyfin-token-store';

export type JellyfinWebConfig = {
  config: { enabled: boolean; serverUrl: string } & Partial<JellyfinStoredSession>;
  client: JellyfinClientInfo;
};

export function webTarget({ config, client }: JellyfinWebConfig) {
  if (!config.enabled || !URL.canParse(config.serverUrl)) return null;
  const url = new URL(config.serverUrl);
  if (!['http:', 'https:'].includes(url.protocol) || url.username || url.password) return null;
  url.search = '';
  url.hash = '';
  url.pathname =
    url.pathname.replace(/\/+$/, '').replace(/\/web(?:\/index\.html)?$/i, '') + '/web/index.html';
  const base = url.href.slice(0, -'/web/index.html'.length);
  const { accessToken, userId } = config;
  const key = createHash('sha256')
    .update(JSON.stringify([base, userId, accessToken]))
    .digest('hex');
  return { url: url.href, base, key, client, accessToken, userId };
}

type Target = NonNullable<ReturnType<typeof webTarget>>;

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
  function credentials(serverId: string, id: string, token: string, deviceId: string) {
    if (!id || !serverId || !token || (userId && userId !== id))
      throw new Error('Unexpected Jellyfin session');
    return {
      deviceId,
      server: {
        Id: serverId,
        UserId: id,
        AccessToken: token,
        ManualAddress: base,
        LastConnectionMode: 2,
        DateLastAccessed: Date.now(),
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
    return credentials(user.ServerId, user.Id, accessToken, client.deviceId);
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

export type WebLogin = Awaited<ReturnType<typeof webLogin>>;
