import assert from 'node:assert/strict';
import test from 'node:test';
import { DEFAULT_CONFIG } from '../../config/definitions';
import {
  createGetJellyfinClientInfoHandler,
  createGetResolvedJellyfinConfigHandler,
} from './jellyfin-client-info';
import {
  createHostDerivedJellyfinDeviceId,
  resolveJellyfinRemoteDeviceName,
} from './jellyfin-device-identity';

test('get resolved jellyfin config returns jellyfin section from resolved config', () => {
  const jellyfin = { url: 'https://jellyfin.local' } as never;
  const getConfig = createGetResolvedJellyfinConfigHandler({
    getResolvedConfig: () => ({ jellyfin }) as never,
    loadStoredSession: () => null,
    getEnv: () => undefined,
  });

  assert.equal(getConfig(), jellyfin);
});

test('get resolved jellyfin config falls back to stored session when env is unset', () => {
  const getConfig = createGetResolvedJellyfinConfigHandler({
    getResolvedConfig: () =>
      ({
        jellyfin: {
          serverUrl: 'http://localhost:8096',
        },
      }) as never,
    loadStoredSession: () => ({
      serverUrl: 'http://localhost:8096',
      accessToken: 'stored-token',
      userId: 'uid-1',
    }),
    getEnv: () => undefined,
  });

  assert.deepEqual(getConfig(), {
    serverUrl: 'http://localhost:8096',
    accessToken: 'stored-token',
    userId: 'uid-1',
  });
});

test('get resolved jellyfin config prefers env token and env user id over stored session', () => {
  const getConfig = createGetResolvedJellyfinConfigHandler({
    getResolvedConfig: () =>
      ({
        jellyfin: {
          serverUrl: 'http://localhost:8096',
        },
      }) as never,
    loadStoredSession: () => ({
      serverUrl: 'http://localhost:8096',
      accessToken: 'stored-token',
      userId: 'stored-user',
    }),
    getEnv: (key: string) =>
      key === 'SUBMINER_JELLYFIN_ACCESS_TOKEN'
        ? 'env-token'
        : key === 'SUBMINER_JELLYFIN_USER_ID'
          ? 'env-user'
          : undefined,
  });

  assert.deepEqual(getConfig(), {
    serverUrl: 'http://localhost:8096',
    accessToken: 'env-token',
    userId: 'env-user',
  });
});

test('get resolved jellyfin config uses stored user id when env token set without env user id', () => {
  const getConfig = createGetResolvedJellyfinConfigHandler({
    getResolvedConfig: () =>
      ({
        jellyfin: {
          serverUrl: 'http://localhost:8096',
        },
      }) as never,
    loadStoredSession: () => ({
      serverUrl: 'http://localhost:8096',
      accessToken: 'stored-token',
      userId: 'stored-user',
    }),
    getEnv: (key: string) => (key === 'SUBMINER_JELLYFIN_ACCESS_TOKEN' ? 'env-token' : undefined),
  });

  assert.deepEqual(getConfig(), {
    serverUrl: 'http://localhost:8096',
    accessToken: 'env-token',
    userId: 'stored-user',
  });
});

test('jellyfin client info resolves defaults when fields are missing', () => {
  const getClientInfo = createGetJellyfinClientInfoHandler({
    getResolvedJellyfinConfig: () => ({ clientName: '' }) as never,
    getHostName: () => 'workstation',
    defaultClientName: 'SubMiner',
    defaultClientVersion: '1.0.0',
  });

  assert.deepEqual(getClientInfo(), {
    clientName: 'SubMiner',
    clientVersion: '1.0.0',
    deviceId: 'workstation',
  });
});

test('createHostDerivedJellyfinDeviceId and resolveJellyfinRemoteDeviceName fall back on empty hostname', () => {
  assert.equal(createHostDerivedJellyfinDeviceId('Kyle-PC.local'), 'Kyle-PC.local');
  assert.equal(createHostDerivedJellyfinDeviceId(''), 'device');
  assert.equal(resolveJellyfinRemoteDeviceName({ hostName: '' }), 'device');
});

test('unbound legacy Jellyfin credentials stay unavailable across server changes', () => {
  const jellyfin = {
    ...DEFAULT_CONFIG.jellyfin,
    serverUrl: 'https://first.example',
    recentServers: [],
  };
  const getConfig = createGetResolvedJellyfinConfigHandler({
    getResolvedConfig: () => ({ jellyfin }),
    loadStoredSession: () => ({ userId: 'me', accessToken: 'saved' }),
    getEnv: () => undefined,
  });
  assert.equal(getConfig().accessToken, undefined);
  jellyfin.serverUrl = 'https://second.example';
  assert.equal(getConfig().accessToken, undefined);
  assert.equal(getConfig().userId, undefined);
});

test('legacy Jellyfin sessions accept equivalent host names and default ports', () => {
  const config = {
    ...DEFAULT_CONFIG.jellyfin,
    serverUrl: 'https://example.org/media',
    recentServers: ['https://EXAMPLE.org:443/media/'],
  };
  const getConfig = createGetResolvedJellyfinConfigHandler({
    getResolvedConfig: () => ({ jellyfin: config }),
    loadStoredSession: () => ({ userId: 'me', accessToken: 'saved' }),
    getEnv: () => undefined,
  });
  assert.equal(getConfig().accessToken, 'saved');
  for (const suffix of ['/web/', '/web/index.html', '/web/index.html?lang=en#!/home.html']) {
    config.serverUrl = 'https://example.org/media' + suffix;
    assert.equal(getConfig().serverUrl, 'https://example.org/media');
    assert.equal(getConfig().accessToken, 'saved');
  }
});

test('switching Jellyfin servers cannot carry over a saved login', () => {
  const oldServer = 'https://example.org/first';
  const config = {
    ...DEFAULT_CONFIG.jellyfin,
    serverUrl: 'https://example.org/second',
    recentServers: [oldServer],
  };
  for (const serverUrl of [oldServer, undefined]) {
    const getConfig = createGetResolvedJellyfinConfigHandler({
      getResolvedConfig: () => ({ jellyfin: config }),
      loadStoredSession: () => ({ serverUrl, userId: 'old', accessToken: 'previous' }),
      getEnv: () => undefined,
    });
    assert.equal(getConfig().accessToken, undefined);
  }
});
