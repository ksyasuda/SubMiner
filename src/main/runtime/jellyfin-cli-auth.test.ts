import test from 'node:test';
import assert from 'node:assert/strict';
import fs from 'node:fs';
import os from 'node:os';
import path from 'node:path';
import { ConfigService } from '../../config/service';
import type { RawConfig } from '../../types/config';
import { createHandleJellyfinAuthCommands, persistJellyfinAuthSession } from './jellyfin-cli-auth';

test('jellyfin auth handler processes logout', async () => {
  const calls: string[] = [];
  const handleAuth = createHandleJellyfinAuthCommands({
    getRawConfig: () => ({}),
    patchRawConfig: () => calls.push('patch'),
    saveStoredSession: async () => {
      calls.push('save');
      return true;
    },
    clearStoredSession: () => calls.push('clear'),
    authenticateWithPassword: async () => {
      throw new Error('should not authenticate');
    },
    logInfo: (message) => calls.push(message),
  });

  const handled = await handleAuth({
    args: {
      jellyfinLogout: true,
      jellyfinLogin: false,
      jellyfinUsername: undefined,
      jellyfinPassword: undefined,
    } as never,
    jellyfinConfig: {
      serverUrl: '',
      username: '',
    },
    serverUrl: 'http://localhost',
    clientInfo: {
      deviceId: 'd1',
      clientName: 'SubMiner',
      clientVersion: '1.0',
    },
  });

  assert.equal(handled, true);
  assert.deepEqual(calls.slice(0, 2), ['clear', 'patch']);
});

test('jellyfin auth handler processes login', async () => {
  const calls: string[] = [];
  let patchPayload: unknown = null;
  let storedSession: unknown = null;
  const handleAuth = createHandleJellyfinAuthCommands({
    getRawConfig: () => ({}),
    patchRawConfig: (patch) => {
      patchPayload = patch;
      calls.push('patch');
    },
    saveStoredSession: async (session) => {
      storedSession = session;
      calls.push('save');
      return true;
    },
    clearStoredSession: () => calls.push('clear'),
    authenticateWithPassword: async () => ({
      serverUrl: 'http://localhost',
      username: 'user',
      accessToken: 'token',
      userId: 'uid',
    }),
    logInfo: (message) => calls.push(message),
  });

  const handled = await handleAuth({
    args: {
      jellyfinLogout: false,
      jellyfinLogin: true,
      jellyfinUsername: 'user',
      jellyfinPassword: 'pw',
    } as never,
    jellyfinConfig: {
      serverUrl: '',
      username: '',
      recentServers: ['http://localhost'],
    },
    serverUrl: 'http://localhost',
    clientInfo: {
      deviceId: 'd1',
      clientName: 'SubMiner',
      clientVersion: '1.0',
    },
  });

  assert.equal(handled, true);
  assert.ok(calls.includes('save'));
  assert.ok(calls.includes('patch'));
  assert.deepEqual(storedSession, {
    serverUrl: 'http://localhost',
    accessToken: 'token',
    userId: 'uid',
  });
  assert.deepEqual(patchPayload, {
    jellyfin: {
      enabled: true,
      serverUrl: 'http://localhost',
      username: 'user',
      recentServers: ['http://localhost'],
    },
  });
  assert.ok(calls.some((entry) => entry.includes('Jellyfin login succeeded')));
});

test('persistJellyfinAuthSession stores session config and recent servers', async () => {
  let patchPayload: unknown = null;
  let storedSession: unknown = null;

  await persistJellyfinAuthSession({
    session: {
      serverUrl: 'http://localhost:8096',
      username: 'alice',
      accessToken: 'token',
      userId: 'uid',
    },
    clientInfo: {
      deviceId: 'device-1',
      clientName: 'SubMiner',
      clientVersion: '1.0',
    },
    rawConfig: {},
    existingRecentServers: [
      ' http://old.example:8096/ ',
      'http://localhost:8096',
      '',
      'http://another.example:8096',
    ],
    saveStoredSession: async (session) => {
      storedSession = session;
      return true;
    },
    patchRawConfig: (patch) => {
      patchPayload = patch;
    },
  });

  assert.deepEqual(storedSession, {
    serverUrl: 'http://localhost:8096',
    accessToken: 'token',
    userId: 'uid',
  });
  assert.deepEqual(patchPayload, {
    jellyfin: {
      enabled: true,
      serverUrl: 'http://localhost:8096',
      username: 'alice',
      recentServers: [
        'http://localhost:8096',
        'http://old.example:8096',
        'http://another.example:8096',
      ],
    },
  });
});

test('a first sign-in turns casting on unless the user had already turned it off', async () => {
  // The Jellyfin settings v0.23.0 wrote into every new config.
  const generated = {
    enabled: false,
    serverUrl: '',
    username: '',
    recentServers: [],
    remoteControlEnabled: true,
    remoteControlAutoConnect: true,
  };
  const startupWarmups = { jellyfinRemoteSession: false };
  const cases: [string, RawConfig, string][] = [
    ['generated config', { jellyfin: generated, startupWarmups }, 'auto'],
    ['no Jellyfin section', { startupWarmups }, 'auto'],
    ['fresh config', {}, 'auto'],
    [
      'used before',
      { jellyfin: { ...generated, serverUrl: 'http://old:8096' }, startupWarmups },
      'off',
    ],
    [
      'signed out, server kept in history',
      { jellyfin: { ...generated, recentServers: ['http://old:8096'] }, startupWarmups },
      'off',
    ],
    [
      'remote control off',
      { jellyfin: { ...generated, remoteControlEnabled: false }, startupWarmups },
      'off',
    ],
    [
      'auto-connect off',
      { jellyfin: { ...generated, remoteControlAutoConnect: false }, startupWarmups },
      'off',
    ],
    ['mode chosen', { jellyfin: { ...generated, castingMode: 'off' }, startupWarmups }, 'off'],
    [
      'discovery chosen',
      { jellyfin: { ...generated, castingMode: 'discovery' }, startupWarmups },
      'discovery',
    ],
  ];
  const dir = fs.mkdtempSync(path.join(os.tmpdir(), 'jellyfin-first-sign-in-'));
  try {
    for (const [name, config, expected] of cases) {
      const configDir = path.join(dir, name);
      fs.mkdirSync(configDir);
      fs.writeFileSync(path.join(configDir, 'config.jsonc'), JSON.stringify(config));
      const signIn = async () => {
        const service = new ConfigService(configDir);
        await persistJellyfinAuthSession({
          session: {
            serverUrl: 'http://localhost:8096',
            username: 'alice',
            accessToken: 'token',
            userId: 'uid',
          },
          clientInfo: { deviceId: 'd1', clientName: 'SubMiner', clientVersion: '1.0' },
          rawConfig: service.getRawConfig(),
          saveStoredSession: async () => true,
          patchRawConfig: (patch) => service.patchRawConfig(patch),
        });
        return new ConfigService(configDir).getConfig().jellyfin.castingMode;
      };
      assert.equal(await signIn(), expected, name);
      assert.equal(await signIn(), expected, `${name}, signing in again`);
    }
  } finally {
    fs.rmSync(dir, { recursive: true, force: true });
  }
});

test('jellyfin auth handler no-ops when no auth command', async () => {
  const handleAuth = createHandleJellyfinAuthCommands({
    getRawConfig: () => ({}),
    patchRawConfig: () => {},
    saveStoredSession: async () => true,
    clearStoredSession: () => {},
    authenticateWithPassword: async () => ({
      serverUrl: '',
      username: '',
      accessToken: '',
      userId: '',
    }),
    logInfo: () => {},
  });

  const handled = await handleAuth({
    args: {
      jellyfinLogout: false,
      jellyfinLogin: false,
      jellyfinUsername: undefined,
      jellyfinPassword: undefined,
    } as never,
    jellyfinConfig: {
      serverUrl: '',
      username: '',
    },
    serverUrl: 'http://localhost',
    clientInfo: {
      deviceId: 'd1',
      clientName: 'SubMiner',
      clientVersion: '1.0',
    },
  });

  assert.equal(handled, false);
});

test('a login overtaken by a logout leaves the config alone', async () => {
  await assert.rejects(
    persistJellyfinAuthSession({
      session: {
        serverUrl: 'http://media',
        username: 'alice',
        accessToken: 'token',
        userId: 'uid',
      },
      clientInfo: { deviceId: 'd1', clientName: 'SubMiner', clientVersion: '1.0' },
      rawConfig: {},
      saveStoredSession: async () => false,
      patchRawConfig: () => assert.fail('config was patched after the logout'),
    }),
    /cancelled by a logout/,
  );
});
