import test from 'node:test';
import assert from 'node:assert/strict';
import { createImmersionMediaRuntime } from './immersion-media';

test('getConfiguredDbPath uses trimmed configured path with fallback', () => {
  const runtime = createImmersionMediaRuntime({
    getResolvedConfig: () => ({ immersionTracking: { dbPath: '  /tmp/custom.db  ' } }),
    defaultImmersionDbPath: '/tmp/default.db',
    getTracker: () => null,
    getMpvClient: () => null,
    getCurrentMediaPath: () => null,
    getCurrentMediaTitle: () => null,
    logDebug: () => {},
    logInfo: () => {},
  });
  assert.equal(runtime.getConfiguredDbPath(), '/tmp/custom.db');

  const fallbackRuntime = createImmersionMediaRuntime({
    getResolvedConfig: () => ({ immersionTracking: { dbPath: '   ' } }),
    defaultImmersionDbPath: '/tmp/default.db',
    getTracker: () => null,
    getMpvClient: () => null,
    getCurrentMediaPath: () => null,
    getCurrentMediaTitle: () => null,
    logDebug: () => {},
    logInfo: () => {},
  });
  assert.equal(fallbackRuntime.getConfiguredDbPath(), '/tmp/default.db');
});

test('syncFromCurrentMediaState uses current media path directly', () => {
  const calls: Array<{ path: string | null; title: string | null }> = [];
  const runtime = createImmersionMediaRuntime({
    getResolvedConfig: () => ({}),
    defaultImmersionDbPath: '/tmp/default.db',
    getTracker: () => ({
      handleMediaChange: (path, title) => calls.push({ path, title }),
    }),
    getMpvClient: () => ({ connected: true, currentVideoPath: '/tmp/video.mkv' }),
    getCurrentMediaPath: () => ' /tmp/current.mkv ',
    getCurrentMediaTitle: () => '  Current Title  ',
    logDebug: () => {},
    logInfo: () => {},
  });

  runtime.syncFromCurrentMediaState();
  assert.deepEqual(calls, [{ path: '/tmp/current.mkv', title: 'Current Title' }]);
});

test('seedFromCurrentMedia resolves media path from mpv properties', async () => {
  const calls: Array<{ path: string | null; title: string | null }> = [];
  const runtime = createImmersionMediaRuntime({
    getResolvedConfig: () => ({}),
    defaultImmersionDbPath: '/tmp/default.db',
    getTracker: () => ({
      handleMediaChange: (path, title) => calls.push({ path, title }),
    }),
    getMpvClient: () => ({
      connected: true,
      requestProperty: async (name: string) => {
        if (name === 'path') return '/tmp/from-property.mkv';
        if (name === 'media-title') return 'Property Title';
        return null;
      },
    }),
    getCurrentMediaPath: () => null,
    getCurrentMediaTitle: () => null,
    sleep: async () => {},
    seedAttempts: 2,
    logDebug: () => {},
    logInfo: () => {},
  });

  await runtime.seedFromCurrentMedia();
  assert.deepEqual(calls, [{ path: '/tmp/from-property.mkv', title: 'Property Title' }]);
});

test('playlist changes cancel a transient clear, and disconnect ignores a cached path', async () => {
  const paths: Array<string | null> = [];
  const tracker = { handleMediaChange: (path: string | null) => paths.push(path) };
  const client = { connected: true, currentVideoPath: '/first.mkv' };
  const runtime = createImmersionMediaRuntime({
    getResolvedConfig: () => ({}),
    defaultImmersionDbPath: '/tmp/default.db',
    getTracker: () => tracker,
    getMpvClient: () => client,
    getCurrentMediaPath: () => null,
    getCurrentMediaTitle: () => null,
    clearDelayMs: 0,
    logDebug: () => {},
    logInfo: () => {},
  });
  runtime.syncFromCurrentMediaState();
  client.currentVideoPath = '';
  runtime.syncFromCurrentMediaState();
  client.currentVideoPath = '/second.mkv';
  runtime.syncFromCurrentMediaState();
  await new Promise((resolve) => setTimeout(resolve, 10));
  assert.deepEqual(paths, ['/first.mkv', '/second.mkv']);
  client.currentVideoPath = '';
  runtime.syncFromCurrentMediaState();
  await new Promise((resolve) => setTimeout(resolve, 10));
  assert.equal(paths.at(-1), null);
  client.currentVideoPath = '/third.mkv';
  runtime.syncFromCurrentMediaState();
  client.connected = false;
  runtime.syncFromCurrentMediaState();
  assert.deepEqual(paths, ['/first.mkv', '/second.mkv', null, '/third.mkv', null]);
});
