import assert from 'node:assert/strict';
import test from 'node:test';
import {
  createYoutubePlaybackRuntime,
  type YoutubePlaybackRuntimeDeps,
} from './youtube-playback-runtime';

function makeRuntime(overrides: Partial<YoutubePlaybackRuntimeDeps> = {}) {
  return createYoutubePlaybackRuntime({
    platform: 'linux',
    mpvYtdlFormat: 'bestvideo+bestaudio',
    autoLaunchTimeoutMs: 2_000,
    connectTimeoutMs: 1_000,
    getSocketPath: () => '/tmp/mpv.sock',
    getMpvConnected: () => true,
    invalidatePendingAutoplayReadyFallbacks: () => {},
    setAppOwnedFlowInFlight: () => {},
    ensureYoutubePlaybackRuntimeReady: async () => {},
    launchWindowsMpv: async () => ({ ok: false }),
    waitForYoutubeMpvConnected: async () => true,
    prepareYoutubePlaybackInMpv: async () => true,
    runYoutubePlaybackFlow: async () => {},
    logInfo: () => {},
    logWarn: () => {},
    schedule: () => 1 as never,
    clearScheduled: () => {},
    ...overrides,
  });
}

test('youtube playback runtime releases flow ownership and arms quit-on-disconnect after an initial run', async () => {
  const appOwned: boolean[] = [];
  const waitTimeouts: number[] = [];
  let invalidated = 0;
  let armQuitOnDisconnect: (() => void) | null = null;

  const runtime = makeRuntime({
    invalidatePendingAutoplayReadyFallbacks: () => {
      invalidated += 1;
    },
    setAppOwnedFlowInFlight: (next) => appOwned.push(next),
    waitForYoutubeMpvConnected: async (timeoutMs) => {
      waitTimeouts.push(timeoutMs);
      return true;
    },
    schedule: (callback) => {
      armQuitOnDisconnect = callback;
      return 1 as never;
    },
  });

  await runtime.runYoutubePlaybackFlow({ url: 'https://youtu.be/demo', source: 'initial' });

  assert.equal(invalidated, 1);
  assert.deepEqual(appOwned, [true, false]);
  assert.deepEqual(waitTimeouts, [1_000]);
  assert.equal(runtime.getQuitOnDisconnectArmed(), false);

  assert.ok(armQuitOnDisconnect);
  (armQuitOnDisconnect as () => void)();
  assert.equal(runtime.getQuitOnDisconnectArmed(), true);
});

test('youtube playback runtime starts windows mpv with the page url and current socket path', async () => {
  const url = 'https://www.youtube.com/watch?v=abcdefghijk';
  let socketPath = '/tmp/initial.sock';
  const launches: Array<{ url: string; args: string[] }> = [];
  const prepared: string[] = [];

  const runtime = makeRuntime({
    platform: 'win32',
    getSocketPath: () => socketPath,
    getMpvConnected: () => false,
    launchWindowsMpv: async (playbackUrl, args) => {
      launches.push({ url: playbackUrl, args });
      return { ok: true, mpvPath: 'C:\\mpv\\mpv.exe' };
    },
    prepareYoutubePlaybackInMpv: async (request) => {
      prepared.push(request.url);
      return true;
    },
  });

  socketPath = '/tmp/updated.sock';
  await runtime.runYoutubePlaybackFlow({ url, source: 'initial' });

  assert.equal(launches.length, 1);
  assert.equal(launches[0]?.url, url);
  assert.ok(launches[0]?.args.includes('--input-ipc-server=/tmp/updated.sock'));
  assert.ok(launches[0]?.args.includes('--ytdl-format=bestvideo+bestaudio'));
  assert.deepEqual(prepared, [url]);
});

test('youtube playback runtime starts media cache without blocking the subtitle flow', async () => {
  const calls: string[] = [];
  let resolveCache: (() => void) | undefined;
  const cachePromise = new Promise<void>((resolve) => {
    resolveCache = resolve;
  });

  const runtime = makeRuntime({
    prepareYoutubePlaybackInMpv: async () => {
      calls.push('prepare');
      return true;
    },
    startYoutubeMediaCache: async () => {
      calls.push('cache');
      await cachePromise;
      calls.push('cache-done');
    },
    runYoutubePlaybackFlow: async () => {
      calls.push('run-flow');
    },
  });

  await runtime.runYoutubePlaybackFlow({ url: 'https://youtu.be/demo', source: 'second-instance' });

  // The cache starts once media is ready, and the flow does not wait for it to finish.
  assert.deepEqual(calls, ['prepare', 'cache', 'run-flow']);
  resolveCache?.();
});

test('youtube playback runtime logs synchronous media cache startup failures', async () => {
  const warnings: string[] = [];
  let flowRan = false;

  const runtime = makeRuntime({
    startYoutubeMediaCache: () => {
      throw new Error('cache exploded');
    },
    runYoutubePlaybackFlow: async () => {
      flowRan = true;
    },
    logWarn: (message) => warnings.push(message),
  });

  await runtime.runYoutubePlaybackFlow({ url: 'https://youtu.be/demo', source: 'second-instance' });
  await Promise.resolve();

  assert.equal(flowRan, true);
  assert.ok(
    warnings.some((entry) =>
      entry.startsWith('Failed to start YouTube media cache: cache exploded'),
    ),
  );
});
