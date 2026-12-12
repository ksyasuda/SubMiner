import assert from 'node:assert/strict';
import test, { beforeEach, afterEach } from 'node:test';
import {
  clearLinuxMpvFullscreenOverlayRefreshTimeouts,
  updateLinuxMpvFullscreenOverlayRefreshBurst,
  scheduleLinuxVisibleOverlayFullscreenRefreshBurst,
  type LinuxMpvFullscreenOverlayRefreshDeps,
} from './linux-mpv-fullscreen-overlay-refresh';

const compositorEnvKeys = [
  'HYPRLAND_INSTANCE_SIGNATURE',
  'SWAYSOCK',
  'XDG_CURRENT_DESKTOP',
  'XDG_SESSION_DESKTOP',
] as const;
const originalCompositorEnv = compositorEnvKeys.map((key) => [key, process.env[key]] as const);
beforeEach(() => {
  for (const key of compositorEnvKeys) delete process.env[key];
});
afterEach(() => {
  for (const [key, value] of originalCompositorEnv) {
    if (value === undefined) delete process.env[key];
    else process.env[key] = value;
  }
});

function createFakeTimers() {
  let nextId = 1;
  const pending = new Map<number, { delayMs: number; callback: () => void }>();
  return {
    setTimeout: (callback: () => void, delayMs: number) => {
      const id = nextId++;
      pending.set(id, { delayMs, callback });
      return id as unknown as ReturnType<typeof setTimeout>;
    },
    clearTimeout: (timer: ReturnType<typeof setTimeout>) => {
      pending.delete(timer as unknown as number);
    },
    flushAll: () => {
      const entries = [...pending.entries()].sort((a, b) => a[1].delayMs - b[1].delayMs);
      pending.clear();
      for (const [, entry] of entries) {
        entry.callback();
      }
    },
  };
}

/** The subject only refreshes on linux; clears pending burst timers afterwards. */
function withLinuxPlatform(run: () => void): void {
  const originalPlatformDescriptor = Object.getOwnPropertyDescriptor(process, 'platform');
  Object.defineProperty(process, 'platform', { configurable: true, value: 'linux' });
  try {
    run();
  } finally {
    clearLinuxMpvFullscreenOverlayRefreshTimeouts();
    if (originalPlatformDescriptor) {
      Object.defineProperty(process, 'platform', originalPlatformDescriptor);
    }
  }
}

function makeDeps(
  calls: string[],
  overrides: Partial<LinuxMpvFullscreenOverlayRefreshDeps> = {},
  options: { windowVisible?: boolean } = {},
): LinuxMpvFullscreenOverlayRefreshDeps {
  const window = {
    hide: () => calls.push('hide'),
    showInactive: () => calls.push('showInactive'),
    isDestroyed: () => false,
    isVisible: () => options.windowVisible ?? true,
    setIgnoreMouseEvents: (ignore: boolean, mouseOptions?: { forward?: boolean }) =>
      calls.push(`mouse:${ignore}:${mouseOptions?.forward === true ? 'forward' : 'plain'}`),
  };
  return {
    overlayManager: {
      getMainWindow: () => window,
      getVisibleOverlayVisible: () => true,
    },
    overlayVisibilityRuntime: {
      updateVisibleOverlayVisibility: () => calls.push('visibility'),
    },
    syncVisibleOverlayMpvFullscreenMode: (fullscreen) => calls.push(`mode:${fullscreen}`),
    ensureOverlayWindowLevel: () => calls.push('restack'),
    ...overrides,
  };
}

const REFRESH_TICKS = 5;

for (const { compositorKey, expectedTickCalls } of [
  {
    // Hyprland restacks in place; hide/show would let it cancel the fullscreen transition.
    compositorKey: 'HYPRLAND_INSTANCE_SIGNATURE',
    expectedTickCalls: ['mode:true', 'visibility', 'mouse:true:forward', 'restack'],
  },
  {
    compositorKey: 'SWAYSOCK',
    expectedTickCalls: [
      'mode:true',
      'visibility',
      'hide',
      'showInactive',
      'mouse:true:forward',
      'restack',
    ],
  },
]) {
  test(`${compositorKey} fullscreen refresh uses compositor-specific restacking`, () => {
    withLinuxPlatform(() => {
      process.env[compositorKey] = 'fullscreen-refresh-test';
      const calls: string[] = [];
      const timers = createFakeTimers();
      scheduleLinuxVisibleOverlayFullscreenRefreshBurst(
        true,
        makeDeps(calls, { setTimeout: timers.setTimeout, clearTimeout: timers.clearTimeout }),
      );
      timers.flushAll();

      // Click-through is restored after the remap and before the window level is reasserted.
      assert.deepEqual(
        calls,
        Array.from({ length: REFRESH_TICKS }, () => expectedTickCalls).flat(),
      );
    });
  });
}

test('linux mpv fullscreen overlay refresh remembers mode even when overlay is hidden', () => {
  withLinuxPlatform(() => {
    const calls: string[] = [];
    const timers = createFakeTimers();
    scheduleLinuxVisibleOverlayFullscreenRefreshBurst(
      true,
      makeDeps(calls, {
        overlayManager: {
          getMainWindow: () => null,
          getVisibleOverlayVisible: () => false,
        },
        setTimeout: timers.setTimeout,
        clearTimeout: timers.clearTimeout,
      }),
    );
    timers.flushAll();

    assert.equal(calls.length, REFRESH_TICKS);
    assert.ok(calls.every((call) => call === 'mode:true'));
  });
});

test('linux mpv fullscreen overlay refresh updates mode without hide/show when fullscreen exits', () => {
  withLinuxPlatform(() => {
    const calls: string[] = [];
    const timers = createFakeTimers();
    const deps = makeDeps(calls, {
      setTimeout: timers.setTimeout,
      clearTimeout: timers.clearTimeout,
    });

    // Leaving fullscreen cancels the pending fullscreen-enter burst.
    const cancel = updateLinuxMpvFullscreenOverlayRefreshBurst(true, deps, null);
    updateLinuxMpvFullscreenOverlayRefreshBurst(false, deps, cancel);
    timers.flushAll();

    assert.ok(calls.length > 0);
    assert.ok(calls.every((call) => call === 'mode:false' || call === 'visibility'));
  });
});

test('linux mpv fullscreen overlay refresh preserves active subtitle interaction after restacking', () => {
  withLinuxPlatform(() => {
    const calls: string[] = [];
    const timers = createFakeTimers();
    scheduleLinuxVisibleOverlayFullscreenRefreshBurst(
      true,
      makeDeps(calls, {
        getOverlayInteractionActive: () => true,
        setTimeout: timers.setTimeout,
        clearTimeout: timers.clearTimeout,
      }),
    );
    timers.flushAll();

    assert.ok(calls.indexOf('mouse:false:plain') > calls.indexOf('showInactive'));
    assert.equal(calls.includes('mouse:true:forward'), false);
  });
});
