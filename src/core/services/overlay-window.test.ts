import assert from 'node:assert/strict';
import test from 'node:test';
import {
  enforceOverlayLayerOrder,
  ensureOverlayWindowLevel,
  updateOverlayWindowBounds,
} from './overlay-window';
import {
  handleOverlayWindowBeforeInputEvent,
  handleOverlayWindowBlurred,
  isTabInputForMpvForwarding,
} from './overlay-window-input';

test('isTabInputForMpvForwarding matches bare Tab keydown only', () => {
  assert.equal(
    isTabInputForMpvForwarding({
      type: 'keyDown',
      key: 'Tab',
      code: 'Tab',
    } as Electron.Input),
    true,
  );
  assert.equal(
    isTabInputForMpvForwarding({
      type: 'keyDown',
      key: 'Tab',
      code: 'Tab',
      shift: true,
    } as Electron.Input),
    false,
  );
  assert.equal(
    isTabInputForMpvForwarding({
      type: 'keyUp',
      key: 'Tab',
      code: 'Tab',
    } as Electron.Input),
    false,
  );
});

test('handleOverlayWindowBeforeInputEvent forwards Tab to mpv for visible overlays', () => {
  const calls: string[] = [];

  const handled = handleOverlayWindowBeforeInputEvent({
    kind: 'visible',
    windowVisible: true,
    input: {
      type: 'keyDown',
      key: 'Tab',
      code: 'Tab',
    } as Electron.Input,
    preventDefault: () => calls.push('prevent-default'),
    sendKeyboardModeToggleRequested: () => calls.push('keyboard-mode'),
    sendLookupWindowToggleRequested: () => calls.push('lookup-toggle'),
    tryHandleOverlayShortcutLocalFallback: () => {
      calls.push('fallback');
      return false;
    },
    forwardTabToMpv: () => calls.push('forward-tab'),
  });

  assert.equal(handled, true);
  assert.deepEqual(calls, ['prevent-default', 'forward-tab']);
});

test('handleOverlayWindowBeforeInputEvent leaves modal Tab handling alone', () => {
  const calls: string[] = [];

  const handled = handleOverlayWindowBeforeInputEvent({
    kind: 'modal',
    windowVisible: true,
    input: {
      type: 'keyDown',
      key: 'Tab',
      code: 'Tab',
    } as Electron.Input,
    preventDefault: () => calls.push('prevent-default'),
    sendKeyboardModeToggleRequested: () => calls.push('keyboard-mode'),
    sendLookupWindowToggleRequested: () => calls.push('lookup-toggle'),
    tryHandleOverlayShortcutLocalFallback: () => {
      calls.push('fallback');
      return false;
    },
    forwardTabToMpv: () => calls.push('forward-tab'),
  });

  assert.equal(handled, false);
  assert.deepEqual(calls, []);
});

test('native Copy reaches the renderer before the current-subtitle fallback', () => {
  for (const modifier of [{ control: true }, { meta: true }]) {
    const handled = handleOverlayWindowBeforeInputEvent({
      kind: 'visible',
      windowVisible: true,
      input: {
        type: 'keyDown',
        key: 'c',
        code: 'KeyC',
        isAutoRepeat: false,
        isComposing: false,
        shift: false,
        control: false,
        alt: false,
        meta: false,
        location: 0,
        modifiers: [],
        ...modifier,
      },
      preventDefault: () => assert.fail('Copy must reach Chromium'),
      sendKeyboardModeToggleRequested: () => assert.fail('Unexpected mode toggle'),
      sendLookupWindowToggleRequested: () => assert.fail('Unexpected lookup toggle'),
      tryHandleOverlayShortcutLocalFallback: () => assert.fail('Renderer owns Copy'),
      forwardTabToMpv: () => assert.fail('Unexpected mpv input'),
    });
    assert.equal(handled, false);
  }
});

test('handleOverlayWindowBlurred skips visible overlay restacking after manual hide', () => {
  const calls: string[] = [];

  const handled = handleOverlayWindowBlurred({
    kind: 'visible',
    windowVisible: true,
    isOverlayVisible: () => false,
    ensureOverlayWindowLevel: () => {
      calls.push('ensure-level');
    },
    moveWindowTop: () => {
      calls.push('move-top');
    },
  });

  assert.equal(handled, false);
  assert.deepEqual(calls, []);
});

test('handleOverlayWindowBlurred notifies Windows visible overlay blur callback without restacking', () => {
  const calls: string[] = [];

  const handled = handleOverlayWindowBlurred({
    kind: 'visible',
    windowVisible: true,
    isOverlayVisible: () => true,
    ensureOverlayWindowLevel: () => {
      calls.push('ensure-level');
    },
    moveWindowTop: () => {
      calls.push('move-top');
    },
    onVisibleOverlayBlur: () => {
      calls.push('visible-blur');
    },
    platform: 'win32',
  });

  assert.equal(handled, false);
  assert.deepEqual(calls, ['visible-blur']);
});

test('handleOverlayWindowBlurred preserves modal window stacking', () => {
  const calls: string[] = [];

  assert.equal(
    handleOverlayWindowBlurred({
      kind: 'modal',
      windowVisible: true,
      isOverlayVisible: () => false,
      ensureOverlayWindowLevel: () => {
        calls.push('ensure-modal');
      },
      moveWindowTop: () => {
        calls.push('move-modal');
      },
    }),
    true,
  );

  assert.deepEqual(calls, ['ensure-modal']);
});

test('ensureOverlayWindowLevel promotes Linux overlay above fullscreen mpv without changing workspaces', () => {
  const originalPlatformDescriptor = Object.getOwnPropertyDescriptor(process, 'platform');
  Object.defineProperty(process, 'platform', {
    configurable: true,
    value: 'linux',
  });

  const calls: string[] = [];

  try {
    ensureOverlayWindowLevel({
      getTitle: () => 'SubMiner Overlay',
      isVisible: () => true,
      moveTop: () => calls.push('move-top'),
      setAlwaysOnTop: (flag: boolean, level?: string, relativeLevel?: number) => {
        calls.push(`always-on-top:${flag}:${level ?? 'none'}:${relativeLevel ?? 0}`);
      },
      setVisibleOnAllWorkspaces: (flag: boolean, options?: { visibleOnFullScreen?: boolean }) => {
        calls.push(
          `all-workspaces:${flag}:${options?.visibleOnFullScreen === true ? 'fullscreen' : 'plain'}`,
        );
      },
    } as never);
  } finally {
    if (originalPlatformDescriptor) {
      Object.defineProperty(process, 'platform', originalPlatformDescriptor);
    }
  }

  assert.deepEqual(calls, [
    'always-on-top:true:screen-saver:1',
    'all-workspaces:true:fullscreen',
    'move-top',
  ]);
});

// moveTop() also shows a hidden window on macOS and Windows. A raised hidden overlay is an
// invisible window that takes every click on the screen.
for (const platform of ['darwin', 'win32', 'linux'] as const) {
  test(`${platform}: raising an overlay never puts a hidden one on screen`, () => {
    const originalPlatformDescriptor = Object.getOwnPropertyDescriptor(process, 'platform')!;
    Object.defineProperty(process, 'platform', { configurable: true, value: platform });
    let visible = false;
    let raised = 0;
    const window = {
      getTitle: () => 'SubMiner Overlay',
      isDestroyed: () => false,
      isVisible: () => visible,
      moveTop: () => {
        raised += 1;
        if (platform !== 'linux') visible = true;
      },
      setAlwaysOnTop: () => {},
      setFullScreenable: () => {},
      setVisibleOnAllWorkspaces: () => {},
    } as unknown as Electron.BrowserWindow;
    const raise = () =>
      enforceOverlayLayerOrder({
        visibleOverlayVisible: true,
        mainWindow: window,
        ensureOverlayWindowLevel,
      });

    try {
      ensureOverlayWindowLevel(window);
      assert.equal(visible, false);
      raise();
      assert.equal(visible, false);

      visible = true;
      raised = 0;
      raise();
      assert.ok(raised > 0);
    } finally {
      Object.defineProperty(process, 'platform', originalPlatformDescriptor);
    }
  });
}

test('updateOverlayWindowBounds aligns Linux overlay content bounds to mpv geometry', () => {
  const originalPlatformDescriptor = Object.getOwnPropertyDescriptor(process, 'platform');
  const originalHyprlandSignature = process.env.HYPRLAND_INSTANCE_SIGNATURE;
  Object.defineProperty(process, 'platform', {
    configurable: true,
    value: 'linux',
  });
  delete process.env.HYPRLAND_INSTANCE_SIGNATURE;

  const calls: Electron.Rectangle[] = [];
  try {
    updateOverlayWindowBounds({ x: 0, y: 0, width: 3440, height: 1440 }, {
      isDestroyed: () => false,
      getTitle: () => 'SubMiner Overlay',
      getBounds: () => ({ x: 0, y: 0, width: 3440, height: 1440 }),
      getContentBounds: () => ({ x: 0, y: 14, width: 3440, height: 1426 }),
      setBounds: (bounds: Electron.Rectangle) => {
        calls.push(bounds);
      },
    } as Electron.BrowserWindow);
  } finally {
    if (originalPlatformDescriptor) {
      Object.defineProperty(process, 'platform', originalPlatformDescriptor);
    }
    if (originalHyprlandSignature === undefined) {
      delete process.env.HYPRLAND_INSTANCE_SIGNATURE;
    } else {
      process.env.HYPRLAND_INSTANCE_SIGNATURE = originalHyprlandSignature;
    }
  }

  assert.deepEqual(calls, [{ x: 0, y: -14, width: 3440, height: 1454 }]);
});
