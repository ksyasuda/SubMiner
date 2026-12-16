import test from 'node:test';
import { EventEmitter } from 'node:events';
import { runInNewContext } from 'node:vm';
import assert from 'node:assert/strict';
import {
  buildFirstRunSetupHtml,
  type FirstRunSetupHtmlModel,
  createHandleFirstRunSetupNavigationHandler,
  createOpenFirstRunSetupWindowHandler,
  parseFirstRunSetupSubmissionUrl,
} from './first-run-setup-window';
import type { CommandLineLauncherSnapshot } from './command-line-launcher';
import type { FfmpegSetupStatus } from '../../core/services/managed-ffmpeg';

const READY_FFMPEG: FfmpegSetupStatus = {
  kind: 'ready',
  source: 'system',
  ffmpegPath: '/usr/bin/ffmpeg',
  ffprobePath: '/usr/bin/ffprobe',
};

function createCommandLineLauncherSnapshot(
  overrides: Partial<CommandLineLauncherSnapshot> = {},
): CommandLineLauncherSnapshot {
  return {
    supported: true,
    bun: {
      status: 'missing',
      commandPath: null,
      version: null,
      installMethod: 'official-script',
      installCommand: ['bash', '-lc', 'curl -fsSL https://bun.com/install | bash'],
      message: null,
    },
    launcher: {
      status: 'not_installed',
      commandPath: null,
      installPath: '/home/tester/.local/bin/subminer',
      pathDir: '/home/tester/.local/bin',
      shadowedBy: null,
      message: null,
    },
    ...overrides,
  };
}

test('buildFirstRunSetupHtml shows legacy mpv plugin removal action with confirmation', () => {
  const html = buildFirstRunSetupHtml({
    configReady: true,
    dictionaryCount: 1,
    canFinish: true,
    externalYomitanConfigured: false,
    pluginStatus: 'installed',
    pluginInstallPathSummary: '/tmp/mpv',
    legacyMpvPluginPaths: ['/tmp/mpv/scripts/subminer', '/tmp/mpv/scripts/subminer.lua'],
    mpvExecutablePath: '',
    mpvExecutablePathStatus: 'blank',
    windowsMpvShortcuts: {
      supported: false,
      startMenuEnabled: true,
      desktopEnabled: true,
      startMenuInstalled: false,
      desktopInstalled: false,
      status: 'optional',
    },
    ffmpeg: READY_FFMPEG,
    commandLineLauncher: createCommandLineLauncherSnapshot(),
    message: null,
  });

  assert.match(html, /Legacy mpv plugin/);
  assert.doesNotMatch(html, /mpv runtime plugin/);
  assert.match(html, /Found/);
  assert.match(html, /\/tmp\/mpv\/scripts\/subminer/);
  assert.match(html, /\/tmp\/mpv\/scripts\/subminer\.lua/);
  assert.match(html, /Remove legacy mpv plugin/);
  assert.match(html, /class="legacy-remove"/);
  assert.match(html, /\.legacy-remove/);
  assert.match(html, /Continue without removing/);
  assert.match(
    html,
    /Remove these SubMiner mpv plugin files from mpv.s scripts directory\? This stops regular mpv from loading SubMiner\./,
  );
  assert.match(html, /action=remove-legacy-plugin/);
});

test('buildFirstRunSetupHtml marks an invalid configured mpv path as invalid', () => {
  const html = buildFirstRunSetupHtml({
    configReady: true,
    dictionaryCount: 1,
    canFinish: true,
    externalYomitanConfigured: false,
    pluginStatus: 'installed',
    pluginInstallPathSummary: '/tmp/mpv',
    mpvExecutablePath: 'C:\\Broken\\mpv.exe',
    mpvExecutablePathStatus: 'invalid',
    windowsMpvShortcuts: {
      supported: true,
      startMenuEnabled: true,
      desktopEnabled: true,
      startMenuInstalled: false,
      desktopInstalled: false,
      status: 'optional',
    },
    ffmpeg: READY_FFMPEG,
    commandLineLauncher: createCommandLineLauncherSnapshot(),
    message: null,
  });

  assert.match(html, />Invalid</);
  assert.match(html, /Current: C:\\Broken\\mpv\.exe \(invalid; file not found\)/);
  assert.match(html, /aria-label="Path to mpv\.exe"/);
});

test('buildFirstRunSetupHtml explains the config blocker when setup is missing config', () => {
  const html = buildFirstRunSetupHtml({
    configReady: false,
    dictionaryCount: 0,
    canFinish: false,
    externalYomitanConfigured: false,
    pluginStatus: 'required',
    pluginInstallPathSummary: null,
    mpvExecutablePath: '',
    mpvExecutablePathStatus: 'blank',
    windowsMpvShortcuts: {
      supported: false,
      startMenuEnabled: true,
      desktopEnabled: true,
      startMenuInstalled: false,
      desktopInstalled: false,
      status: 'optional',
    },
    ffmpeg: READY_FFMPEG,
    commandLineLauncher: createCommandLineLauncherSnapshot(),
    message: null,
  });

  assert.match(html, /Create or provide the config file before finishing setup\./);
  assert.match(
    html,
    /<button class="primary" disabled [^>]*action=finish'">Finish setup<\/button>/,
  );
});

test('buildFirstRunSetupHtml explains external yomitan mode and keeps finish enabled', () => {
  const html = buildFirstRunSetupHtml({
    configReady: true,
    dictionaryCount: 0,
    canFinish: true,
    externalYomitanConfigured: true,
    pluginStatus: 'installed',
    pluginInstallPathSummary: null,
    mpvExecutablePath: '',
    mpvExecutablePathStatus: 'blank',
    windowsMpvShortcuts: {
      supported: false,
      startMenuEnabled: true,
      desktopEnabled: true,
      startMenuInstalled: false,
      desktopInstalled: false,
      status: 'optional',
    },
    ffmpeg: READY_FFMPEG,
    commandLineLauncher: createCommandLineLauncherSnapshot(),
    message: null,
  });

  assert.match(html, /External profile configured/);
  assert.match(
    html,
    /Finish stays unlocked while SubMiner is reusing an external Yomitan profile\./,
  );
});

test('parseFirstRunSetupSubmissionUrl parses supported custom actions', () => {
  assert.deepEqual(
    parseFirstRunSetupSubmissionUrl(
      'subminer://first-run-setup?action=configure-mpv-executable-path&mpvExecutablePath=C%3A%5CApps%5Cmpv%5Cmpv.exe',
    ),
    {
      action: 'configure-mpv-executable-path',
      mpvExecutablePath: 'C:\\Apps\\mpv\\mpv.exe',
    },
  );
  assert.deepEqual(parseFirstRunSetupSubmissionUrl('subminer://first-run-setup?action=refresh'), {
    action: 'refresh',
  });
  assert.deepEqual(
    parseFirstRunSetupSubmissionUrl('subminer://first-run-setup?action=install-bun'),
    {
      action: 'install-bun',
    },
  );
  assert.deepEqual(
    parseFirstRunSetupSubmissionUrl(
      'subminer://first-run-setup?action=install-command-line-launcher',
    ),
    {
      action: 'install-command-line-launcher',
    },
  );
  assert.deepEqual(
    parseFirstRunSetupSubmissionUrl('subminer://first-run-setup?action=remove-legacy-plugin'),
    {
      action: 'remove-legacy-plugin',
    },
  );
  assert.deepEqual(
    parseFirstRunSetupSubmissionUrl('subminer://first-run-setup?action=open-anki-setup'),
    { action: 'open-anki-setup' },
  );
  assert.deepEqual(
    parseFirstRunSetupSubmissionUrl('subminer://first-run-setup?action=open-config-settings'),
    {
      action: 'open-config-settings',
    },
  );
  assert.equal(
    parseFirstRunSetupSubmissionUrl('subminer://first-run-setup?action=skip-plugin'),
    null,
  );
  assert.equal(parseFirstRunSetupSubmissionUrl('https://example.com'), null);
});

test('buildFirstRunSetupHtml reports a broken included runtime in the optional launcher controls', () => {
  const html = buildFirstRunSetupHtml({
    configReady: true,
    dictionaryCount: 1,
    canFinish: true,
    externalYomitanConfigured: false,
    pluginStatus: 'installed',
    pluginInstallPathSummary: null,
    mpvExecutablePath: '',
    mpvExecutablePathStatus: 'blank',
    windowsMpvShortcuts: {
      supported: false,
      startMenuEnabled: true,
      desktopEnabled: true,
      startMenuInstalled: false,
      desktopInstalled: false,
      status: 'optional',
    },
    ffmpeg: READY_FFMPEG,
    commandLineLauncher: createCommandLineLauncherSnapshot({
      bun: {
        status: 'failed',
        commandPath: null,
        version: null,
        installMethod: null,
        installCommand: null,
        message: 'Included Bun runtime is missing.',
      },
      launcher: {
        status: 'installed_bun_missing',
        commandPath: '/home/tester/.local/bin/subminer',
        installPath: '/home/tester/.local/bin/subminer',
        pathDir: '/home/tester/.local/bin',
        shadowedBy: null,
        message: 'Bun is missing.',
      },
    }),
    message: null,
  });

  assert.match(html, /Command line launcher/);
  assert.match(html, /Optional\. Install the launcher to use SubMiner from your terminal\./);
  assert.match(html, /Failed/);
  assert.match(html, /SubMiner launcher/);
  assert.match(html, /Reinstall SubMiner to repair it/);
  assert.match(html, /<button disabled[^>]+action=install-command-line-launcher/);
  assert.match(html, /\/home\/tester\/\.local\/bin\/subminer/);
  assert.match(html, /action=install-command-line-launcher/);
  assert.match(
    html,
    /<button class="primary"  onclick="window\.location\.href='subminer:\/\/first-run-setup\?action=finish'">Finish setup<\/button>/,
  );
});

// The AppImage catalog test OCRs this fresh-install state and fails on "not installed".
test('buildFirstRunSetupHtml labels a missing launcher without error-message wording', () => {
  const html = buildFirstRunSetupHtml({
    configReady: true,
    dictionaryCount: 0,
    canFinish: false,
    externalYomitanConfigured: false,
    pluginStatus: 'required',
    pluginInstallPathSummary: null,
    mpvExecutablePath: '',
    mpvExecutablePathStatus: 'blank',
    windowsMpvShortcuts: {
      supported: false,
      startMenuEnabled: true,
      desktopEnabled: true,
      startMenuInstalled: false,
      desktopInstalled: false,
      status: 'optional',
    },
    ffmpeg: READY_FFMPEG,
    commandLineLauncher: createCommandLineLauncherSnapshot({
      bun: {
        status: 'ready',
        commandPath: '/tmp/.mount_SubMiner/resources/bun',
        version: '1.3.0',
        installMethod: null,
        installCommand: null,
        message: null,
      },
    }),
    message: null,
  });

  assert.match(html, /<span class="badge warn">Not set up<\/span>/);
  assert.doesNotMatch(html, /not installed/i);
});

test('buildFirstRunSetupHtml disables launcher install when no target is installable', () => {
  const html = buildFirstRunSetupHtml({
    configReady: true,
    dictionaryCount: 1,
    canFinish: true,
    externalYomitanConfigured: false,
    pluginStatus: 'installed',
    pluginInstallPathSummary: null,
    mpvExecutablePath: '',
    mpvExecutablePathStatus: 'blank',
    windowsMpvShortcuts: {
      supported: false,
      startMenuEnabled: true,
      desktopEnabled: true,
      startMenuInstalled: false,
      desktopInstalled: false,
      status: 'optional',
    },
    ffmpeg: READY_FFMPEG,
    commandLineLauncher: createCommandLineLauncherSnapshot({
      launcher: {
        status: 'not_installable',
        commandPath: null,
        installPath: null,
        pathDir: null,
        shadowedBy: null,
        message: 'No writable PATH directory found.',
      },
    }),
    message: null,
  });

  assert.match(
    html,
    /<button disabled onclick="window\.location\.href='subminer:\/\/first-run-setup\?action=install-command-line-launcher'">Install command-line launcher<\/button>/,
  );
});

test('first-run setup navigation handler prevents default and dispatches supported action', async () => {
  const calls: string[] = [];
  const handleNavigation = createHandleFirstRunSetupNavigationHandler({
    parseSubmissionUrl: (url) => parseFirstRunSetupSubmissionUrl(url),
    handleAction: async (submission) => {
      calls.push(submission.action);
    },
    logError: (message) => calls.push(message),
  });

  const prevented = handleNavigation({
    url: 'subminer://first-run-setup?action=refresh',
    preventDefault: () => calls.push('preventDefault'),
  });

  assert.equal(prevented, true);
  await new Promise((resolve) => setTimeout(resolve, 0));
  assert.deepEqual(calls, ['preventDefault', 'refresh']);
});

test('first-run setup navigation handler swallows stale custom-scheme actions', () => {
  const calls: string[] = [];
  const handleNavigation = createHandleFirstRunSetupNavigationHandler({
    parseSubmissionUrl: (url) => parseFirstRunSetupSubmissionUrl(url),
    handleAction: async (submission) => {
      calls.push(submission.action);
    },
    logError: (message) => calls.push(message),
  });

  const prevented = handleNavigation({
    url: 'subminer://first-run-setup?action=skip-plugin',
    preventDefault: () => calls.push('preventDefault'),
  });

  assert.equal(prevented, true);
  assert.deepEqual(calls, ['preventDefault']);
});

test('opening first-run setup shows and focuses window after content loads', async () => {
  const calls: string[] = [];
  const handler = createOpenFirstRunSetupWindowHandler({
    maybeFocusExistingSetupWindow: () => false,
    createSetupWindow: () =>
      ({
        webContents: {
          on: () => {},
        },
        loadURL: async () => {
          calls.push('load');
        },
        on: () => {},
        isDestroyed: () => false,
        close: () => {},
        show: () => calls.push('show'),
        focus: () => calls.push('focus'),
      }) as never,
    getSetupSnapshot: async () => ({
      configReady: true,
      dictionaryCount: 1,
      canFinish: true,
      externalYomitanConfigured: false,
      pluginStatus: 'installed',
      pluginInstallPathSummary: null,
      mpvExecutablePath: '',
      mpvExecutablePathStatus: 'blank',
      windowsMpvShortcuts: {
        supported: false,
        startMenuEnabled: true,
        desktopEnabled: true,
        startMenuInstalled: false,
        desktopInstalled: false,
        status: 'optional',
      },
      ffmpeg: READY_FFMPEG,
      commandLineLauncher: createCommandLineLauncherSnapshot(),
      message: null,
    }),
    buildSetupHtml: () => '<html></html>',
    parseSubmissionUrl: () => null,
    handleAction: async () => undefined,
    markSetupInProgress: async () => {
      calls.push('in-progress');
    },
    markSetupCancelled: async () => undefined,
    isSetupCompleted: () => true,
    shouldQuitWhenClosedIncomplete: () => false,
    quitApp: () => {},
    clearSetupWindow: () => {},
    setSetupWindow: () => {
      calls.push('set');
    },
    encodeURIComponent: (value) => value,
    logError: () => {},
  });

  handler();
  await new Promise((resolve) => setTimeout(resolve, 0));

  assert.deepEqual(calls, ['set', 'show', 'focus', 'in-progress', 'load', 'show', 'focus']);
});

test('opening first-run setup skips rendering if window is destroyed after snapshot', async () => {
  const calls: string[] = [];
  let destroyed = false;
  const handler = createOpenFirstRunSetupWindowHandler({
    maybeFocusExistingSetupWindow: () => false,
    createSetupWindow: () =>
      ({
        webContents: {
          on: () => {},
        },
        loadURL: async () => {
          calls.push('load');
        },
        on: () => {},
        isDestroyed: () => destroyed,
        close: () => {},
        show: () => calls.push('show'),
        focus: () => calls.push('focus'),
      }) as never,
    getSetupSnapshot: async () => {
      calls.push('snapshot');
      destroyed = true;
      return {
        configReady: true,
        dictionaryCount: 1,
        canFinish: true,
        externalYomitanConfigured: false,
        pluginStatus: 'installed',
        pluginInstallPathSummary: null,
        mpvExecutablePath: '',
        mpvExecutablePathStatus: 'blank',
        windowsMpvShortcuts: {
          supported: false,
          startMenuEnabled: true,
          desktopEnabled: true,
          startMenuInstalled: false,
          desktopInstalled: false,
          status: 'optional',
        },
        ffmpeg: READY_FFMPEG,
        commandLineLauncher: createCommandLineLauncherSnapshot(),
        message: null,
      };
    },
    buildSetupHtml: () => {
      calls.push('build');
      return '<html></html>';
    },
    parseSubmissionUrl: () => null,
    handleAction: async () => undefined,
    markSetupInProgress: async () => {
      calls.push('in-progress');
    },
    markSetupCancelled: async () => undefined,
    isSetupCompleted: () => true,
    shouldQuitWhenClosedIncomplete: () => false,
    quitApp: () => {},
    clearSetupWindow: () => {},
    setSetupWindow: () => {
      calls.push('set');
    },
    encodeURIComponent: (value) => value,
    logError: () => {},
  });

  handler();
  await new Promise((resolve) => setTimeout(resolve, 0));

  assert.deepEqual(calls, ['set', 'show', 'focus', 'in-progress', 'snapshot']);
});

const freshWindowsSetup: FirstRunSetupHtmlModel = {
  configReady: true,
  dictionaryCount: 0,
  canFinish: false,
  externalYomitanConfigured: false,
  pluginStatus: 'required',
  pluginInstallPathSummary: null,
  mpvExecutablePath: '',
  mpvExecutablePathStatus: 'blank',
  windowsMpvShortcuts: {
    supported: true,
    startMenuEnabled: true,
    desktopEnabled: true,
    startMenuInstalled: false,
    desktopInstalled: false,
    status: 'optional',
  },
  ffmpeg: { kind: 'missing', missing: ['ffmpeg', 'ffprobe'], downloadable: true },
  commandLineLauncher: createCommandLineLauncherSnapshot(),
  message: null,
};

test('fresh Windows setup puts dictionary actions and the blocker before optional tools', () => {
  const html = buildFirstRunSetupHtml(freshWindowsSetup);
  const blocker = html.indexOf('Install a Yomitan term dictionary');
  for (const action of ['Open Yomitan Settings', 'Refresh status', 'Finish setup']) {
    const index = html.indexOf(action);
    assert.ok(index > 0 && index < blocker, action);
  }
  for (const control of [
    'Download FFmpeg',
    'mpv executable path',
    'Windows mpv launcher',
    'Command line launcher',
  ]) {
    assert.ok(blocker < html.indexOf(control), control);
  }
});

test('returning from dictionary settings updates only setup status once without refocusing', async () => {
  const windowEvents = new EventEmitter();
  const navigation = new EventEmitter();
  const status = { innerHTML: '' };
  const calls: string[] = [];
  const setup = createOpenFirstRunSetupWindowHandler({
    maybeFocusExistingSetupWindow: () => false,
    createSetupWindow: () => ({
      webContents: {
        on: navigation.on.bind(navigation),
        executeJavaScript: async (code) => {
          runInNewContext(code, {
            document: {
              getElementById: (id: string) => {
                assert.equal(id, 'setup-status');
                return status;
              },
            },
          });
        },
      },
      loadURL: async () => calls.push('load'),
      on: windowEvents.on.bind(windowEvents),
      isDestroyed: () => false,
      close: () => {},
      show: () => calls.push('show'),
      focus: () => calls.push('focus'),
    }),
    getSetupSnapshot: async () => freshWindowsSetup,
    buildSetupHtml: buildFirstRunSetupHtml,
    parseSubmissionUrl: parseFirstRunSetupSubmissionUrl,
    handleAction: async ({ action }) => {
      if (action === 'open-config-settings') return { skipRender: true };
      return {
        refreshOnFocus: async () => {
          calls.push('check');
          return {
            dictionaryBackend: 'yomitan',
            configReady: true,
            dictionaryCount: 1,
            canFinish: true,
            externalYomitanConfigured: false,
          };
        },
      };
    },
    markSetupInProgress: async () => undefined,
    markSetupCancelled: async () => undefined,
    isSetupCompleted: () => false,
    shouldQuitWhenClosedIncomplete: () => false,
    quitApp: () => {},
    clearSetupWindow: () => {},
    setSetupWindow: () => {},
    encodeURIComponent,
    logError: (message, error) => assert.fail(message + String(error)),
  });

  const settle = () => new Promise((resolve) => setTimeout(resolve, 0));
  setup();
  await settle();
  calls.length = 0;
  navigation.emit('will-navigate', {}, 'subminer://first-run-setup?action=open-config-settings');
  await settle();
  windowEvents.emit('focus');
  navigation.emit('will-navigate', {}, 'subminer://first-run-setup?action=open-yomitan-settings');
  await settle();
  assert.deepEqual(calls, []);
  windowEvents.emit('focus');
  windowEvents.emit('focus');
  await settle();
  assert.deepEqual(calls, ['check']);
  assert.match(status.innerHTML, /1 installed/);
  assert.match(status.innerHTML, /<button class="primary" +onclick=[^>]+>Finish setup/);
});

test('dictionary completion updates a reopened window and restores controls when refresh fails', async () => {
  const errors: string[] = [];
  const windows = [0, 1].map(() => {
    const events = new EventEmitter();
    const status = { innerHTML: '' };
    let destroyed = false;
    return {
      events,
      status,
      webContents: {
        on: events.on.bind(events),
        executeJavaScript: async (code: string) => {
          runInNewContext(code, { document: { getElementById: () => status } });
        },
      },
      loadURL: async () => {},
      on: events.on.bind(events),
      isDestroyed: () => destroyed,
      close: () => {
        destroyed = true;
        events.emit('closed');
      },
      focus: () => {},
    };
  });
  const first = windows[0]!;
  const second = windows[1]!;
  let fail = false;
  const setup = createOpenFirstRunSetupWindowHandler({
    maybeFocusExistingSetupWindow: () => false,
    createSetupWindow: () => windows.shift()!,
    getSetupSnapshot: async () => freshWindowsSetup,
    buildSetupHtml: buildFirstRunSetupHtml,
    parseSubmissionUrl: parseFirstRunSetupSubmissionUrl,
    handleAction: async () => {
      return {
        dictionaryResult: {
          message: 'Imported.',
          refresh: async () => {
            if (fail) throw new Error('offline');
            return {
              ...freshWindowsSetup,
              dictionaryBackend: 'yomitan',
              dictionaryCount: 1,
              canFinish: true,
            };
          },
        },
      };
    },
    markSetupInProgress: async () => undefined,
    markSetupCancelled: async () => undefined,
    isSetupCompleted: () => false,
    shouldQuitWhenClosedIncomplete: () => false,
    quitApp: () => {},
    clearSetupWindow: () => {},
    setSetupWindow: () => {},
    encodeURIComponent,
    logError: (message) => errors.push(message),
  });
  const settle = () => new Promise((resolve) => setTimeout(resolve, 0));
  const url = 'subminer://first-run-setup?action=import-dictionary';
  setup();
  await settle();
  first.events.emit('will-navigate', {}, url);
  first.close();
  setup();
  await settle();
  assert.equal(first.status.innerHTML, '');
  assert.match(second.status.innerHTML, /Imported\./);
  assert.match(second.status.innerHTML, /1 installed/);
  assert.deepEqual(errors, []);

  fail = true;
  second.status.innerHTML = '<button disabled>Refresh status</button>';
  second.events.emit('will-navigate', {}, url);
  await settle();
  assert.match(second.status.innerHTML, /1 installed/);
  assert.match(second.status.innerHTML, /Imported\. Could not check dictionaries/);
  assert.match(second.status.innerHTML, /<button class="ghost" onclick=[^>]+>Refresh status/);
  assert.deepEqual(errors, ['Failed refreshing setup dictionary status']);
});

test('closing incomplete first-run setup quits app outside background mode', async () => {
  const calls: string[] = [];
  let closedHandler: (() => void) | undefined;
  const handler = createOpenFirstRunSetupWindowHandler({
    maybeFocusExistingSetupWindow: () => false,
    createSetupWindow: () =>
      ({
        webContents: {
          on: () => {},
        },
        loadURL: async () => undefined,
        on: (event: 'closed', callback: () => void) => {
          if (event === 'closed') {
            closedHandler = callback;
          }
        },
        isDestroyed: () => false,
        close: () => calls.push('close-window'),
        focus: () => {},
      }) as never,
    getSetupSnapshot: async () => ({
      configReady: false,
      dictionaryCount: 0,
      canFinish: false,
      externalYomitanConfigured: false,
      pluginStatus: 'required',
      pluginInstallPathSummary: null,
      mpvExecutablePath: '',
      mpvExecutablePathStatus: 'blank',
      windowsMpvShortcuts: {
        supported: false,
        startMenuEnabled: true,
        desktopEnabled: true,
        startMenuInstalled: false,
        desktopInstalled: false,
        status: 'optional',
      },
      ffmpeg: READY_FFMPEG,
      commandLineLauncher: createCommandLineLauncherSnapshot(),
      message: null,
    }),
    buildSetupHtml: () => '<html></html>',
    parseSubmissionUrl: () => null,
    handleAction: async () => undefined,
    markSetupInProgress: async () => undefined,
    markSetupCancelled: async () => {
      calls.push('cancelled');
    },
    isSetupCompleted: () => false,
    shouldQuitWhenClosedIncomplete: () => true,
    quitApp: () => {
      calls.push('quit');
    },
    clearSetupWindow: () => {
      calls.push('clear');
    },
    setSetupWindow: () => {
      calls.push('set');
    },
    encodeURIComponent: (value) => value,
    logError: () => {},
  });

  handler();
  if (typeof closedHandler !== 'function') {
    throw new Error('expected closed handler');
  }
  closedHandler();
  await new Promise((resolve) => setTimeout(resolve, 0));

  assert.deepEqual(calls, ['set', 'cancelled', 'clear', 'quit']);
});

test('closing completed first-run setup quits app when completion policy allows it', async () => {
  const calls: string[] = [];
  let closedHandler: (() => void) | undefined;
  const handler = createOpenFirstRunSetupWindowHandler({
    maybeFocusExistingSetupWindow: () => false,
    createSetupWindow: () =>
      ({
        webContents: {
          on: () => {},
        },
        loadURL: async () => undefined,
        on: (event: 'closed', callback: () => void) => {
          if (event === 'closed') {
            closedHandler = callback;
          }
        },
        isDestroyed: () => false,
        close: () => calls.push('close-window'),
        focus: () => {},
      }) as never,
    getSetupSnapshot: async () => ({
      configReady: true,
      dictionaryCount: 1,
      canFinish: true,
      externalYomitanConfigured: false,
      pluginStatus: 'installed',
      pluginInstallPathSummary: null,
      mpvExecutablePath: '',
      mpvExecutablePathStatus: 'blank',
      windowsMpvShortcuts: {
        supported: false,
        startMenuEnabled: true,
        desktopEnabled: true,
        startMenuInstalled: false,
        desktopInstalled: false,
        status: 'optional',
      },
      ffmpeg: READY_FFMPEG,
      commandLineLauncher: createCommandLineLauncherSnapshot(),
      message: null,
    }),
    buildSetupHtml: () => '<html></html>',
    parseSubmissionUrl: () => null,
    handleAction: async () => undefined,
    markSetupInProgress: async () => calls.push('start'),
    markSetupCancelled: async () => {
      calls.push('cancelled');
    },
    isSetupCompleted: () => true,
    shouldQuitWhenClosedIncomplete: () => true,
    shouldQuitWhenClosedCompleted: () => true,
    quitApp: () => {
      calls.push('quit');
    },
    clearSetupWindow: () => {
      calls.push('clear');
    },
    setSetupWindow: () => {
      calls.push('set');
    },
    encodeURIComponent: (value) => value,
    logError: () => {},
  });

  handler();
  if (typeof closedHandler !== 'function') {
    throw new Error('expected closed handler');
  }
  closedHandler();
  await new Promise((resolve) => setTimeout(resolve, 0));

  assert.deepEqual(calls, ['set', 'start', 'clear', 'quit']);

  calls.length = 0;
  handler({ fromSettings: true });
  closedHandler();
  await new Promise((resolve) => setTimeout(resolve, 0));
  assert.deepEqual(calls, ['set', 'clear']);
});

test('Hachidori setup names the active dictionary backend', () => {
  const html = buildFirstRunSetupHtml({
    dictionaryBackend: 'hachidori',
    configReady: true,
    dictionaryCount: 0,
    canFinish: false,
    externalYomitanConfigured: false,
    pluginStatus: 'installed',
    pluginInstallPathSummary: null,
    mpvExecutablePath: '',
    mpvExecutablePathStatus: 'blank',
    windowsMpvShortcuts: {
      supported: false,
      startMenuEnabled: true,
      desktopEnabled: true,
      startMenuInstalled: false,
      desktopInstalled: false,
      status: 'optional',
    },
    ffmpeg: READY_FFMPEG,
    commandLineLauncher: createCommandLineLauncherSnapshot(),
    message: null,
  });
  assert.match(html, /Hachidori dictionaries/);
  assert.match(html, /Open Hachidori Settings/);
  assert.match(html, /Install a Hachidori term dictionary/);
  assert.doesNotMatch(html, /Open Yomitan Settings/);
  assert.match(html, /Link host/);
  assert.match(html, /<details class="external-host">/);
  assert.match(html, /Use an external dictionary host/);
  assert.match(html, /keep the browser and its sharing relay running/);
  assert.match(html, /You can close its browser management page/);
});

test('setup parses link and unlink actions without losing the host address', () => {
  const address = 'ws://127.0.0.1:38771/link';
  assert.deepEqual(
    parseFirstRunSetupSubmissionUrl(
      'subminer://first-run-setup?action=link-hachidori-host&address=' +
        encodeURIComponent(address),
    ),
    { action: 'link-hachidori-host', address },
  );
  assert.deepEqual(
    parseFirstRunSetupSubmissionUrl('subminer://first-run-setup?action=unlink-hachidori-host'),
    { action: 'unlink-hachidori-host' },
  );
});

test('FFmpeg card offers a download only when one would be used', () => {
  const render = (ffmpeg: FfmpegSetupStatus) =>
    buildFirstRunSetupHtml({
      configReady: true,
      dictionaryCount: 1,
      canFinish: true,
      externalYomitanConfigured: false,
      pluginStatus: 'installed',
      pluginInstallPathSummary: null,
      mpvExecutablePath: '',
      mpvExecutablePathStatus: 'blank',
      windowsMpvShortcuts: {
        supported: false,
        startMenuEnabled: false,
        desktopEnabled: false,
        startMenuInstalled: false,
        desktopInstalled: false,
        status: 'optional',
      },
      ffmpeg,
      commandLineLauncher: createCommandLineLauncherSnapshot(),
      message: null,
    });

  const system = render(READY_FFMPEG);
  assert.match(system, /Found on your system\. Nothing to do\./);
  assert.match(system, /\/usr\/bin\/ffprobe/);
  assert.doesNotMatch(system, /action=install-ffmpeg/);

  const missing = render({ kind: 'missing', missing: ['ffprobe'], downloadable: true });
  assert.match(missing, /Not found on PATH: ffprobe\./);
  assert.match(missing, /action=install-ffmpeg/);

  const unsupported = render({ kind: 'missing', missing: ['ffmpeg'], downloadable: false });
  assert.match(unsupported, /No download is available for this platform/);
  assert.doesNotMatch(unsupported, /action=install-ffmpeg/);

  const broken = {
    kind: 'broken',
    path: '/x/ffmpeg',
    message: 'exit 127',
    downloadable: true,
  } as const;
  assert.doesNotMatch(render({ ...broken, managed: false }), /action=install-ffmpeg/);
  assert.match(render({ ...broken, managed: true }), /Download FFmpeg again/);

  assert.deepEqual(
    parseFirstRunSetupSubmissionUrl('subminer://first-run-setup?action=install-ffmpeg'),
    { action: 'install-ffmpeg' },
  );
});
