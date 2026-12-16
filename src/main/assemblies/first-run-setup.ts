import os from 'node:os';
import { applyDictionaryOperation } from '../../core/services/tokenizer/dictionary-install';
import {
  readDictionaryLibrary,
  verifyDictionaryLibrary,
} from '../../core/services/tokenizer/dictionary-library';
import { createDictionaryOnboarding } from '../runtime/dictionary-onboarding';
import type { BrowserWindow, BrowserWindowConstructorOptions } from 'electron';
import type { ConfigService } from '../../config/service';
import {
  appendManagedFfmpegToPath,
  detectFfmpeg,
  getManagedFfmpegDir,
  installManagedFfmpeg,
} from '../../core/services/managed-ffmpeg';
import { getYomitanDictionaryInfo } from '../../core/services';
import { requestHachidoriSharing } from '../../core/services/tokenizer/yomitan-parser-runtime';
import type { Logger } from '../../logger';
import { resolveDefaultMpvInstallPaths } from '../../shared/setup-state';
import type { DictionaryBackend } from '../../types/config';
import {
  detectCommandLineLauncher,
  installBun as installCommandLineBun,
  installLauncher as installCommandLineLauncher,
} from '../runtime/command-line-launcher';
import {
  detectInstalledFirstRunPlugin,
  detectInstalledFirstRunPluginCandidates,
  removeLegacyMpvPluginCandidates,
} from '../runtime/first-run-setup-plugin';
import {
  createFirstRunSetupService,
  getFirstRunSetupCompletionMessage,
  isStandaloneFirstRunSetupCommand,
} from '../runtime/first-run-setup-service';
import {
  buildFirstRunSetupHtml,
  createMaybeFocusExistingFirstRunSetupWindowHandler,
  createOpenFirstRunSetupWindowHandler,
  parseFirstRunSetupSubmissionUrl,
  type FirstRunSetupSubmission,
} from '../runtime/first-run-setup-window';
import { createCreateFirstRunSetupWindowHandler } from '../runtime/setup-window-factory';
import { getConfiguredWindowsMpvPathStatus } from '../runtime/windows-mpv-launch';
import {
  applyWindowsMpvShortcuts,
  detectWindowsMpvShortcuts,
  resolveWindowsMpvShortcutPaths,
} from '../runtime/windows-mpv-shortcuts';
import { observeYomitanDictionaryCount } from '../runtime/yomitan-dictionary-integrity';
import type { AppState } from '../state';

type YomitanParserRuntimeDeps = Parameters<typeof requestHachidoriSharing>[1];
type CommandLineLauncherRuntimeOptions = NonNullable<
  Parameters<typeof detectCommandLineLauncher>[0]
>;

/**
 * What the first-run setup flow needs from the rest of the app. Siblings built after this
 * assembly in `main.ts` are reached through callbacks.
 */
export interface FirstRunSetupAssemblyDeps {
  appState: Pick<
    AppState,
    'firstRunSetupCompleted' | 'firstRunSetupWindow' | 'backgroundMode' | 'initialArgs'
  >;
  configService: Pick<ConfigService, 'getConfig' | 'patchRawConfig'>;
  logger: Pick<Logger, 'error' | 'info'>;
  configDir: string;
  userDataPath: string;
  /** Fixed for the process lifetime; backend changes apply on restart. */
  dictionaryBackend: DictionaryBackend;
  dialog: Pick<Electron.Dialog, 'showOpenDialog' | 'showMessageBox'>;
  isExternalReadOnlyMode: () => boolean;
  ensureYomitanExtensionLoaded: () => Promise<unknown>;
  getYomitanParserRuntimeDeps: () => YomitanParserRuntimeDeps;
  /** Resolves the launcher options after the login-shell PATH is applied. */
  createCommandLineLauncherRuntimeOptions: () => Promise<CommandLineLauncherRuntimeOptions>;
  /** Resolves once the macOS login-shell PATH is merged, so FFmpeg detection sees it. */
  waitForLoginShellPath: () => Promise<void>;
  getAppPath: (name: 'appData' | 'desktop') => string;
  trashItem: (targetPath: string) => Promise<void>;
  writeShortcutLink: Parameters<typeof applyWindowsMpvShortcuts>[0]['writeShortcutLink'];
  createBrowserWindow: (options: BrowserWindowConstructorOptions) => BrowserWindow;
  getWorkAreaSize: () => Electron.Size;
  openDictionarySettings: () => boolean;
  openConfigSettingsWindow: (target?: 'anki') => boolean;
  /** Called when setup state changes, so the tray menu can refresh its setup entry. */
  onSetupStateChanged: () => void;
  requestAppQuit: () => void;
}

export type FirstRunSetupAssembly = ReturnType<typeof createFirstRunSetupAssembly>;

/**
 * Owns the first-run setup service and its window, plus the status message shown in that
 * window. `main.ts` initializes setup state during app-ready and opens the window from there,
 * the tray and the CLI.
 */
export function createFirstRunSetupAssembly(deps: FirstRunSetupAssemblyDeps) {
  const { appState, configService, logger } = deps;
  let firstRunSetupMessage: string | null = null;
  const managedFfmpegDir = getManagedFfmpegDir(deps.configDir);
  // Shared by repeat clicks so a second press never starts a parallel download.
  let ffmpegInstall: Promise<string> | null = null;
  const installFfmpeg = (): Promise<string> =>
    (ffmpegInstall ??= installManagedFfmpeg({ managedDir: managedFfmpegDir })
      .then(() => {
        appendManagedFfmpegToPath(process.env, managedFfmpegDir);
        logger.info(`[ffmpeg] Downloaded FFmpeg to ${managedFfmpegDir}`);
        return 'FFmpeg downloaded. SubMiner uses it whenever FFmpeg is not on PATH.';
      })
      .catch((error: unknown) => {
        logger.error('[ffmpeg] FFmpeg download failed', error);
        return `FFmpeg download failed: ${error instanceof Error ? error.message : String(error)}`;
      })
      .finally(() => {
        ffmpegInstall = null;
      }));
  const resolveWindowsMpvShortcutRuntimePaths = () =>
    resolveWindowsMpvShortcutPaths({
      appDataDir: deps.getAppPath('appData'),
      desktopDir: deps.getAppPath('desktop'),
    });

  const isReadOnly = () =>
    deps.dictionaryBackend === 'yomitan' &&
    (deps.isExternalReadOnlyMode() ||
      configService.getConfig().yomitan.externalProfilePath.trim().length > 0);
  const getHost = async () => {
    await deps.ensureYomitanExtensionLoaded();
    return requestHachidoriSharing(
      { type: 'hd_sharing_status' },
      deps.getYomitanParserRuntimeDeps(),
      logger,
    );
  };
  let dictionaryProgress: string | null = null;
  const displayDictionaryProgress = (message: string | null) => {
    dictionaryProgress = message;
    const window = appState.firstRunSetupWindow;
    if (!window || window.isDestroyed()) return;
    // Restore only controls we disabled. The active profile may already restrict others.
    const code =
      message === null
        ? `document.querySelectorAll('[data-dictionary-busy]').forEach(control => {
          delete control.dataset.dictionaryBusy;
          control.disabled = false;
        });`
        : `
        document.getElementById('dictionary-progress').textContent = ${JSON.stringify(message)};
        document.querySelectorAll('main :is(button,input,select):enabled:not([onclick*="open-config-settings"],[onclick*="open-anki-setup"])').forEach(control => {
          control.dataset.dictionaryBusy = '';
          control.disabled = true;
        });
      `;
    void window.webContents
      .executeJavaScript(code)
      .catch((error) => logger.error('Failed to display dictionary progress', error));
  };
  const onboarding = createDictionaryOnboarding({
    backend: deps.dictionaryBackend,
    isReadOnly,
    getHost,
    inspect: () => verifyDictionaryLibrary(deps.getYomitanParserRuntimeDeps(), logger),
    readItems: async () =>
      (await readDictionaryLibrary(deps.getYomitanParserRuntimeDeps(), logger)).items,
    pickZip: async () => {
      const window = appState.firstRunSetupWindow;
      if (!window || window.isDestroyed()) return;
      const result = await deps.dialog.showOpenDialog(window, {
        title: 'Import dictionary ZIP',
        properties: ['openFile'],
        filters: [{ name: 'Dictionary ZIP', extensions: ['zip'] }],
      });
      return result.canceled ? undefined : result.filePaths[0];
    },
    confirmHost: async (host, action) => {
      const window = appState.firstRunSetupWindow;
      if (!window || window.isDestroyed()) return false;
      const result = await deps.dialog.showMessageBox(window, {
        type: 'question',
        buttons: ['Cancel', 'Change shared library'],
        defaultId: 0,
        cancelId: 0,
        message: 'Change dictionaries on ' + host.name + ' at ' + host.address + '?',
        detail:
          'This affects everyone using that host. Continue only if you have permission.\n\n' +
          action,
      });
      return result.response === 1;
    },
    apply: (operation, destination, progress) =>
      applyDictionaryOperation(
        deps.dictionaryBackend,
        operation,
        destination,
        deps.getYomitanParserRuntimeDeps(),
        logger,
        progress,
      ),
    progress: displayDictionaryProgress,
  });

  const firstRunSetupService = createFirstRunSetupService({
    getDictionaryBackend: () => deps.dictionaryBackend,
    getDictionaryView: onboarding.view,
    getHachidoriHostStatus: getHost,
    platform: process.platform,
    configDir: deps.configDir,
    getYomitanDictionaryCount: async () => {
      await deps.ensureYomitanExtensionLoaded();
      const dictionaries = await getYomitanDictionaryInfo(deps.getYomitanParserRuntimeDeps(), {
        error: (message, ...args) => logger.error(message, ...args),
        info: (message, ...args) => logger.info(message, ...args),
      });
      const integrity = observeYomitanDictionaryCount(deps.userDataPath, dictionaries.length);
      if (!integrity.safe) {
        logger.error(`[dictionary:integrity] ${integrity.message}`);
      }
      return dictionaries.length;
    },
    isExternalYomitanConfigured: isReadOnly,
    detectPluginInstalled: () => {
      const candidates = detectInstalledFirstRunPluginCandidates({
        platform: process.platform,
        homeDir: os.homedir(),
        xdgConfigHome: process.env.XDG_CONFIG_HOME,
        appDataDir: deps.getAppPath('appData'),
        mpvExecutablePath: configService.getConfig().mpv.executablePath,
      });
      if (candidates.length > 0) {
        return true;
      }
      const installPaths = resolveDefaultMpvInstallPaths(
        process.platform,
        os.homedir(),
        process.env.XDG_CONFIG_HOME,
      );
      return detectInstalledFirstRunPlugin(installPaths);
    },
    detectLegacyMpvPluginCandidates: () =>
      detectInstalledFirstRunPluginCandidates({
        platform: process.platform,
        homeDir: os.homedir(),
        xdgConfigHome: process.env.XDG_CONFIG_HOME,
        appDataDir: deps.getAppPath('appData'),
        mpvExecutablePath: configService.getConfig().mpv.executablePath,
      }),
    removeLegacyMpvPlugins: (candidates) =>
      removeLegacyMpvPluginCandidates({
        candidates,
        trashItem: (candidatePath) => deps.trashItem(candidatePath),
      }),
    detectWindowsMpvShortcuts: () => {
      if (process.platform !== 'win32') {
        return {
          startMenuInstalled: false,
          desktopInstalled: false,
        };
      }
      return detectWindowsMpvShortcuts(resolveWindowsMpvShortcutRuntimePaths());
    },
    applyWindowsMpvShortcuts: async (preferences) => {
      if (process.platform !== 'win32') {
        return {
          ok: true,
          status: 'unknown' as const,
          message: '',
        };
      }
      return applyWindowsMpvShortcuts({
        preferences,
        paths: resolveWindowsMpvShortcutRuntimePaths(),
        exePath: process.execPath,
        writeShortcutLink: (shortcutPath, operation, details) =>
          deps.writeShortcutLink(shortcutPath, operation, details),
      });
    },
    detectCommandLineLauncher: async () =>
      detectCommandLineLauncher(await deps.createCommandLineLauncherRuntimeOptions()),
    installBun: async () => {
      const snapshot = await installCommandLineBun(
        await deps.createCommandLineLauncherRuntimeOptions(),
      );
      return {
        ok: snapshot.status === 'ready',
        message:
          snapshot.message ??
          (snapshot.status === 'ready'
            ? 'Bun is ready. Open a new terminal.'
            : 'Bun installation failed.'),
      };
    },
    installCommandLineLauncher: async () => {
      const snapshot = await installCommandLineLauncher(
        await deps.createCommandLineLauncherRuntimeOptions(),
      );
      const ok = snapshot.status === 'ready' || snapshot.status === 'not_on_path';
      return {
        ok,
        installPath: snapshot.installPath,
        message:
          snapshot.message ??
          (ok
            ? 'Command-line launcher installed. Open a new terminal.'
            : 'Command-line launcher installation failed.'),
      };
    },
    onStateChanged: (state) => {
      appState.firstRunSetupCompleted = state.status === 'completed';
      deps.onSetupStateChanged();
    },
  });

  const refreshDictionaries = firstRunSetupService.getDictionaryStatus;
  const maybeFocusExistingFirstRunSetupWindow = createMaybeFocusExistingFirstRunSetupWindowHandler({
    getSetupWindow: () => appState.firstRunSetupWindow,
  });
  const openFirstRunSetupWindowHandler = createOpenFirstRunSetupWindowHandler({
    maybeFocusExistingSetupWindow: maybeFocusExistingFirstRunSetupWindow,
    createSetupWindow: createCreateFirstRunSetupWindowHandler({
      createBrowserWindow: (options) => deps.createBrowserWindow(options),
      getWorkAreaSize: deps.getWorkAreaSize,
    }),
    getSetupSnapshot: async () => {
      const snapshot = await firstRunSetupService.getSetupStatus();
      const mpvExecutablePath = configService.getConfig().mpv.executablePath;
      return {
        configReady: snapshot.configReady,
        dictionaryCount: snapshot.dictionaryCount,
        dictionaryView: snapshot.dictionaryView,
        dictionaryBackend: snapshot.dictionaryBackend,
        hachidoriHost: snapshot.hachidoriHost,
        canFinish: snapshot.canFinish,
        externalYomitanConfigured: snapshot.externalYomitanConfigured,
        pluginStatus: snapshot.pluginStatus,
        pluginInstallPathSummary: snapshot.pluginInstallPathSummary,
        legacyMpvPluginPaths: snapshot.legacyMpvPluginPaths,
        mpvExecutablePath,
        mpvExecutablePathStatus: getConfiguredWindowsMpvPathStatus(mpvExecutablePath),
        windowsMpvShortcuts: snapshot.windowsMpvShortcuts,
        commandLineLauncher: snapshot.commandLineLauncher,
        ffmpeg: await deps
          .waitForLoginShellPath()
          .then(() => detectFfmpeg({ managedDir: managedFfmpegDir })),
        message: firstRunSetupMessage,
      };
    },
    buildSetupHtml: (model) => buildFirstRunSetupHtml(model),
    onPageLoaded: () => {
      if (dictionaryProgress) displayDictionaryProgress(dictionaryProgress);
    },
    parseSubmissionUrl: (rawUrl) => parseFirstRunSetupSubmissionUrl(rawUrl),
    handleAction: async (submission: FirstRunSetupSubmission) => {
      if (
        dictionaryProgress !== null &&
        !['open-config-settings', 'open-anki-setup'].includes(submission.action)
      )
        return { skipRender: true };
      if (
        submission.action === 'install-dictionaries' ||
        submission.action === 'import-dictionary' ||
        submission.action === 'enable-dictionary'
      ) {
        displayDictionaryProgress('Preparing dictionaries…');
        const message = await onboarding.run(submission);
        return {
          dictionaryResult: {
            refresh: () => refreshDictionaries().finally(() => displayDictionaryProgress(null)),
            message,
          },
        };
      }
      if (
        submission.action === 'link-hachidori-host' ||
        submission.action === 'unlink-hachidori-host'
      ) {
        try {
          if (deps.dictionaryBackend !== 'hachidori')
            throw new Error('Select Hachidori and restart SubMiner before linking a host.');
          await deps.ensureYomitanExtensionLoaded();
          const status = await requestHachidoriSharing(
            submission.action === 'link-hachidori-host'
              ? { type: 'hd_sharing_client_link', address: submission.address }
              : { type: 'hd_sharing_client_unlink' },
            deps.getYomitanParserRuntimeDeps(),
            logger,
          );
          onboarding.clearFailures();
          firstRunSetupMessage =
            status.kind === 'local'
              ? 'Using dictionaries installed in SubMiner.'
              : status.kind === 'connected'
                ? `Linked to ${status.name}. Anki mining stays in SubMiner.`
                : status.message;
        } catch (error) {
          firstRunSetupMessage =
            error instanceof Error ? error.message : 'Could not update the dictionary host.';
        }
        return;
      }
      if (submission.action === 'remove-legacy-plugin') {
        const snapshot = await firstRunSetupService.removeLegacyMpvPlugin();
        firstRunSetupMessage = snapshot.message;
        return;
      }
      if (submission.action === 'configure-mpv-executable-path') {
        const mpvExecutablePath = submission.mpvExecutablePath?.trim() ?? '';
        const pathStatus = getConfiguredWindowsMpvPathStatus(mpvExecutablePath);
        configService.patchRawConfig({
          mpv: {
            executablePath: mpvExecutablePath,
          },
        });
        firstRunSetupMessage =
          pathStatus === 'invalid'
            ? `Saved mpv executable path, but the file was not found: ${mpvExecutablePath}`
            : mpvExecutablePath
              ? `Saved mpv executable path: ${mpvExecutablePath}`
              : 'Cleared mpv executable path. SubMiner will auto-discover mpv.exe from SUBMINER_MPV_PATH or PATH.';
        return;
      }
      if (submission.action === 'configure-windows-mpv-shortcuts') {
        const snapshot = await firstRunSetupService.configureWindowsMpvShortcuts({
          startMenuEnabled: submission.startMenuEnabled === true,
          desktopEnabled: submission.desktopEnabled === true,
        });
        firstRunSetupMessage = snapshot.message;
        return;
      }
      if (submission.action === 'install-bun') {
        const snapshot = await firstRunSetupService.installBun();
        firstRunSetupMessage = snapshot.message;
        return;
      }
      if (submission.action === 'install-command-line-launcher') {
        const snapshot = await firstRunSetupService.installCommandLineLauncher();
        firstRunSetupMessage = snapshot.message;
        return;
      }
      if (submission.action === 'install-ffmpeg') {
        firstRunSetupMessage = await installFfmpeg();
        return;
      }
      if (submission.action === 'open-yomitan-settings') {
        if (deps.openDictionarySettings()) {
          firstRunSetupMessage = null;
          return { refreshOnFocus: refreshDictionaries };
        }
        firstRunSetupMessage =
          'Yomitan settings are unavailable while external read-only profile mode is enabled.';
        return;
      }
      if (submission.action === 'open-config-settings' || submission.action === 'open-anki-setup') {
        const opened = deps.openConfigSettingsWindow(
          submission.action === 'open-anki-setup' ? 'anki' : undefined,
        );
        firstRunSetupMessage = opened
          ? 'Opened SubMiner settings.'
          : 'SubMiner settings are unavailable.';
        if (opened) {
          return { skipRender: true };
        }
        return;
      }
      if (submission.action === 'refresh') {
        const snapshot = await firstRunSetupService.refreshStatus('Status refreshed.');
        firstRunSetupMessage = snapshot.message;
        return;
      }

      const snapshot = await firstRunSetupService.markSetupCompleted();
      if (snapshot.canFinish && snapshot.state.status === 'completed') {
        firstRunSetupMessage = null;
        return { closeWindow: true };
      }
      firstRunSetupMessage =
        getFirstRunSetupCompletionMessage(snapshot) ??
        'Check your term dictionary before finishing setup.';
      return;
    },
    markSetupInProgress: async () => {
      firstRunSetupMessage = null;
      if (!dictionaryProgress) onboarding.clearFailures();
      await firstRunSetupService.markSetupInProgress();
    },
    markSetupCancelled: async () => {
      firstRunSetupMessage = null;
      await firstRunSetupService.markSetupCancelled();
    },
    isSetupCompleted: () => firstRunSetupService.isSetupCompleted(),
    shouldQuitWhenClosedIncomplete: () => !appState.backgroundMode,
    shouldQuitWhenClosedCompleted: () =>
      Boolean(appState.initialArgs && isStandaloneFirstRunSetupCommand(appState.initialArgs)),
    quitApp: () => deps.requestAppQuit(),
    clearSetupWindow: () => {
      appState.firstRunSetupWindow = null;
    },
    setSetupWindow: (window) => {
      appState.firstRunSetupWindow = window as BrowserWindow;
    },
    encodeURIComponent: (value) => encodeURIComponent(value),
    logError: (message, error) => logger.error(message, error),
  });

  /** Opens the setup window; without `force` it is a no-op once setup has completed. */
  function openWindow(force = false): void {
    if (!force && firstRunSetupService.isSetupCompleted()) {
      return;
    }
    openFirstRunSetupWindowHandler();
  }

  const openDictionarySetup = () => openFirstRunSetupWindowHandler({ fromSettings: true });
  return { service: firstRunSetupService, openWindow, openDictionarySetup };
}
