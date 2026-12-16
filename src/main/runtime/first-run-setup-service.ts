import fs from 'node:fs';
import type { DictionaryView } from './dictionary-onboarding';
import type { HachidoriHostStatus } from '../../shared/hachidori-sharing';
import {
  createDefaultSetupState,
  getDefaultConfigFilePaths,
  getSetupStateDictionaryBackend,
  hasCompletedSetupForBackend,
  getSetupStatePath,
  isSetupCompleted,
  readSetupState,
  writeSetupState,
  type SetupPluginInstallStatus,
  type SetupWindowsMpvShortcutInstallStatus,
  type SetupState,
} from '../../shared/setup-state';
import type { CliArgs } from '../../cli/args';
import type { DictionaryBackend } from '../../types/config';
import type {
  InstalledFirstRunPluginCandidate,
  LegacyMpvPluginRemovalResult,
} from './first-run-setup-plugin';
import type { CommandLineLauncherSnapshot } from './command-line-launcher';

export interface SetupWindowsMpvShortcutSnapshot {
  supported: boolean;
  startMenuEnabled: boolean;
  desktopEnabled: boolean;
  startMenuInstalled: boolean;
  desktopInstalled: boolean;
  status: 'installed' | 'optional' | 'skipped' | 'failed';
  message: string | null;
}

export interface SetupDictionaryStatus {
  dictionaryView?: DictionaryView;
  dictionaryBackend: DictionaryBackend;
  hachidoriHost?: HachidoriHostStatus;
  configReady: boolean;
  dictionaryCount: number;
  canFinish: boolean;
  externalYomitanConfigured: boolean;
}

export interface SetupStatusSnapshot extends SetupDictionaryStatus {
  pluginStatus: 'installed' | 'required' | 'failed';
  pluginInstallPathSummary: string | null;
  legacyMpvPluginPaths: string[];
  windowsMpvShortcuts: SetupWindowsMpvShortcutSnapshot;
  commandLineLauncher: CommandLineLauncherSnapshot;
  message: string | null;
  state: SetupState;
}

export interface PluginInstallResult {
  ok: boolean;
  pluginInstallStatus: SetupPluginInstallStatus;
  pluginInstallPathSummary: string | null;
  message: string;
}

export interface FirstRunSetupService {
  getDictionaryStatus: () => Promise<SetupDictionaryStatus>;
  ensureSetupStateInitialized: () => Promise<SetupStatusSnapshot>;
  getSetupStatus: () => Promise<SetupStatusSnapshot>;
  refreshStatus: (message?: string | null) => Promise<SetupStatusSnapshot>;
  markSetupInProgress: () => Promise<SetupStatusSnapshot>;
  markSetupCancelled: () => Promise<SetupState>;
  markSetupCompleted: () => Promise<SetupStatusSnapshot>;
  removeLegacyMpvPlugin: () => Promise<SetupStatusSnapshot>;
  configureWindowsMpvShortcuts: (preferences: {
    startMenuEnabled: boolean;
    desktopEnabled: boolean;
  }) => Promise<SetupStatusSnapshot>;
  installBun: () => Promise<SetupStatusSnapshot>;
  installCommandLineLauncher: () => Promise<SetupStatusSnapshot>;
  isSetupCompleted: () => boolean;
}

function hasAnyStartupCommandBeyondSetup(args: CliArgs): boolean {
  return Boolean(
    args.toggle ||
    args.toggleVisibleOverlay ||
    args.togglePrimarySubtitleBar ||
    args.launchMpv ||
    args.yomitan ||
    args.hachidori ||
    args.settings ||
    args.show ||
    args.hide ||
    args.showVisibleOverlay ||
    args.hideVisibleOverlay ||
    args.copySubtitle ||
    args.copySubtitleMultiple ||
    args.copySubtitleCount !== undefined ||
    args.mineSentence ||
    args.mineSentenceMultiple ||
    args.mineSentenceCount !== undefined ||
    args.updateLastCardFromClipboard ||
    args.refreshKnownWords ||
    args.toggleSecondarySub ||
    args.triggerFieldGrouping ||
    args.triggerSubsync ||
    args.markAudioCard ||
    args.toggleStatsOverlay ||
    args.markWatched ||
    args.toggleSubtitleSidebar ||
    args.openRuntimeOptions ||
    args.openSessionHelp ||
    args.openControllerSelect ||
    args.openControllerDebug ||
    args.openJimaku ||
    args.openTsukihime ||
    args.openYoutubePicker ||
    args.openPlaylistBrowser ||
    args.replayCurrentSubtitle ||
    args.playNextSubtitle ||
    args.cycleRuntimeOptionId !== undefined ||
    args.anilistStatus ||
    args.anilistLogout ||
    args.anilistSetup ||
    args.anilistRetryQueue ||
    args.dictionary ||
    args.stats ||
    args.jellyfin ||
    args.jellyfinLogin ||
    args.jellyfinLogout ||
    args.jellyfinLibraries ||
    args.jellyfinItems ||
    args.jellyfinSubtitles ||
    args.jellyfinSubtitleUrlsOnly ||
    args.jellyfinPlay ||
    args.jellyfinRemoteAnnounce ||
    args.jellyfinPreviewAuth ||
    args.texthooker ||
    args.update ||
    args.help,
  );
}

export function shouldAutoOpenFirstRunSetup(args: CliArgs): boolean {
  if (args.setup) return true;
  if (!args.start && !args.background) return false;
  return !hasAnyStartupCommandBeyondSetup(args);
}

export function isStandaloneFirstRunSetupCommand(args: CliArgs): boolean {
  return args.setup && !args.start && !hasAnyStartupCommandBeyondSetup(args);
}

function getPluginStatus(
  state: SetupState,
  pluginInstalled: boolean,
): SetupStatusSnapshot['pluginStatus'] {
  if (pluginInstalled) return 'installed';
  if (state.pluginInstallStatus === 'failed') return 'failed';
  return 'required';
}

function getWindowsMpvShortcutStatus(
  state: SetupState,
  installed: { startMenuInstalled: boolean; desktopInstalled: boolean },
): SetupWindowsMpvShortcutSnapshot['status'] {
  if (installed.startMenuInstalled || installed.desktopInstalled) return 'installed';
  if (state.windowsMpvShortcutLastStatus === 'skipped') return 'skipped';
  if (state.windowsMpvShortcutLastStatus === 'failed') return 'failed';
  return 'optional';
}

function getEffectiveWindowsMpvShortcutPreferences(
  state: SetupState,
  installed: { startMenuInstalled: boolean; desktopInstalled: boolean },
): { startMenuEnabled: boolean; desktopEnabled: boolean } {
  if (state.windowsMpvShortcutLastStatus === 'unknown') {
    return {
      startMenuEnabled: installed.startMenuInstalled,
      desktopEnabled: installed.desktopInstalled,
    };
  }

  return {
    startMenuEnabled: state.windowsMpvShortcutPreferences.startMenuEnabled,
    desktopEnabled: state.windowsMpvShortcutPreferences.desktopEnabled,
  };
}

function createUnsupportedCommandLineLauncherSnapshot(): CommandLineLauncherSnapshot {
  return {
    supported: false,
    bun: {
      status: 'missing',
      commandPath: null,
      version: null,
      installMethod: null,
      installCommand: null,
      message: 'Command-line launcher setup is unavailable in this runtime.',
    },
    launcher: {
      status: 'not_installable',
      commandPath: null,
      installPath: null,
      pathDir: null,
      shadowedBy: null,
      message: 'Command-line launcher setup is unavailable in this runtime.',
    },
  };
}

export function getFirstRunSetupCompletionMessage(snapshot: {
  dictionaryView?: DictionaryView;
  dictionaryBackend?: DictionaryBackend;
  hachidoriHost?: HachidoriHostStatus;
  configReady: boolean;
  dictionaryCount: number;
  externalYomitanConfigured: boolean;
}): string | null {
  if (!snapshot.configReady) {
    return 'Create or provide the config file before finishing setup.';
  }
  if (
    snapshot.hachidoriHost?.kind === 'disconnected' ||
    snapshot.hachidoriHost?.kind === 'unavailable'
  ) {
    return snapshot.hachidoriHost.message;
  }
  if (snapshot.hachidoriHost?.kind === 'connected' && snapshot.dictionaryCount < 1) {
    return 'Enable a term dictionary on the linked Hachidori host, then refresh status.';
  }
  if (!snapshot.externalYomitanConfigured && snapshot.dictionaryCount < 1) {
    const name = snapshot.dictionaryBackend === 'hachidori' ? 'Hachidori' : 'Yomitan';
    return snapshot.dictionaryView?.lookup.status === 'missing'
      ? snapshot.dictionaryView.lookup.message
      : `Install a ${name} term dictionary before finishing setup.`;
  }
  const lookup = snapshot.dictionaryView?.lookup;
  if (lookup && lookup.status !== 'verified' && lookup.status !== 'unverified') {
    return lookup.message;
  }
  return null;
}

async function resolveYomitanSetupStatus(deps: {
  configFilePaths: { jsoncPath: string; jsonPath: string };
  getYomitanDictionaryCount: () => Promise<number>;
  getDictionaryBackend?: () => DictionaryBackend;
  getHachidoriHostStatus?: () => Promise<HachidoriHostStatus>;
  isExternalYomitanConfigured?: () => boolean;
}): Promise<{
  configReady: boolean;
  dictionaryCount: number;
  externalYomitanConfigured: boolean;
  hachidoriHost?: HachidoriHostStatus;
}> {
  const configReady =
    fs.existsSync(deps.configFilePaths.jsoncPath) || fs.existsSync(deps.configFilePaths.jsonPath);
  const externalYomitanConfigured =
    deps.getDictionaryBackend?.() !== 'hachidori' &&
    (deps.isExternalYomitanConfigured?.() ?? false);

  const hachidoriHost =
    deps.getDictionaryBackend?.() === 'hachidori'
      ? await deps.getHachidoriHostStatus?.().catch(
          (error: unknown): HachidoriHostStatus => ({
            kind: 'unavailable',
            message: error instanceof Error ? error.message : 'Hachidori is unavailable.',
          }),
        )
      : undefined;
  if (hachidoriHost && hachidoriHost.kind !== 'local') {
    return {
      configReady,
      externalYomitanConfigured: false,
      hachidoriHost,
      dictionaryCount: hachidoriHost.kind === 'connected' ? hachidoriHost.dictionaryCount : 0,
    };
  }

  if (configReady && externalYomitanConfigured) {
    return {
      configReady,
      dictionaryCount: 0,
      externalYomitanConfigured,
    };
  }

  return {
    configReady,
    hachidoriHost,
    dictionaryCount: await deps.getYomitanDictionaryCount(),
    externalYomitanConfigured,
  };
}

export function createFirstRunSetupService(deps: {
  platform?: NodeJS.Platform;
  getDictionaryView?: (host?: HachidoriHostStatus) => Promise<DictionaryView | undefined>;
  configDir: string;
  getYomitanDictionaryCount: () => Promise<number>;
  getDictionaryBackend?: () => DictionaryBackend;
  getHachidoriHostStatus?: () => Promise<HachidoriHostStatus>;
  isExternalYomitanConfigured?: () => boolean;
  detectPluginInstalled: () => boolean | Promise<boolean>;
  detectLegacyMpvPluginCandidates?: () =>
    | InstalledFirstRunPluginCandidate[]
    | Promise<InstalledFirstRunPluginCandidate[]>;
  installPlugin?: () => Promise<PluginInstallResult>;
  removeLegacyMpvPlugins?: (
    candidates: InstalledFirstRunPluginCandidate[],
  ) => Promise<LegacyMpvPluginRemovalResult>;
  detectWindowsMpvShortcuts?: () =>
    | { startMenuInstalled: boolean; desktopInstalled: boolean }
    | Promise<{ startMenuInstalled: boolean; desktopInstalled: boolean }>;
  applyWindowsMpvShortcuts?: (preferences: {
    startMenuEnabled: boolean;
    desktopEnabled: boolean;
  }) => Promise<{ ok: boolean; status: SetupWindowsMpvShortcutInstallStatus; message: string }>;
  detectCommandLineLauncher?: () =>
    | CommandLineLauncherSnapshot
    | Promise<CommandLineLauncherSnapshot>;
  installBun?: () => Promise<{ ok: boolean; message: string }>;
  installCommandLineLauncher?: () => Promise<{
    ok: boolean;
    installPath: string | null;
    message: string;
  }>;
  onStateChanged?: (state: SetupState) => void;
}): FirstRunSetupService {
  const setupStatePath = getSetupStatePath(deps.configDir);
  const configFilePaths = getDefaultConfigFilePaths(deps.configDir);
  const isWindows = (deps.platform ?? process.platform) === 'win32';
  let completed = false;

  const getDictionaryBackend = () => deps.getDictionaryBackend?.() ?? 'yomitan';
  const readStoredState = (): SetupState =>
    readSetupState(setupStatePath) ?? createDefaultSetupState();
  // The file records one backend's status at a time. Project it onto the active
  // backend: a backend that finished before stays completed, any other stays
  // incomplete until its own dictionaries are ready.
  const projectState = (stored: SetupState): SetupState => {
    const backend = getDictionaryBackend();
    const finishedBefore = hasCompletedSetupForBackend(stored, backend);
    // Legacy files carry their completion only as the recorded status; keep it.
    const storedBackend = getSetupStateDictionaryBackend(stored);
    const completedDictionaryBackends = [
      ...new Set([
        ...(stored.completedDictionaryBackends ?? []),
        ...(stored.status === 'completed' ? [storedBackend] : []),
      ]),
    ];
    if (storedBackend === backend) return { ...stored, completedDictionaryBackends };
    return {
      ...stored,
      dictionaryBackend: backend,
      completedDictionaryBackends,
      status: finishedBefore ? 'completed' : 'incomplete',
      completedAt: finishedBefore ? stored.completedAt : null,
      completionSource: finishedBefore ? (stored.completionSource ?? 'user') : null,
      yomitanSetupMode: finishedBefore ? 'internal' : null,
      lastSeenYomitanDictionaryCount: 0,
    };
  };
  const readState = (): SetupState => projectState(readStoredState());
  const writeState = (state: SetupState): SetupState => {
    const backend = getDictionaryBackend();
    const others = (state.completedDictionaryBackends ?? []).filter((entry) => entry !== backend);
    state = {
      ...state,
      dictionaryBackend: backend,
      completedDictionaryBackends:
        state.status === 'completed'
          ? [...others, backend]
          : (state.completedDictionaryBackends ?? []),
    };
    writeSetupState(setupStatePath, state);
    completed = state.status === 'completed';
    deps.onStateChanged?.(state);
    return state;
  };

  const getDictionaryStatus = async (inspect = true): Promise<SetupDictionaryStatus> => {
    const status = await resolveYomitanSetupStatus({
      configFilePaths,
      getYomitanDictionaryCount: deps.getYomitanDictionaryCount,
      getDictionaryBackend,
      getHachidoriHostStatus: deps.getHachidoriHostStatus,
      isExternalYomitanConfigured: deps.isExternalYomitanConfigured,
    });
    const dictionaryView =
      inspect && !status.externalYomitanConfigured
        ? await deps.getDictionaryView?.(status.hachidoriHost)
        : undefined;
    const library = { ...status, dictionaryBackend: getDictionaryBackend(), dictionaryView };
    return { ...library, canFinish: getFirstRunSetupCompletionMessage(library) === null };
  };

  const buildSnapshot = async (
    state: SetupState,
    message: string | null = null,
    checked?: SetupDictionaryStatus,
  ) => {
    const dictionaryStatus = checked ?? (await getDictionaryStatus());
    const pluginInstalled = await deps.detectPluginInstalled();
    const legacyMpvPluginCandidates = (await deps.detectLegacyMpvPluginCandidates?.()) ?? [];
    const detectedWindowsMpvShortcuts = isWindows
      ? await deps.detectWindowsMpvShortcuts?.()
      : undefined;
    const commandLineLauncher =
      (await deps.detectCommandLineLauncher?.()) ?? createUnsupportedCommandLineLauncherSnapshot();
    const installedWindowsMpvShortcuts = {
      startMenuInstalled: detectedWindowsMpvShortcuts?.startMenuInstalled ?? false,
      desktopInstalled: detectedWindowsMpvShortcuts?.desktopInstalled ?? false,
    };
    const effectiveWindowsMpvShortcutPreferences = getEffectiveWindowsMpvShortcutPreferences(
      state,
      installedWindowsMpvShortcuts,
    );
    return {
      ...dictionaryStatus,
      pluginStatus: getPluginStatus(state, pluginInstalled),
      pluginInstallPathSummary: state.pluginInstallPathSummary,
      legacyMpvPluginPaths: legacyMpvPluginCandidates.map((candidate) => candidate.path),
      windowsMpvShortcuts: {
        supported: isWindows,
        startMenuEnabled: effectiveWindowsMpvShortcutPreferences.startMenuEnabled,
        desktopEnabled: effectiveWindowsMpvShortcutPreferences.desktopEnabled,
        startMenuInstalled: installedWindowsMpvShortcuts.startMenuInstalled,
        desktopInstalled: installedWindowsMpvShortcuts.desktopInstalled,
        status: getWindowsMpvShortcutStatus(state, installedWindowsMpvShortcuts),
        message: null,
      },
      commandLineLauncher,
      message,
      state,
    } satisfies SetupStatusSnapshot;
  };

  const refreshWithState = async (
    state: SetupState,
    message: string | null = null,
    checked?: SetupDictionaryStatus,
  ) => {
    const snapshot = await buildSnapshot(state, message, checked);
    if (snapshot.state.lastSeenYomitanDictionaryCount !== snapshot.dictionaryCount) {
      snapshot.state = writeState({
        ...snapshot.state,
        lastSeenYomitanDictionaryCount: snapshot.dictionaryCount,
      });
    }
    return snapshot;
  };

  return {
    getDictionaryStatus,
    ensureSetupStateInitialized: async () => {
      const stored = readStoredState();
      // Persist the active backend stamp so the launcher can tell which backend
      // the running app gates playback on.
      const state =
        getSetupStateDictionaryBackend(stored) === getDictionaryBackend()
          ? stored
          : writeState(projectState(stored));
      // Check definitions for new setups, including partially installed libraries on restart.
      // Do not add sample lookups to playback startup for users who already finished.
      const status = await getDictionaryStatus(!isSetupCompleted(state));
      const { configReady, dictionaryCount, externalYomitanConfigured, hachidoriHost, canFinish } =
        status;
      // A linked host is usually still connecting at startup, so an unreachable host
      // says nothing about its dictionaries; only a reachable empty host reopens setup.
      const hostUnreachable =
        hachidoriHost?.kind === 'disconnected' || hachidoriHost?.kind === 'unavailable';
      if (isSetupCompleted(state) && (canFinish || (configReady && hostUnreachable))) {
        completed = true;
        return refreshWithState(state, null, status);
      }

      if (canFinish) {
        const completedState = writeState({
          ...state,
          status: 'completed',
          completedAt: new Date().toISOString(),
          completionSource: 'legacy_auto_detected',
          yomitanSetupMode: externalYomitanConfigured ? 'external' : 'internal',
          lastSeenYomitanDictionaryCount: dictionaryCount,
        });
        return buildSnapshot(completedState, null, status);
      }

      return refreshWithState(
        writeState({
          ...state,
          status: state.status === 'cancelled' ? 'cancelled' : 'incomplete',
          completedAt: null,
          completionSource: null,
          yomitanSetupMode: null,
          lastSeenYomitanDictionaryCount: dictionaryCount,
        }),
        null,
        status,
      );
    },
    getSetupStatus: async () => refreshWithState(readState()),
    refreshStatus: async (message = null) => refreshWithState(readState(), message),
    markSetupInProgress: async () => {
      const state = readState();
      if (state.status === 'completed') {
        const legacyMpvPluginCandidates = (await deps.detectLegacyMpvPluginCandidates?.()) ?? [];
        if (legacyMpvPluginCandidates.length === 0) {
          completed = true;
          return refreshWithState(state);
        }
        completed = false;
        return refreshWithState(
          writeState({
            ...state,
            status: 'in_progress',
            completedAt: null,
            completionSource: null,
          }),
        );
      }
      return refreshWithState(writeState({ ...state, status: 'in_progress' }));
    },
    markSetupCancelled: async () => {
      const state = readState();
      if (state.status === 'completed') {
        completed = true;
        return state;
      }
      // The setup window is closing. Probing dictionaries here can reopen the parser during shutdown.
      return writeState({ ...state, status: 'cancelled' });
    },
    markSetupCompleted: async () => {
      const state = readState();
      const snapshot = await buildSnapshot(state);
      if (!snapshot.canFinish) {
        return snapshot;
      }
      snapshot.state = writeState({
        ...state,
        status: 'completed',
        completedAt: new Date().toISOString(),
        completionSource: 'user',
        yomitanSetupMode: snapshot.externalYomitanConfigured ? 'external' : 'internal',
        lastSeenYomitanDictionaryCount: snapshot.dictionaryCount,
      });
      return snapshot;
    },
    removeLegacyMpvPlugin: async () => {
      const candidates = (await deps.detectLegacyMpvPluginCandidates?.()) ?? [];
      if (candidates.length === 0) {
        return refreshWithState(readState(), 'No legacy mpv plugin files were found.');
      }
      if (!deps.removeLegacyMpvPlugins) {
        return refreshWithState(
          readState(),
          'Legacy mpv plugin removal is unavailable in this runtime.',
        );
      }

      const result = await deps.removeLegacyMpvPlugins(candidates);
      if (result.ok) {
        return refreshWithState(
          readState(),
          'Legacy mpv plugin removed. Regular mpv will no longer load SubMiner. SubMiner-managed playback will use the bundled runtime plugin.',
        );
      }

      const removedCount = result.removedPaths.length;
      const removedText = `${removedCount} legacy mpv plugin path${removedCount === 1 ? '' : 's'}`;
      const failedText = result.failedPaths
        .map((failure) => `${failure.path} (${failure.message})`)
        .join(', ');
      return refreshWithState(
        readState(),
        `Removed ${removedText}, but failed to remove: ${failedText}. Delete the failed paths manually from mpv scripts.`,
      );
    },
    configureWindowsMpvShortcuts: async (preferences) => {
      if (!isWindows || !deps.applyWindowsMpvShortcuts) {
        return refreshWithState(
          writeState({
            ...readState(),
            windowsMpvShortcutPreferences: {
              startMenuEnabled: preferences.startMenuEnabled,
              desktopEnabled: preferences.desktopEnabled,
            },
          }),
          null,
        );
      }
      const result = await deps.applyWindowsMpvShortcuts(preferences);
      const latestState = readState();
      return refreshWithState(
        writeState({
          ...latestState,
          windowsMpvShortcutPreferences: {
            startMenuEnabled: preferences.startMenuEnabled,
            desktopEnabled: preferences.desktopEnabled,
          },
          windowsMpvShortcutLastStatus: result.status,
        }),
        result.message,
      );
    },
    installBun: async () => {
      if (!deps.installBun) {
        return refreshWithState(readState(), 'Bun installation is unavailable in this runtime.');
      }
      const result = await deps.installBun();
      return refreshWithState(
        writeState({
          ...readState(),
          bunInstallStatus: result.ok ? 'installed' : 'failed',
        }),
        result.message,
      );
    },
    installCommandLineLauncher: async () => {
      if (!deps.installCommandLineLauncher) {
        return refreshWithState(
          readState(),
          'Command-line launcher installation is unavailable in this runtime.',
        );
      }
      const result = await deps.installCommandLineLauncher();
      return refreshWithState(
        writeState({
          ...readState(),
          launcherInstallStatus: result.ok ? 'installed' : 'failed',
          launcherInstallPath: result.ok ? result.installPath : null,
        }),
        result.message,
      );
    },
    isSetupCompleted: () => completed || isSetupCompleted(readState()),
  };
}
