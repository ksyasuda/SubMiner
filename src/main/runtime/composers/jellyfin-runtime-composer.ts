import {
  buildJellyfinSetupFormHtml,
  createEnsureMpvConnectedForJellyfinPlaybackHandler,
  createGetJellyfinClientInfoHandler,
  createGetResolvedJellyfinConfigHandler,
  createHandleJellyfinAuthCommands,
  createHandleJellyfinListCommands,
  createHandleJellyfinPlayCommand,
  createHandleJellyfinRemoteAnnounceCommand,
  createLaunchMpvIdleForJellyfinPlaybackHandler,
  createOpenJellyfinSetupWindowHandler,
  createPlayJellyfinItemInMpvHandler,
  createPreloadJellyfinExternalSubtitlesHandler,
  createRunJellyfinCommandHandler,
  createStartJellyfinRemoteSessionHandler,
  createStopJellyfinRemoteSessionHandler,
  createWaitForMpvConnectedHandler,
  createMaybeFocusExistingJellyfinSetupWindowHandler,
  parseJellyfinSetupSubmissionUrl,
} from '../domains/jellyfin';
import {
  composeJellyfinRemoteHandlers,
  type JellyfinRemoteComposerOptions,
} from './jellyfin-remote-composer';
import type { ComposerInputs, ComposerOutputs } from './contracts';

type EnsureMpvConnectedMainDeps = Parameters<
  typeof createEnsureMpvConnectedForJellyfinPlaybackHandler
>[0];
type PlayJellyfinItemMainDeps = Parameters<typeof createPlayJellyfinItemInMpvHandler>[0];
type HandlePlayCommandMainDeps = Parameters<typeof createHandleJellyfinPlayCommand>[0];
type HandleRemoteAnnounceMainDeps = Parameters<typeof createHandleJellyfinRemoteAnnounceCommand>[0];
type StartRemoteSessionMainDeps = Parameters<typeof createStartJellyfinRemoteSessionHandler>[0];
type RunJellyfinCommandMainDeps = Parameters<typeof createRunJellyfinCommandHandler>[0];
type OpenJellyfinSetupWindowMainDeps = Parameters<typeof createOpenJellyfinSetupWindowHandler>[0];

export type JellyfinRuntimeComposerOptions = ComposerInputs<{
  getResolvedJellyfinConfigMainDeps: Parameters<typeof createGetResolvedJellyfinConfigHandler>[0];
  getJellyfinClientInfoMainDeps: Parameters<typeof createGetJellyfinClientInfoHandler>[0];
  waitForMpvConnectedMainDeps: Parameters<typeof createWaitForMpvConnectedHandler>[0];
  launchMpvIdleForJellyfinPlaybackMainDeps: Parameters<
    typeof createLaunchMpvIdleForJellyfinPlaybackHandler
  >[0];
  ensureMpvConnectedForJellyfinPlaybackMainDeps: Omit<
    EnsureMpvConnectedMainDeps,
    'waitForMpvConnected' | 'launchMpvIdleForJellyfinPlayback'
  >;
  preloadJellyfinExternalSubtitlesMainDeps: Parameters<
    typeof createPreloadJellyfinExternalSubtitlesHandler
  >[0];
  playJellyfinItemInMpvMainDeps: Omit<
    PlayJellyfinItemMainDeps,
    | 'ensureMpvConnectedForPlayback'
    | 'preloadExternalSubtitles'
    | 'reportPlaybackSuperseded'
    | 'waitForTransitionReports'
    | 'trackPlaybackStart'
  >;
  remoteComposerOptions: Omit<
    JellyfinRemoteComposerOptions,
    'getClientInfo' | 'getJellyfinConfig' | 'playJellyfinItem'
  >;
  handleJellyfinAuthCommandsMainDeps: Parameters<typeof createHandleJellyfinAuthCommands>[0];
  handleJellyfinListCommandsMainDeps: Parameters<typeof createHandleJellyfinListCommands>[0];
  handleJellyfinPlayCommandMainDeps: Omit<HandlePlayCommandMainDeps, 'playJellyfinItemInMpv'>;
  handleJellyfinRemoteAnnounceCommandMainDeps: Omit<
    HandleRemoteAnnounceMainDeps,
    'startJellyfinRemoteSession'
  >;
  startJellyfinRemoteSessionMainDeps: Omit<
    StartRemoteSessionMainDeps,
    | 'getJellyfinConfig'
    | 'getClientInfo'
    | 'handlePlay'
    | 'handlePlaystate'
    | 'handleGeneralCommand'
  >;
  stopJellyfinRemoteSessionMainDeps: Parameters<typeof createStopJellyfinRemoteSessionHandler>[0];
  runJellyfinCommandMainDeps: Omit<
    RunJellyfinCommandMainDeps,
    | 'getJellyfinConfig'
    | 'getJellyfinClientInfo'
    | 'handleAuthCommands'
    | 'handleRemoteAnnounceCommand'
    | 'handleListCommands'
    | 'handlePlayCommand'
  >;
  maybeFocusExistingJellyfinSetupWindowMainDeps: Parameters<
    typeof createMaybeFocusExistingJellyfinSetupWindowHandler
  >[0];
  openJellyfinSetupWindowMainDeps: Omit<
    OpenJellyfinSetupWindowMainDeps,
    'maybeFocusExistingSetupWindow' | 'getResolvedJellyfinConfig' | 'getJellyfinClientInfo'
  >;
}>;

export type JellyfinRuntimeComposerResult = ComposerOutputs<{
  getResolvedJellyfinConfig: ReturnType<typeof createGetResolvedJellyfinConfigHandler>;
  getJellyfinClientInfo: ReturnType<typeof createGetJellyfinClientInfoHandler>;
  reportJellyfinRemoteProgress: ReturnType<
    typeof composeJellyfinRemoteHandlers
  >['reportJellyfinRemoteProgress'];
  reportJellyfinRemoteStopped: ReturnType<
    typeof composeJellyfinRemoteHandlers
  >['reportJellyfinRemoteStopped'];
  handleJellyfinPlaybackFailed: ReturnType<
    typeof composeJellyfinRemoteHandlers
  >['handleJellyfinPlaybackFailed'];
  handleJellyfinRemotePlay: ReturnType<
    typeof composeJellyfinRemoteHandlers
  >['handleJellyfinRemotePlay'];
  handleJellyfinRemotePlaystate: ReturnType<
    typeof composeJellyfinRemoteHandlers
  >['handleJellyfinRemotePlaystate'];
  handleJellyfinRemoteGeneralCommand: ReturnType<
    typeof composeJellyfinRemoteHandlers
  >['handleJellyfinRemoteGeneralCommand'];
  playJellyfinItemInMpv: ReturnType<typeof createPlayJellyfinItemInMpvHandler>;
  /** Connects to mpv, launching an idle player when none is running. */
  ensureMpvConnectedForPlayback: () => Promise<boolean>;
  startJellyfinRemoteSession: ReturnType<typeof createStartJellyfinRemoteSessionHandler>;
  stopJellyfinRemoteSession: ReturnType<typeof createStopJellyfinRemoteSessionHandler>;
  runJellyfinCommand: ReturnType<typeof createRunJellyfinCommandHandler>;
  openJellyfinSetupWindow: ReturnType<typeof createOpenJellyfinSetupWindowHandler>;
}>;

export function createRestartJellyfinRemoteSessionAfterSetupLoginHandler(deps: {
  getCurrentSession: () => unknown | null;
  startJellyfinRemoteSession: (options?: { explicit?: boolean }) => Promise<void>;
}) {
  return async (): Promise<void> => {
    const hasActiveSession = deps.getCurrentSession() !== null;
    await deps.startJellyfinRemoteSession(hasActiveSession ? { explicit: true } : undefined);
  };
}

export function composeJellyfinRuntimeHandlers(
  options: JellyfinRuntimeComposerOptions,
): JellyfinRuntimeComposerResult {
  const getResolvedJellyfinConfig = createGetResolvedJellyfinConfigHandler(
    options.getResolvedJellyfinConfigMainDeps,
  );
  const getJellyfinClientInfo = createGetJellyfinClientInfoHandler(
    options.getJellyfinClientInfoMainDeps,
  );

  const waitForMpvConnected = createWaitForMpvConnectedHandler(options.waitForMpvConnectedMainDeps);
  const launchMpvIdleForJellyfinPlayback = createLaunchMpvIdleForJellyfinPlaybackHandler(
    options.launchMpvIdleForJellyfinPlaybackMainDeps,
  );
  const ensureMpvConnectedForJellyfinPlayback = createEnsureMpvConnectedForJellyfinPlaybackHandler({
    ...options.ensureMpvConnectedForJellyfinPlaybackMainDeps,
    waitForMpvConnected: (timeoutMs) => waitForMpvConnected(timeoutMs),
    launchMpvIdleForJellyfinPlayback: () => launchMpvIdleForJellyfinPlayback(),
  });

  const preloadJellyfinExternalSubtitles = createPreloadJellyfinExternalSubtitlesHandler(
    options.preloadJellyfinExternalSubtitlesMainDeps,
  );
  const playJellyfinItemInMpv = createPlayJellyfinItemInMpvHandler({
    ...options.playJellyfinItemInMpvMainDeps,
    ensureMpvConnectedForPlayback: () => ensureMpvConnectedForJellyfinPlayback(),
    preloadExternalSubtitles: (params) => {
      void preloadJellyfinExternalSubtitles(params);
    },
    // The remote handlers are built below and share the report tracker with the stop handler.
    reportPlaybackSuperseded: (playback) => reportJellyfinPlaybackSuperseded(playback),
    waitForTransitionReports: () => waitForJellyfinTransitionReports(),
    trackPlaybackStart: (report, playback) => trackJellyfinPlaybackStart(report, playback),
  });

  const {
    reportJellyfinRemoteProgress,
    reportJellyfinRemoteStopped,
    reportJellyfinPlaybackSuperseded,
    handleJellyfinPlaybackFailed,
    waitForJellyfinTransitionReports,
    trackJellyfinPlaybackStart,
    handleJellyfinRemotePlay,
    handleJellyfinRemotePlaystate,
    handleJellyfinRemoteGeneralCommand,
  } = composeJellyfinRemoteHandlers({
    ...options.remoteComposerOptions,
    getClientInfo: () => getJellyfinClientInfo(),
    getJellyfinConfig: () => getResolvedJellyfinConfig(),
    playJellyfinItem: (params) =>
      playJellyfinItemInMpv(params as Parameters<typeof playJellyfinItemInMpv>[0]),
  });

  const handleJellyfinAuthCommands = createHandleJellyfinAuthCommands(
    options.handleJellyfinAuthCommandsMainDeps,
  );
  const handleJellyfinListCommands = createHandleJellyfinListCommands(
    options.handleJellyfinListCommandsMainDeps,
  );
  const handleJellyfinPlayCommand = createHandleJellyfinPlayCommand({
    ...options.handleJellyfinPlayCommandMainDeps,
    playJellyfinItemInMpv: (params) =>
      playJellyfinItemInMpv(params as Parameters<typeof playJellyfinItemInMpv>[0]),
  });

  let startJellyfinRemoteSession!: ReturnType<typeof createStartJellyfinRemoteSessionHandler>;
  const handleJellyfinRemoteAnnounceCommand = createHandleJellyfinRemoteAnnounceCommand({
    ...options.handleJellyfinRemoteAnnounceCommandMainDeps,
    startJellyfinRemoteSession: (startOptions) => startJellyfinRemoteSession(startOptions),
  });

  startJellyfinRemoteSession = createStartJellyfinRemoteSessionHandler({
    ...options.startJellyfinRemoteSessionMainDeps,
    getJellyfinConfig: () => getResolvedJellyfinConfig(),
    getClientInfo: () => getJellyfinClientInfo(),
    handlePlay: (payload) => handleJellyfinRemotePlay(payload),
    handlePlaystate: (payload) => handleJellyfinRemotePlaystate(payload),
    handleGeneralCommand: (payload) => handleJellyfinRemoteGeneralCommand(payload),
  });

  const stopJellyfinRemoteSession = createStopJellyfinRemoteSessionHandler(
    options.stopJellyfinRemoteSessionMainDeps,
  );

  const runJellyfinCommand = createRunJellyfinCommandHandler({
    ...options.runJellyfinCommandMainDeps,
    getJellyfinConfig: () => getResolvedJellyfinConfig(),
    getJellyfinClientInfo: (jellyfinConfig) => getJellyfinClientInfo(jellyfinConfig),
    handleAuthCommands: (params) => handleJellyfinAuthCommands(params),
    handleRemoteAnnounceCommand: (args) => handleJellyfinRemoteAnnounceCommand(args),
    handleListCommands: (params) => handleJellyfinListCommands(params),
    handlePlayCommand: (params) => handleJellyfinPlayCommand(params),
  });

  const maybeFocusExistingJellyfinSetupWindow = createMaybeFocusExistingJellyfinSetupWindowHandler(
    options.maybeFocusExistingJellyfinSetupWindowMainDeps,
  );
  const restartJellyfinRemoteSessionAfterSetupLogin =
    createRestartJellyfinRemoteSessionAfterSetupLoginHandler({
      getCurrentSession: () => options.startJellyfinRemoteSessionMainDeps.getCurrentSession(),
      startJellyfinRemoteSession: (startOptions) => startJellyfinRemoteSession(startOptions),
    });
  const openJellyfinSetupWindow = createOpenJellyfinSetupWindowHandler({
    ...options.openJellyfinSetupWindowMainDeps,
    maybeFocusExistingSetupWindow: maybeFocusExistingJellyfinSetupWindow,
    getResolvedJellyfinConfig: () => getResolvedJellyfinConfig(),
    getJellyfinClientInfo: () => getJellyfinClientInfo(),
    restartRemoteSession: () => restartJellyfinRemoteSessionAfterSetupLogin(),
    stopRemoteSession: () => stopJellyfinRemoteSession(),
  });

  return {
    getResolvedJellyfinConfig,
    getJellyfinClientInfo,
    reportJellyfinRemoteProgress,
    reportJellyfinRemoteStopped,
    handleJellyfinPlaybackFailed,
    handleJellyfinRemotePlay,
    handleJellyfinRemotePlaystate,
    handleJellyfinRemoteGeneralCommand,
    playJellyfinItemInMpv,
    ensureMpvConnectedForPlayback: () => ensureMpvConnectedForJellyfinPlayback(),
    startJellyfinRemoteSession,
    stopJellyfinRemoteSession,
    runJellyfinCommand,
    openJellyfinSetupWindow,
  };
}

export { buildJellyfinSetupFormHtml, parseJellyfinSetupSubmissionUrl };
