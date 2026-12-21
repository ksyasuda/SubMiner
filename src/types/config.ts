import type { AnkiConnectConfig, WordCardKind } from './anki';
import type { SubtitleGenerationConfig } from '../shared/subtitle-generation';
import type {
  AiConfig,
  AiFeatureConfig,
  AnilistCharacterDictionaryCollapsibleSectionsConfig,
  AnilistCharacterDictionaryProfileScope,
  AnilistConfig,
  DiscordPresenceConfig,
  ImmersionTrackingConfig,
  ImmersionTrackingRetentionMode,
  ImmersionTrackingRetentionPreset,
  TsukihimeConfig,
  TmdbConfig,
  JellyfinConfig,
  JimakuConfig,
  JimakuLanguagePreference,
  StatsConfig,
  YomitanConfig,
  YoutubeConfig,
  YoutubeMediaCacheMode,
  YoutubeSubtitleSource,
} from './integrations';
import type {
  ControllerButtonIndicesConfig,
  ControllerConfig,
  ResolvedControllerProfileConfig,
  ControllerTriggerInputMode,
  ControllerFaceButtonLabels,
  Keybinding,
  ResolvedControllerBindingsConfig,
  ResolvedControllerFieldGroupingBindings,
  ResolvedControllerReviewBindings,
} from './runtime';
import type {
  FrequencyDictionaryMatchMode,
  FrequencyDictionaryMode,
  NPlusOneMatchMode,
  ResolvedSubtitleFilterConfig,
  ResolvedSubtitleSidebarConfig,
  SecondarySubConfig,
  SubtitlePosition,
  SubtitleFilterConfig,
  SubtitleSidebarConfig,
  SubtitleStyleConfig,
} from './subtitle';
import type { NotificationType, OverlayNotificationPosition } from './notification';

export interface WebSocketConfig {
  enabled?: boolean | 'auto';
  port?: number;
}

export interface AnnotationWebSocketConfig {
  enabled?: boolean;
  port?: number;
}

export interface TexthookerConfig {
  launchAtStartup?: boolean;
  openBrowser?: boolean;
}

export type MpvLaunchMode = 'normal' | 'maximized' | 'fullscreen';
export type MpvBackend = 'auto' | 'hyprland' | 'sway' | 'x11' | 'macos' | 'windows';

export interface MpvConfig {
  executablePath?: string;
  launchMode?: MpvLaunchMode;
  profile?: string;
  socketPath?: string;
  backend?: MpvBackend;
  autoStartSubMiner?: boolean;
  pauseUntilOverlayReady?: boolean;
  subminerBinaryPath?: string;
  aniskipEnabled?: boolean;
  aniskipButtonKey?: string;
}

export type SubsyncMode = 'auto' | 'manual';

export interface SubsyncConfig {
  mode?: SubsyncMode;
  alass_path?: string;
  ffsubsync_path?: string;
  ffmpeg_path?: string;
  replace?: boolean;
}

export interface StartupWarmupsConfig {
  lowPowerMode?: boolean;
  mecab?: boolean;
  yomitanExtension?: boolean;
  subtitleDictionaries?: boolean;
  jellyfinRemoteSession?: boolean;
}

export type UpdateNotificationType = NotificationType;
export type UpdateChannel = 'stable' | 'prerelease';

export interface UpdatesConfig {
  enabled?: boolean;
  checkIntervalHours?: number;
  notificationType?: UpdateNotificationType;
  channel?: UpdateChannel;
}

export interface NotificationsConfig {
  overlayPosition?: OverlayNotificationPosition;
}

export type LogRotation = number;

export interface LogFilesConfig {
  app?: boolean;
  launcher?: boolean;
  mpv?: boolean;
}

export interface ShortcutsConfig {
  toggleVisibleOverlayGlobal?: string | null;
  copySubtitle?: string | null;
  copySubtitleMultiple?: string | null;
  updateLastCardFromClipboard?: string | null;
  triggerFieldGrouping?: string | null;
  triggerSubsync?: string | null;
  mineSentence?: string | null;
  mineSentenceMultiple?: string | null;
  multiCopyTimeoutMs?: number;
  toggleSecondarySub?: string | null;
  markAudioCard?: string | null;
  openCharacterDictionaryManager?: string | null;
  openRuntimeOptions?: string | null;
  openJimaku?: string | null;
  openTsukihime?: string | null;
  openSubtitleSelection?: string | null;
  openSubtitleGeneration?: string | null;
  openSessionHelp?: string | null;
  openControllerSelect?: string | null;
  openControllerDebug?: string | null;
  toggleSubtitleSidebar?: string | null;
  toggleNotificationHistory?: string | null;
  appendClipboardVideoToQueue?: string | null;
}

export interface RawShortcutsConfig extends ShortcutsConfig {
  /** @deprecated Use openTsukihime. */
  openAnimetosho?: string | null;
}

export type DictionaryBackend = 'yomitan' | 'hachidori';

/** One `plugins.<id>` entry; the id names the directory under `<config dir>/plugins/`. */
export interface PluginConfig {
  enabled?: boolean;
  /** Passed to the plugin as `ctx.settings`. */
  settings?: Record<string, unknown>;
}

export interface Config {
  dictionaryBackend?: DictionaryBackend;
  subtitlePosition?: SubtitlePosition;
  keybindings?: Keybinding[];
  websocket?: WebSocketConfig;
  annotationWebsocket?: AnnotationWebSocketConfig;
  texthooker?: TexthookerConfig;
  mpv?: MpvConfig;
  controller?: ControllerConfig;
  ankiConnect?: AnkiConnectConfig;
  shortcuts?: RawShortcutsConfig;
  secondarySub?: SecondarySubConfig;
  subsync?: SubsyncConfig;
  subtitleSelection?: { enabled?: boolean };
  subtitleGeneration?: Partial<SubtitleGenerationConfig>;
  startupWarmups?: StartupWarmupsConfig;
  subtitleStyle?: SubtitleStyleConfig;
  subtitleSidebar?: SubtitleSidebarConfig;
  subtitleFilter?: SubtitleFilterConfig;
  auto_start_overlay?: boolean;
  jimaku?: JimakuConfig;
  /** @deprecated Use tsukihime. */
  animetosho?: TsukihimeConfig;
  tsukihime?: TsukihimeConfig;
  tmdb?: TmdbConfig;
  anilist?: AnilistConfig;
  yomitan?: YomitanConfig;
  jellyfin?: JellyfinConfig;
  discordPresence?: DiscordPresenceConfig;
  ai?: AiConfig;
  youtube?: YoutubeConfig;
  immersionTracking?: ImmersionTrackingConfig;
  stats?: StatsConfig;
  updates?: UpdatesConfig;
  notifications?: NotificationsConfig;
  plugins?: Record<string, PluginConfig>;
  logging?: {
    level?: 'debug' | 'info' | 'warn' | 'error';
    rotation?: LogRotation;
    files?: LogFilesConfig;
  };
}

export type RawConfig = Config;

export interface ResolvedConfig {
  dictionaryBackend: DictionaryBackend;
  subtitlePosition: SubtitlePosition;
  keybindings: Keybinding[];
  websocket: Required<WebSocketConfig>;
  annotationWebsocket: Required<AnnotationWebSocketConfig>;
  texthooker: Required<TexthookerConfig>;
  mpv: {
    executablePath: string;
    launchMode: MpvLaunchMode;
    profile: string;
    socketPath: string;
    backend: MpvBackend;
    autoStartSubMiner: boolean;
    pauseUntilOverlayReady: boolean;
    subminerBinaryPath: string;
    aniskipEnabled: boolean;
    aniskipButtonKey: string;
  };
  controller: {
    enabled: boolean;
    preferredGamepadId: string;
    preferredGamepadLabel: string;
    smoothScroll: boolean;
    scrollPixelsPerSecond: number;
    horizontalJumpPixels: number;
    stickDeadzone: number;
    triggerInputMode: ControllerTriggerInputMode;
    faceButtonLabels: ControllerFaceButtonLabels;
    triggerDeadzone: number;
    repeatDelayMs: number;
    repeatIntervalMs: number;
    buttonIndices: Required<ControllerButtonIndicesConfig>;
    bindings: Required<ResolvedControllerBindingsConfig>;
    reviewBindings: ResolvedControllerReviewBindings;
    fieldGroupingBindings: ResolvedControllerFieldGroupingBindings;
    profiles: Record<string, ResolvedControllerProfileConfig>;
  };
  ankiConnect: AnkiConnectConfig & {
    enabled: boolean;
    url: string;
    pollingRate: number;
    proxy: {
      enabled: boolean;
      host: string;
      port: number;
      upstreamUrl: string;
    };
    tags: string[];
    fields: {
      word: string;
      audio: string;
      wordAudio: string;
      image: string;
      sentence: string;
      miscInfo: string;
      translation: string;
    };
    ai: AiFeatureConfig & {
      enabled: boolean;
    };
    media: {
      generateAudio: boolean;
      generateImage: boolean;
      imageType: 'static' | 'avif';
      imageFormat: 'jpg' | 'png' | 'webp';
      imageQuality: number;
      imageMaxWidth?: number;
      imageMaxHeight?: number;
      animatedFps: number;
      animatedMaxWidth: number;
      animatedMaxHeight?: number;
      animatedCrf: number;
      syncAnimatedImageToWordAudio: boolean;
      normalizeAudio: boolean;
      mirrorMpvVolume: boolean;
      reviewTiming: boolean;
      audioPadding: number;
      fallbackDuration: number;
      maxMediaDuration: number;
    };
    knownWords: {
      highlightEnabled: boolean;
      maturityEnabled: boolean;
      matureThresholdDays: number;
      refreshMinutes: number;
      addMinedWordsImmediately: boolean;
      matchMode: NPlusOneMatchMode;
      decks: Record<string, string[]>;
    };
    nPlusOne: {
      enabled: boolean;
      minSentenceWords: number;
    };
    behavior: {
      overwriteAudio: boolean;
      overwriteImage: boolean;
      mediaInsertMode: 'append' | 'prepend';
      highlightWord: boolean;
      notificationType: NotificationType;
      autoUpdateNewCards: boolean;
    };
    metadata: {
      pattern: string;
    };
    isLapis: {
      enabled: boolean;
      sentenceCardModel: string;
    };
    isKiku: {
      enabled: boolean;
      fieldGrouping: 'auto' | 'manual' | 'disabled';
      deleteDuplicateInAuto: boolean;
    };
    isSenren: {
      enabled: boolean;
      fieldGrouping: 'auto' | 'manual' | 'disabled';
      deleteDuplicateInAuto: boolean;
    };
    lapisKiku: {
      wordCardKind: WordCardKind;
    };
  };
  shortcuts: Required<ShortcutsConfig>;
  secondarySub: Required<SecondarySubConfig>;
  subsync: Required<SubsyncConfig>;
  subtitleSelection: { enabled: boolean };
  subtitleGeneration: SubtitleGenerationConfig;
  startupWarmups: {
    lowPowerMode: boolean;
    mecab: boolean;
    yomitanExtension: boolean;
    subtitleDictionaries: boolean;
    jellyfinRemoteSession: boolean;
  };
  subtitleStyle: Required<Omit<SubtitleStyleConfig, 'secondary' | 'frequencyDictionary'>> & {
    secondary: Required<NonNullable<SubtitleStyleConfig['secondary']>>;
    frequencyDictionary: {
      enabled: boolean;
      sourcePath: string;
      topX: number;
      mode: FrequencyDictionaryMode;
      matchMode: FrequencyDictionaryMatchMode;
      singleColor: string;
      bandedColors: [string, string, string, string, string];
    };
  };
  subtitleSidebar: ResolvedSubtitleSidebarConfig;
  subtitleFilter: ResolvedSubtitleFilterConfig;
  auto_start_overlay: boolean;
  jimaku: JimakuConfig & {
    apiBaseUrl: string;
    languagePreference: JimakuLanguagePreference;
    maxEntryResults: number;
    autoOpenWhenPrimarySubtitleMissing: boolean;
  };
  tsukihime: TsukihimeConfig & {
    apiBaseUrl: string;
    maxSearchResults: number;
  };
  tmdb: {
    apiKey: string;
    apiKeyCommand: string;
  };
  anilist: {
    enabled: boolean;
    accessToken: string;
    characterDictionary: {
      maxLoaded: number;
      maxCached: number;
      profileScope: AnilistCharacterDictionaryProfileScope;
      collapsibleSections: Required<AnilistCharacterDictionaryCollapsibleSectionsConfig>;
    };
  };
  yomitan: {
    externalProfilePath: string;
  };
  jellyfin: {
    enabled: boolean;
    serverUrl: string;
    recentServers: string[];
    username: string;
    defaultLibraryId: string;
    remoteControlEnabled: boolean;
    remoteControlAutoConnect: boolean;
    autoCastToThisComputer: boolean;
    homeLibraryIds: string[];
    autoAnnounce: boolean;
    pullPictures: boolean;
    iconCacheDir: string;
    directPlayPreferred: boolean;
    directPlayContainers: string[];
    transcodeVideoCodec: string;
    episodePlaylist: {
      enabled: boolean;
      maxEpisodes: number;
    };
  };
  discordPresence: {
    enabled: boolean;
    presenceStyle: import('./integrations').DiscordPresenceStylePreset;
    updateIntervalMs: number;
    debounceMs: number;
  };
  ai: AiConfig & {
    enabled: boolean;
    apiKey: string;
    apiKeyCommand: string;
    baseUrl: string;
    model: string;
    systemPrompt: string;
    requestTimeoutMs: number;
  };
  youtube: YoutubeConfig & {
    primarySubLanguages: string[];
    subtitleSource: YoutubeSubtitleSource;
    mediaCache: {
      mode: YoutubeMediaCacheMode;
      maxHeight: number;
    };
  };
  immersionTracking: {
    enabled: boolean;
    dbPath?: string;
    batchSize: number;
    flushIntervalMs: number;
    queueCap: number;
    payloadCapBytes: number;
    maintenanceIntervalMs: number;
    retentionMode: ImmersionTrackingRetentionMode;
    retentionPreset: ImmersionTrackingRetentionPreset;
    retention: {
      eventsDays: number;
      telemetryDays: number;
      sessionsDays: number;
      dailyRollupsDays: number;
      monthlyRollupsDays: number;
      vacuumIntervalDays: number;
    };
    lifetimeSummaries: {
      global: boolean;
      anime: boolean;
      media: boolean;
    };
  };
  stats: {
    toggleKey: string;
    markWatchedKey: string;
    serverPort: number;
    autoStartServer: boolean;
    autoOpenBrowser: boolean;
  };
  updates: Required<UpdatesConfig>;
  notifications: Required<NotificationsConfig>;
  plugins: Record<string, Required<PluginConfig>>;
  logging: {
    level: 'debug' | 'info' | 'warn' | 'error';
    rotation: LogRotation;
    files: Required<LogFilesConfig>;
  };
}

export interface ConfigValidationWarning {
  path: string;
  value: unknown;
  fallback: unknown;
  message: string;
}
