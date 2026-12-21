import type { ConfigHotReloadDiff } from '../../core/services/config-hot-reload';
import { compileSessionBindings } from '../../core/services/session-bindings';
import { resolveKeybindings } from '../../core/utils/keybindings';
import { resolveConfiguredShortcuts } from '../../core/utils/shortcut-config';
import { DEFAULT_CONFIG, DEFAULT_KEYBINDINGS } from '../../config';
import type { AnkiConnectConfig } from '../../types/anki';
import type { ConfigHotReloadPayload, ResolvedConfig, SecondarySubMode } from '../../types';
import type { NotificationType, OverlayNotificationPayload } from '../../types/notification';

type ConfigHotReloadAppliedDeps = {
  setKeybindings: (keybindings: ConfigHotReloadPayload['keybindings']) => void;
  setSessionBindings: (
    sessionBindings: ConfigHotReloadPayload['sessionBindings'],
    sessionBindingWarnings: ConfigHotReloadPayload['sessionBindingWarnings'],
  ) => void;
  refreshGlobalAndOverlayShortcuts: () => void;
  setSecondarySubMode: (mode: SecondarySubMode) => void;
  broadcastToOverlayWindows: (channel: string, payload: unknown) => void;
  applyAnkiRuntimeConfigPatch: (patch: Partial<AnkiConnectConfig>) => void;
  invalidateTokenizationCache?: () => void;
  refreshSubtitlePrefetch?: () => void;
  refreshCurrentSubtitle?: () => void;
  /** Re-reads the live line and re-parses the active cue list through the new filters. */
  refreshSubtitleFilter?: () => void;
  setLogLevel?: (level: ResolvedConfig['logging']['level']) => void;
  setLogRotation?: (rotation: ResolvedConfig['logging']['rotation']) => void;
  setLogFileToggles?: (files: ResolvedConfig['logging']['files']) => void;
  applyAniSkipConfig?: () => void;
  refreshJellyfin?: (serverChanged: boolean) => void;
  refreshJellyfinHome?: () => void;
};

type ConfigHotReloadMessageDeps = {
  getNotificationType?: () => NotificationType | undefined;
  showMpvOsd: (message: string) => void;
  showOverlayNotification?: (payload: OverlayNotificationPayload) => void;
  showDesktopNotification: (title: string, options: { body: string }) => void;
};

export function resolveSubtitleStyleForRenderer(config: ResolvedConfig) {
  if (!config.subtitleStyle) {
    return null;
  }
  return {
    ...config.subtitleStyle,
    nPlusOneColor: config.subtitleStyle.nPlusOneColor,
    knownWordColor: config.subtitleStyle.knownWordColor,
    nameMatchColor: config.subtitleStyle.nameMatchColor,
    enableJlpt: config.subtitleStyle.enableJlpt,
    frequencyDictionary: config.subtitleStyle.frequencyDictionary,
  };
}

export function buildConfigHotReloadPayload(config: ResolvedConfig): ConfigHotReloadPayload {
  const keybindings = resolveKeybindings(config, DEFAULT_KEYBINDINGS);
  const { bindings: sessionBindings, warnings: sessionBindingWarnings } = compileSessionBindings({
    keybindings,
    shortcuts: resolveConfiguredShortcuts(config, DEFAULT_CONFIG),
    statsToggleKey: config.stats.toggleKey,
    statsMarkWatchedKey: config.stats.markWatchedKey,
    platform:
      process.platform === 'darwin' ? 'darwin' : process.platform === 'win32' ? 'win32' : 'linux',
    rawConfig: config,
  });
  return {
    keybindings,
    sessionBindings,
    sessionBindingWarnings,
    subtitleStyle: resolveSubtitleStyleForRenderer(config),
    subtitleSidebar: config.subtitleSidebar,
    primarySubMode: config.subtitleStyle.primaryDefaultMode,
    secondarySubMode: config.secondarySub.defaultMode,
  };
}

function hasAnyHotReloadField(diff: ConfigHotReloadDiff, prefixes: string[]): boolean {
  return diff.hotReloadFields.some((field) =>
    prefixes.some((prefix) => field === prefix || field.startsWith(`${prefix}.`)),
  );
}

function buildAnkiRuntimeConfigPatch(
  diff: ConfigHotReloadDiff,
  config: ResolvedConfig,
): Partial<AnkiConnectConfig> | null {
  const patch: Partial<AnkiConnectConfig> = {};

  if (diff.hotReloadFields.includes('ankiConnect.ai')) {
    patch.ai = config.ankiConnect.ai.enabled;
  }
  if (diff.hotReloadFields.includes('ankiConnect.ai.enabled')) {
    patch.ai = config.ankiConnect.ai.enabled;
  }
  if (diff.hotReloadFields.includes('ankiConnect.behavior.autoUpdateNewCards')) {
    patch.behavior = { autoUpdateNewCards: config.ankiConnect.behavior.autoUpdateNewCards };
  }
  if (diff.hotReloadFields.includes('ankiConnect.deck')) {
    patch.deck = config.ankiConnect.deck;
  }
  const mediaPatch: NonNullable<AnkiConnectConfig['media']> = {};
  if (diff.hotReloadFields.includes('ankiConnect.media.normalizeAudio')) {
    mediaPatch.normalizeAudio = config.ankiConnect.media.normalizeAudio;
  }
  if (diff.hotReloadFields.includes('ankiConnect.media.mirrorMpvVolume')) {
    mediaPatch.mirrorMpvVolume = config.ankiConnect.media.mirrorMpvVolume;
  }
  if (diff.hotReloadFields.includes('ankiConnect.media.reviewTiming')) {
    mediaPatch.reviewTiming = config.ankiConnect.media.reviewTiming;
  }
  if (Object.keys(mediaPatch).length > 0) {
    patch.media = mediaPatch;
  }
  if (hasAnyHotReloadField(diff, ['ankiConnect.knownWords'])) {
    patch.knownWords = config.ankiConnect.knownWords;
  }
  if (hasAnyHotReloadField(diff, ['ankiConnect.nPlusOne'])) {
    patch.nPlusOne = config.ankiConnect.nPlusOne;
  }
  const fieldPatch: NonNullable<AnkiConnectConfig['fields']> = {};
  if (diff.hotReloadFields.includes('ankiConnect.fields.word')) {
    fieldPatch.word = config.ankiConnect.fields.word;
  }
  if (diff.hotReloadFields.includes('ankiConnect.fields.audio')) {
    fieldPatch.audio = config.ankiConnect.fields.audio;
  }
  if (diff.hotReloadFields.includes('ankiConnect.fields.wordAudio')) {
    fieldPatch.wordAudio = config.ankiConnect.fields.wordAudio;
  }
  if (diff.hotReloadFields.includes('ankiConnect.fields.image')) {
    fieldPatch.image = config.ankiConnect.fields.image;
  }
  if (diff.hotReloadFields.includes('ankiConnect.fields.sentence')) {
    fieldPatch.sentence = config.ankiConnect.fields.sentence;
  }
  if (diff.hotReloadFields.includes('ankiConnect.fields.miscInfo')) {
    fieldPatch.miscInfo = config.ankiConnect.fields.miscInfo;
  }
  if (Object.keys(fieldPatch).length > 0) {
    patch.fields = fieldPatch;
  }
  // Apply grouping and its deletion policy together when switching note types.
  if (hasAnyHotReloadField(diff, ['ankiConnect.isLapis']))
    patch.isLapis = config.ankiConnect.isLapis;
  if (hasAnyHotReloadField(diff, ['ankiConnect.isKiku'])) patch.isKiku = config.ankiConnect.isKiku;
  if (hasAnyHotReloadField(diff, ['ankiConnect.isSenren']))
    patch.isSenren = config.ankiConnect.isSenren;
  if (diff.hotReloadFields.includes('ankiConnect.lapisKiku.wordCardKind')) {
    patch.lapisKiku = { wordCardKind: config.ankiConnect.lapisKiku.wordCardKind };
  }

  return Object.keys(patch).length > 0 ? patch : null;
}

function hasAnnotationRuntimeHotReload(diff: ConfigHotReloadDiff): boolean {
  return hasAnyHotReloadField(diff, [
    'ankiConnect.knownWords',
    'ankiConnect.nPlusOne',
    'ankiConnect.fields.word',
    'subtitleStyle.nameMatchEnabled',
    'subtitleStyle.nameMatchImagesEnabled',
  ]);
}

export function createConfigHotReloadAppliedHandler(deps: ConfigHotReloadAppliedDeps) {
  return (diff: ConfigHotReloadDiff, config: ResolvedConfig): void => {
    const serverChanged = hasAnyHotReloadField(diff, ['jellyfin.enabled', 'jellyfin.serverUrl']);
    if (serverChanged || diff.hotReloadFields.includes('jellyfin.castingMode')) {
      deps.refreshJellyfin?.(serverChanged);
    } else if (diff.hotReloadFields.includes('jellyfin.homeLibraryIds')) {
      deps.refreshJellyfinHome?.();
    }
    const payload = buildConfigHotReloadPayload(config);
    deps.setKeybindings(payload.keybindings);
    deps.setSessionBindings(payload.sessionBindings, payload.sessionBindingWarnings);

    if (
      diff.hotReloadFields.includes('shortcuts') ||
      diff.hotReloadFields.includes('subtitleSelection')
    ) {
      deps.refreshGlobalAndOverlayShortcuts();
    }

    if (diff.hotReloadFields.includes('secondarySub.defaultMode')) {
      deps.setSecondarySubMode(payload.secondarySubMode);
      deps.broadcastToOverlayWindows('secondary-subtitle:mode', payload.secondarySubMode);
    }

    const ankiPatch = buildAnkiRuntimeConfigPatch(diff, config);
    if (ankiPatch) {
      deps.applyAnkiRuntimeConfigPatch(ankiPatch);
    }

    if (diff.hotReloadFields.includes('subtitleFilter')) {
      deps.refreshSubtitleFilter?.();
    }

    if (hasAnnotationRuntimeHotReload(diff)) {
      deps.invalidateTokenizationCache?.();
      deps.refreshSubtitlePrefetch?.();
      deps.refreshCurrentSubtitle?.();
    }

    if (diff.hotReloadFields.includes('logging.level')) {
      deps.setLogLevel?.(config.logging.level);
    }
    if (diff.hotReloadFields.includes('logging.rotation')) {
      deps.setLogRotation?.(config.logging.rotation);
    }
    if (hasAnyHotReloadField(diff, ['logging.files'])) {
      deps.setLogFileToggles?.(config.logging.files);
    }

    if (hasAnyHotReloadField(diff, ['mpv.aniskipEnabled', 'mpv.aniskipButtonKey'])) {
      deps.applyAniSkipConfig?.();
    }

    if (diff.hotReloadFields.length > 0) {
      deps.broadcastToOverlayWindows('config:hot-reload', payload);
    }
  };
}

export function createConfigHotReloadMessageHandler(deps: ConfigHotReloadMessageDeps) {
  return (message: string): void => {
    const type = deps.getNotificationType?.() ?? 'osd-system';
    if (type === 'none') {
      return;
    }
    if (type === 'overlay' || type === 'both') {
      deps.showOverlayNotification?.({
        title: 'SubMiner',
        body: message,
        variant: 'warning',
      });
    }
    if (type === 'osd' || type === 'osd-system') {
      deps.showMpvOsd(message);
    }
    if (type === 'system' || type === 'both' || type === 'osd-system') {
      deps.showDesktopNotification('SubMiner', { body: message });
    }
  };
}

type ConfigWatchListener = (eventType: string, filename: string | null) => void;

// Watches the config file, or its directory (filtered to config.json[c]) when the file
// does not exist yet, and calls onChange for relevant events.
export function createWatchConfigPathHandler(deps: {
  fileExists: (path: string) => boolean;
  dirname: (path: string) => string;
  watchPath: (targetPath: string, listener: ConfigWatchListener) => { close: () => void };
}) {
  return (configPath: string, onChange: () => void): { close: () => void } => {
    const watchTarget = deps.fileExists(configPath) ? configPath : deps.dirname(configPath);
    const watcher = deps.watchPath(watchTarget, (_eventType, filename) => {
      if (watchTarget === configPath) {
        onChange();
        return;
      }

      const normalized =
        typeof filename === 'string' ? filename : filename ? String(filename) : undefined;
      if (!normalized || normalized === 'config.json' || normalized === 'config.jsonc') {
        onChange();
      }
    });
    return {
      close: () => watcher.close(),
    };
  };
}

export function buildRestartRequiredConfigMessage(fields: string[]): string {
  return `Config updated; restart required for: ${fields.join(', ')}`;
}
