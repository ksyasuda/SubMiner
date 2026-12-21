import test from 'node:test';
import assert from 'node:assert/strict';
import { DEFAULT_CONFIG, deepCloneConfig } from '../../config';
import { classifyConfigHotReloadDiff } from '../../core/services/config-hot-reload';
import {
  buildConfigHotReloadPayload,
  createConfigHotReloadAppliedHandler,
  createConfigHotReloadMessageHandler,
  createWatchConfigPathHandler,
} from './config-hot-reload-handlers';

test('createConfigHotReloadAppliedHandler runs all hot-reload effects', () => {
  const config = deepCloneConfig(DEFAULT_CONFIG);
  const calls: string[] = [];
  const ankiPatches: unknown[] = [];
  const sessionBindingWarnings: string[][] = [];

  const applyHotReload = createConfigHotReloadAppliedHandler({
    refreshJellyfin: () => calls.push('refresh:jellyfin'),
    setKeybindings: () => calls.push('set:keybindings'),
    setSessionBindings: (_sessionBindings, warnings) => {
      calls.push('set:session-bindings');
      sessionBindingWarnings.push(warnings.map((warning) => warning.message));
    },
    refreshGlobalAndOverlayShortcuts: () => calls.push('refresh:shortcuts'),
    setSecondarySubMode: (mode) => calls.push(`set:secondary:${mode}`),
    broadcastToOverlayWindows: (channel, payload) =>
      calls.push(`broadcast:${channel}:${typeof payload === 'string' ? payload : 'object'}`),
    applyAnkiRuntimeConfigPatch: (patch) => {
      ankiPatches.push(patch);
    },
  });

  applyHotReload(
    {
      hotReloadFields: [
        'jellyfin.serverUrl',
        'shortcuts',
        'secondarySub.defaultMode',
        'ankiConnect.ai',
        'subtitleStyle.autoPauseVideoOnHover',
      ],
      restartRequiredFields: [],
    },
    config,
  );

  assert.ok(calls.includes('refresh:jellyfin'));
  assert.ok(calls.includes('set:keybindings'));
  assert.ok(calls.includes('set:session-bindings'));
  assert.ok(calls.includes('refresh:shortcuts'));
  assert.ok(calls.includes(`set:secondary:${config.secondarySub.defaultMode}`));
  assert.ok(calls.some((entry) => entry.startsWith('broadcast:secondary-subtitle:mode:')));
  assert.ok(calls.includes('broadcast:config:hot-reload:object'));
  assert.deepEqual(ankiPatches, [{ ai: config.ankiConnect.ai.enabled }]);
  assert.equal(sessionBindingWarnings.length, 1);
  assert.ok(
    sessionBindingWarnings[0]?.some((message) =>
      message.includes('Rename shortcuts.toggleVisibleOverlayGlobal'),
    ),
  );
});

test('createConfigHotReloadAppliedHandler applies safe Anki, annotation, and logging changes', () => {
  const config = deepCloneConfig(DEFAULT_CONFIG);
  config.ankiConnect.behavior.autoUpdateNewCards = false;
  config.ankiConnect.deck = 'Mining';
  config.ankiConnect.knownWords.highlightEnabled = true;
  config.ankiConnect.knownWords.refreshMinutes = 90;
  config.ankiConnect.knownWords.decks = { Anime: ['Mining'] };
  config.ankiConnect.nPlusOne.enabled = true;
  config.ankiConnect.nPlusOne.minSentenceWords = 4;
  config.ankiConnect.fields.word = 'Expression';
  config.ankiConnect.fields.audio = 'SentenceAudioCustom';
  config.ankiConnect.fields.wordAudio = 'Pronunciation';
  config.ankiConnect.fields.image = 'ScreenshotCustom';
  config.ankiConnect.fields.sentence = 'SentenceCustom';
  config.ankiConnect.fields.miscInfo = 'MiscInfoCustom';
  config.ankiConnect.isLapis.sentenceCardModel = 'Sentence Card Custom';
  config.ankiConnect.isKiku.fieldGrouping = 'manual';
  config.ankiConnect.lapisKiku.wordCardKind = 'click';
  config.logging.level = 'debug';
  config.logging.rotation = 14;
  config.logging.files.mpv = true;
  const calls: string[] = [];
  const ankiPatches: unknown[] = [];

  const applyHotReload = createConfigHotReloadAppliedHandler({
    setKeybindings: () => calls.push('set:keybindings'),
    setSessionBindings: () => calls.push('set:session-bindings'),
    refreshGlobalAndOverlayShortcuts: () => calls.push('refresh:shortcuts'),
    setSecondarySubMode: () => calls.push('set:secondary'),
    broadcastToOverlayWindows: (channel) => calls.push(`broadcast:${channel}`),
    applyAnkiRuntimeConfigPatch: (patch) => {
      calls.push('anki:patch');
      ankiPatches.push(patch);
    },
    invalidateTokenizationCache: () => calls.push('invalidate:tokens'),
    refreshSubtitlePrefetch: () => calls.push('refresh:prefetch'),
    refreshCurrentSubtitle: () => calls.push('refresh:subtitle'),
    setLogLevel: (level) => calls.push(`log:${level}`),
    setLogRotation: (rotation) => calls.push(`rotation:${rotation}`),
    setLogFileToggles: (files) => calls.push(`files:${files.mpv}`),
  });

  applyHotReload(
    {
      hotReloadFields: [
        'ankiConnect.behavior.autoUpdateNewCards',
        'ankiConnect.deck',
        'ankiConnect.knownWords.highlightEnabled',
        'ankiConnect.knownWords.refreshMinutes',
        'ankiConnect.knownWords.decks',
        'ankiConnect.nPlusOne.enabled',
        'ankiConnect.nPlusOne.minSentenceWords',
        'ankiConnect.fields.word',
        'ankiConnect.fields.audio',
        'ankiConnect.fields.wordAudio',
        'ankiConnect.fields.image',
        'ankiConnect.fields.sentence',
        'ankiConnect.fields.miscInfo',
        'ankiConnect.isLapis.sentenceCardModel',
        'ankiConnect.isKiku.fieldGrouping',
        'ankiConnect.lapisKiku.wordCardKind',
        'logging.level',
        'logging.rotation',
        'logging.files.mpv',
      ],
      restartRequiredFields: [],
    },
    config,
  );

  assert.deepEqual(ankiPatches, [
    {
      deck: 'Mining',
      behavior: { autoUpdateNewCards: false },
      knownWords: config.ankiConnect.knownWords,
      nPlusOne: config.ankiConnect.nPlusOne,
      fields: {
        word: 'Expression',
        audio: 'SentenceAudioCustom',
        wordAudio: 'Pronunciation',
        image: 'ScreenshotCustom',
        sentence: 'SentenceCustom',
        miscInfo: 'MiscInfoCustom',
      },
      isLapis: config.ankiConnect.isLapis,
      isKiku: config.ankiConnect.isKiku,
      lapisKiku: { wordCardKind: 'click' },
    },
  ]);
  assert.ok(calls.includes('invalidate:tokens'));
  assert.ok(calls.includes('refresh:prefetch'));
  assert.ok(calls.includes('refresh:subtitle'));
  assert.ok(calls.includes('log:debug'));
  assert.ok(calls.includes('rotation:14'));
  assert.ok(calls.includes('files:true'));
  assert.ok(calls.includes('broadcast:config:hot-reload'));
});

test('switching note types updates grouping and deletion policy together without a restart', () => {
  const patches: unknown[] = [];
  const apply = createConfigHotReloadAppliedHandler({
    setKeybindings: () => undefined,
    setSessionBindings: () => undefined,
    refreshGlobalAndOverlayShortcuts: () => undefined,
    setSecondarySubMode: () => undefined,
    broadcastToOverlayWindows: () => undefined,
    applyAnkiRuntimeConfigPatch: (patch) => patches.push(patch),
  });
  const lapis = deepCloneConfig(DEFAULT_CONFIG);
  lapis.ankiConnect.isLapis.enabled = true;
  const kiku = deepCloneConfig(DEFAULT_CONFIG);
  kiku.ankiConnect.isKiku = { enabled: true, fieldGrouping: 'auto', deleteDuplicateInAuto: false };
  const senren = deepCloneConfig(DEFAULT_CONFIG);
  senren.ankiConnect.isSenren = {
    enabled: true,
    fieldGrouping: 'manual',
    deleteDuplicateInAuto: false,
  };

  for (const [before, after] of [
    [DEFAULT_CONFIG, lapis],
    [lapis, kiku],
    [kiku, senren],
  ] as const) {
    const diff = classifyConfigHotReloadDiff(before, after);
    assert.deepEqual(diff.restartRequiredFields, []);
    apply(diff, after);
  }
  assert.deepEqual(patches, [
    { isLapis: lapis.ankiConnect.isLapis },
    { isLapis: kiku.ankiConnect.isLapis, isKiku: kiku.ankiConnect.isKiku },
    { isKiku: senren.ankiConnect.isKiku, isSenren: senren.ankiConnect.isSenren },
  ]);
});

test('createConfigHotReloadAppliedHandler applies only changed Anki media options', () => {
  const config = deepCloneConfig(DEFAULT_CONFIG);
  config.ankiConnect.media.normalizeAudio = false;
  config.ankiConnect.media.mirrorMpvVolume = false;
  config.ankiConnect.media.reviewTiming = true;
  const ankiPatches: unknown[] = [];

  const applyHotReload = createConfigHotReloadAppliedHandler({
    setKeybindings: () => undefined,
    setSessionBindings: () => undefined,
    refreshGlobalAndOverlayShortcuts: () => undefined,
    setSecondarySubMode: () => undefined,
    broadcastToOverlayWindows: () => undefined,
    applyAnkiRuntimeConfigPatch: (patch) => ankiPatches.push(patch),
  });

  applyHotReload(
    {
      hotReloadFields: ['ankiConnect.media.normalizeAudio'],
      restartRequiredFields: [],
    },
    config,
  );
  applyHotReload(
    {
      hotReloadFields: ['ankiConnect.media.mirrorMpvVolume'],
      restartRequiredFields: [],
    },
    config,
  );
  applyHotReload(
    {
      hotReloadFields: ['ankiConnect.media.reviewTiming'],
      restartRequiredFields: [],
    },
    config,
  );

  assert.deepEqual(ankiPatches, [
    { media: { normalizeAudio: false } },
    { media: { mirrorMpvVolume: false } },
    { media: { reviewTiming: true } },
  ]);
});

test('buildConfigHotReloadPayload includes independent primary subtitle mode', () => {
  const config = deepCloneConfig(DEFAULT_CONFIG);
  config.subtitleStyle.primaryDefaultMode = 'hover';
  config.secondarySub.defaultMode = 'hidden';

  const payload = buildConfigHotReloadPayload(config);

  assert.equal(payload.primarySubMode, 'hover');
  assert.equal(payload.secondarySubMode, 'hidden');
});

test('buildConfigHotReloadPayload reflects added, removed, and remapped session bindings', () => {
  const config = deepCloneConfig(DEFAULT_CONFIG);
  config.stats.markWatchedKey = 'Ctrl+Shift+KeyW';
  config.shortcuts.openJimaku = null;
  config.keybindings = [
    { key: 'KeyF', command: null },
    { key: 'Ctrl+Alt+KeyM', command: ['show-text', 'custom'] },
  ];

  const payload = buildConfigHotReloadPayload(config);

  assert.equal(
    payload.sessionBindings.some(
      (binding) =>
        binding.sourcePath === 'stats.markWatchedKey' &&
        binding.originalKey === 'Ctrl+Shift+KeyW' &&
        binding.actionType === 'session-action' &&
        binding.actionId === 'markWatched',
    ),
    true,
  );
  assert.equal(
    payload.sessionBindings.some(
      (binding) =>
        binding.originalKey === 'Ctrl+Alt+KeyM' &&
        binding.actionType === 'mpv-command' &&
        binding.command.join(' ') === 'show-text custom',
    ),
    true,
  );
  assert.equal(
    payload.sessionBindings.some((binding) => binding.originalKey === 'KeyF'),
    false,
  );
  assert.equal(
    payload.sessionBindings.some(
      (binding) => binding.actionType === 'session-action' && binding.actionId === 'openJimaku',
    ),
    false,
  );
});

test('createConfigHotReloadAppliedHandler skips optional effects when no hot fields', () => {
  const config = deepCloneConfig(DEFAULT_CONFIG);
  const calls: string[] = [];

  const applyHotReload = createConfigHotReloadAppliedHandler({
    setKeybindings: () => calls.push('set:keybindings'),
    setSessionBindings: () => calls.push('set:session-bindings'),
    refreshGlobalAndOverlayShortcuts: () => calls.push('refresh:shortcuts'),
    setSecondarySubMode: () => calls.push('set:secondary'),
    broadcastToOverlayWindows: (channel) => calls.push(`broadcast:${channel}`),
    applyAnkiRuntimeConfigPatch: () => calls.push('anki:patch'),
  });

  applyHotReload(
    {
      hotReloadFields: [],
      restartRequiredFields: [],
    },
    config,
  );

  assert.deepEqual(calls, ['set:keybindings', 'set:session-bindings']);
});

test('createConfigHotReloadAppliedHandler forwards compiled session-binding warnings', () => {
  const config = deepCloneConfig(DEFAULT_CONFIG);
  config.shortcuts.openSessionHelp = 'Ctrl+?';
  const warnings: string[][] = [];

  const applyHotReload = createConfigHotReloadAppliedHandler({
    setKeybindings: () => {},
    setSessionBindings: (_sessionBindings, sessionBindingWarnings) => {
      warnings.push(sessionBindingWarnings.map((warning) => warning.message));
    },
    refreshGlobalAndOverlayShortcuts: () => {},
    setSecondarySubMode: () => {},
    broadcastToOverlayWindows: () => {},
    applyAnkiRuntimeConfigPatch: () => {},
  });

  applyHotReload(
    {
      hotReloadFields: ['shortcuts'],
      restartRequiredFields: [],
    },
    config,
  );

  assert.equal(warnings.length, 1);
  assert.ok(warnings[0]?.some((message) => message.includes('Unsupported accelerator key token')));
});

test('createConfigHotReloadMessageHandler mirrors message to OSD and desktop notification', () => {
  const calls: string[] = [];
  const handleMessage = createConfigHotReloadMessageHandler({
    showMpvOsd: (message) => calls.push(`osd:${message}`),
    showDesktopNotification: (title, options) => calls.push(`notify:${title}:${options.body}`),
  });

  handleMessage('Config reload failed');
  assert.deepEqual(calls, ['osd:Config reload failed', 'notify:SubMiner:Config reload failed']);
});

test('createConfigHotReloadMessageHandler routes message through configured notification surfaces', () => {
  const calls: string[] = [];
  const handleMessage = createConfigHotReloadMessageHandler({
    getNotificationType: () => 'both',
    showMpvOsd: (message) => calls.push(`osd:${message}`),
    showOverlayNotification: (payload) =>
      calls.push(`overlay:${payload.title}:${payload.body}:${payload.variant}`),
    showDesktopNotification: (title, options) => calls.push(`notify:${title}:${options.body}`),
  });

  handleMessage('Config reload failed');
  assert.deepEqual(calls, [
    'overlay:SubMiner:Config reload failed:warning',
    'notify:SubMiner:Config reload failed',
  ]);
});

test('watch config path handler watches file directly when config exists', () => {
  const calls: string[] = [];
  const watchConfigPath = createWatchConfigPathHandler({
    fileExists: () => true,
    dirname: (path) => path.split('/').slice(0, -1).join('/'),
    watchPath: (targetPath, nextListener) => {
      calls.push(`watch:${targetPath}`);
      nextListener('change', 'ignored');
      return { close: () => calls.push('close') };
    },
  });

  const watcher = watchConfigPath('/tmp/config.jsonc', () => calls.push('change'));
  watcher.close();
  assert.deepEqual(calls, ['watch:/tmp/config.jsonc', 'change', 'close']);
});

test('watch config path handler filters directory events to config files only', () => {
  const calls: string[] = [];
  const watchConfigPath = createWatchConfigPathHandler({
    fileExists: () => false,
    dirname: (path) => path.split('/').slice(0, -1).join('/'),
    watchPath: (_targetPath, nextListener) => {
      nextListener('change', 'foo.txt');
      nextListener('change', 'config.json');
      nextListener('change', 'config.jsonc');
      nextListener('change', null);
      return { close: () => {} };
    },
  });

  watchConfigPath('/tmp/config.jsonc', () => calls.push('change'));
  assert.deepEqual(calls, ['change', 'change', 'change']);
});
