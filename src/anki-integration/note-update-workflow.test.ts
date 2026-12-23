import test from 'node:test';
import assert from 'node:assert/strict';
import {
  NoteUpdateWorkflow,
  type NoteUpdateWorkflowDeps,
  type NoteUpdateWorkflowNoteInfo,
} from './note-update-workflow';
import type { CardUpdateNotice } from './ui-feedback';
import type { SubtitleMiningContext } from '../types/subtitle';
import type { CardKind } from '../types/anki';
import { applyCardKindFlagFields } from './card-kinds';
import { STATS_MINING_TAG } from '../shared/anki-source';

function setCardTypeFields(
  updatedFields: Record<string, string>,
  availableFieldNames: string[],
  cardKind: CardKind,
): void {
  applyCardKindFlagFields(
    updatedFields,
    cardKind,
    (preferredName) =>
      availableFieldNames.find((name) => name.toLowerCase() === preferredName.toLowerCase()) ??
      null,
  );
}

function createWorkflowHarness() {
  const updates: Array<{ noteId: number; fields: Record<string, string> }> = [];
  const notifications: Array<{
    noteId: number;
    label: string | number;
    notice?: CardUpdateNotice;
  }> = [];
  const warnings: string[] = [];

  const deps: NoteUpdateWorkflowDeps = {
    client: {
      notesInfo: async (_noteIds: number[]) =>
        [
          {
            noteId: 42,
            fields: {
              Expression: { value: 'taberu' },
              Sentence: { value: '' },
            },
          },
        ] satisfies NoteUpdateWorkflowNoteInfo[],
      updateNoteFields: async (noteId: number, fields: Record<string, string>) => {
        updates.push({ noteId, fields });
      },
      storeMediaFile: async () => undefined,
      deleteNotes: async () => undefined,
    },
    getConfig: () => ({
      fields: {
        sentence: 'Sentence',
      },
      media: {},
      behavior: {},
    }),
    getCurrentSubtitleText: () => 'subtitle-text',
    getCurrentSubtitleStart: () => 12.3,
    getEffectiveSentenceCardConfig: () => ({
      sentenceField: 'Sentence',
      lapisEnabled: false,
      kikuEnabled: false,
      fieldGroupingMode: 'disabled' as const,
    }),
    isNoteInConfiguredDeck: async () => true,
    appendKnownWordsFromNoteInfo: (_noteInfo: NoteUpdateWorkflowNoteInfo) => undefined,
    removeKnownWordNote: (_noteId: number) => undefined,
    extractFields: (fields: Record<string, { value: string }>) => {
      const out: Record<string, string> = {};
      for (const [key, value] of Object.entries(fields)) {
        out[key.toLowerCase()] = value.value;
      }
      return out;
    },
    findDuplicateNote: async (_expression, _excludeNoteId, _noteInfo) => null,
    handleFieldGroupingAuto: async (_originalNoteId, _newNoteId, _newNoteInfo, _expression) =>
      undefined,
    handleFieldGroupingManual: async (_originalNoteId, _newNoteId, _newNoteInfo, _expression) =>
      false,
    processSentence: (text: string, _noteFields: Record<string, string>) => text,
    setCardTypeFields,
    resolveConfiguredFieldName: (noteInfo: NoteUpdateWorkflowNoteInfo, preferred?: string) => {
      if (!preferred) return null;
      const names = Object.keys(noteInfo.fields);
      return names.find((name) => name.toLowerCase() === preferred.toLowerCase()) ?? null;
    },
    getAnimatedImageLeadInSeconds: async () => 0,
    mergeFieldValue: (_existing: string, next: string, _overwrite: boolean) => next,
    generateAudioFilename: () => 'audio_1.mp3',
    generateAudio: async () => null,
    generateImageFilename: () => 'image_1.jpg',
    generateImage: async () => null,
    formatMiscInfoPattern: () => '',
    addConfiguredTagsToNote: async () => undefined,
    showNotification: async (noteId, label, notice) => {
      notifications.push({ noteId, label, notice });
    },
    showOsdNotification: (_text: string) => undefined,
    beginUpdateProgress: (_text: string) => undefined,
    endUpdateProgress: () => undefined,
    logWarn: (message: string, ..._args: unknown[]) => warnings.push(message),
    logInfo: (_message: string) => undefined,
    logError: (_message: string) => undefined,
  };

  return {
    workflow: new NoteUpdateWorkflow(deps),
    updates,
    notifications,
    warnings,
    deps,
  };
}

test('NoteUpdateWorkflow preserves stats cards discovered by polling', async () => {
  const { workflow, deps, updates } = createWorkflowHarness();
  const note = {
    noteId: 42,
    tags: [STATS_MINING_TAG],
    fields: { Expression: { value: '猫' }, Sentence: { value: '猫がいる。' } },
  };
  deps.client.notesInfo = async () => [note];
  deps.consumeSubtitleMiningContext = () => assert.fail('Must not consume queued mining context');
  deps.findDuplicateNote = async () => assert.fail('Must not regroup a stats card');
  let cachedNote: NoteUpdateWorkflowNoteInfo | undefined;
  deps.appendKnownWordsFromNoteInfo = (value) => {
    cachedNote = value;
  };

  await workflow.execute(42);

  assert.deepEqual(updates, []);
  assert.equal(cachedNote, note);
});

test('NoteUpdateWorkflow saves just the sentence when media is disabled', async () => {
  const harness = createWorkflowHarness();
  harness.deps.getConfig = () => ({ media: { generateAudio: false, generateImage: false } });

  await harness.workflow.execute(42);

  assert.equal(harness.updates.length, 1);
  assert.equal(harness.updates[0]?.noteId, 42);
  assert.equal(harness.updates[0]?.fields.Sentence, 'subtitle-text');
  assert.deepEqual(harness.notifications, [{ noteId: 42, label: 'taberu', notice: undefined }]);
});

test('missing media destinations prevent generation and upload but keep the sentence', async () => {
  const { deps, workflow, updates, notifications } = createWorkflowHarness();
  const calls: string[] = [];
  deps.generateAudio = async () => {
    calls.push('audio');
    return Buffer.from('audio');
  };
  deps.generateImage = async () => {
    calls.push('image');
    return Buffer.from('image');
  };
  deps.client.storeMediaFile = async (name) => {
    calls.push(name);
  };

  await workflow.execute(42);

  assert.deepEqual(calls, []);
  assert.deepEqual(updates, [{ noteId: 42, fields: { Sentence: 'subtitle-text' } }]);
  assert.deepEqual(notifications, [
    {
      noteId: 42,
      label: 'taberu',
      notice: {
        status: 'partial',
        detail: 'missing audio field "SentenceAudio", missing image field "Picture"',
      },
    },
  ]);
});

test('an audio upload failure still saves the mapped image and sentence', async () => {
  const { deps, workflow, updates, notifications } = createWorkflowHarness();
  deps.getConfig = () => ({ fields: { audio: 'clip', image: 'still' } });
  deps.client.notesInfo = async () => [
    {
      noteId: 42,
      fields: { Sentence: { value: '' }, Clip: { value: '' }, Still: { value: '' } },
    },
  ];
  deps.generateAudio = async () => Buffer.from('audio');
  deps.generateImage = async () => Buffer.from('image');
  deps.client.storeMediaFile = async (name) => {
    if (name.endsWith('.mp3')) throw new Error('upload rejected');
  };

  await workflow.execute(42);

  assert.deepEqual(updates, [
    {
      noteId: 42,
      fields: {
        Sentence: 'subtitle-text',
        Still: '<img src="image_1.jpg">',
      },
    },
  ]);
  assert.deepEqual(
    notifications.map(({ notice }) => notice),
    [{ status: 'partial', detail: 'audio upload failed' }],
  );
});

test('no generated media and no other changes report failure without an empty write', async () => {
  const { deps, workflow, updates, notifications } = createWorkflowHarness();
  deps.getCurrentSubtitleText = () => undefined;
  deps.client.notesInfo = async () => [
    {
      noteId: 42,
      fields: { SentenceAudio: { value: '' }, Picture: { value: '' } },
    },
  ];
  deps.generateImage = async () => {
    throw new Error('capture failed');
  };

  await workflow.execute(42);

  assert.deepEqual(updates, []);
  assert.deepEqual(
    notifications.map(({ notice }) => notice),
    [{ status: 'failed', detail: 'audio generation failed, image generation failed' }],
  );
});

test('NoteUpdateWorkflow uses configured fields for word-card enrichment with Lapis and Kiku enabled', async () => {
  const harness = createWorkflowHarness();
  harness.deps.getConfig = () => ({
    fields: {
      sentence: 'Context',
      audio: 'ContextAudio',
    },
    media: {
      generateAudio: true,
      generateImage: false,
    },
    behavior: {},
  });
  harness.deps.getEffectiveSentenceCardConfig = () => ({
    sentenceField: 'Sentence',
    lapisEnabled: true,
    kikuEnabled: true,
    fieldGroupingMode: 'disabled',
  });
  harness.deps.client.notesInfo = async () =>
    [
      {
        noteId: 42,
        fields: {
          Expression: { value: 'taberu' },
          Sentence: { value: '' },
          SentenceAudio: { value: '' },
          Context: { value: '' },
          ContextAudio: { value: '' },
        },
      },
    ] satisfies NoteUpdateWorkflowNoteInfo[];
  harness.deps.generateAudio = async () => Buffer.from('audio');

  await harness.workflow.execute(42);

  assert.equal(harness.updates.length, 1);
  assert.deepEqual(harness.updates[0]?.fields, {
    Context: 'subtitle-text',
    ContextAudio: '[sound:audio_1.mp3]',
  });
  assert.deepEqual(harness.notifications, [{ noteId: 42, label: 'taberu', notice: undefined }]);
});

test('NoteUpdateWorkflow updates sentence furigana when highlight processor changes it', async () => {
  const harness = createWorkflowHarness();
  harness.deps.getCurrentSubtitleText = () => 'tokugi';
  harness.deps.client.notesInfo = async () =>
    [
      {
        noteId: 42,
        fields: {
          Expression: { value: 'tokugi' },
          Sentence: { value: 'tokugi' },
          SentenceFurigana: { value: '<span class="term">tokugi</span>' },
        },
      },
    ] satisfies NoteUpdateWorkflowNoteInfo[];
  harness.deps.processSentenceFurigana = (sentenceFurigana) =>
    sentenceFurigana.replace('tokugi', '<b>tokugi</b>');

  await harness.workflow.execute(42);

  assert.equal(harness.updates.length, 1);
  assert.deepEqual(harness.updates[0]?.fields, {
    Sentence: 'tokugi',
    SentenceFurigana: '<span class="term"><b>tokugi</b></span>',
  });
});

test('NoteUpdateWorkflow marks enriched Kiku word cards as word-and-sentence cards', async () => {
  const harness = createWorkflowHarness();
  harness.deps.getEffectiveSentenceCardConfig = () => ({
    sentenceField: 'Sentence',
    lapisEnabled: false,
    kikuEnabled: true,
    fieldGroupingMode: 'manual',
  });
  harness.deps.client.notesInfo = async () =>
    [
      {
        noteId: 42,
        fields: {
          Expression: { value: 'taberu' },
          Sentence: { value: '' },
          IsWordAndSentenceCard: { value: '' },
          IsSentenceCard: { value: '' },
          IsAudioCard: { value: '' },
        },
      },
    ] satisfies NoteUpdateWorkflowNoteInfo[];

  await harness.workflow.execute(42);

  assert.equal(harness.updates.length, 1);
  assert.deepEqual(harness.updates[0]?.fields, {
    Sentence: 'subtitle-text',
    IsWordAndSentenceCard: 'x',
    IsSentenceCard: '',
    IsAudioCard: '',
  });
});

test('NoteUpdateWorkflow no-ops when note info is missing', async () => {
  const harness = createWorkflowHarness();
  harness.deps.client.notesInfo = async () => [];

  await harness.workflow.execute(777);

  assert.equal(harness.updates.length, 0);
  assert.equal(harness.notifications.length, 0);
  assert.equal(harness.warnings.length, 1);
});

test('NoteUpdateWorkflow updates note before auto field grouping merge', async () => {
  const harness = createWorkflowHarness();
  const callOrder: string[] = [];
  let notesInfoCallCount = 0;
  harness.deps.getEffectiveSentenceCardConfig = () => ({
    sentenceField: 'Sentence',
    lapisEnabled: false,
    kikuEnabled: true,
    fieldGroupingMode: 'auto',
  });
  harness.deps.findDuplicateNote = async () => 99;
  harness.deps.client.notesInfo = async () => {
    notesInfoCallCount += 1;
    if (notesInfoCallCount === 1) {
      return [
        {
          noteId: 42,
          fields: {
            Expression: { value: 'taberu' },
            Sentence: { value: '' },
          },
        },
      ] satisfies NoteUpdateWorkflowNoteInfo[];
    }
    return [
      {
        noteId: 42,
        fields: {
          Expression: { value: 'taberu' },
          Sentence: { value: 'subtitle-text' },
        },
      },
    ] satisfies NoteUpdateWorkflowNoteInfo[];
  };
  harness.deps.client.updateNoteFields = async (noteId, fields) => {
    callOrder.push('update');
    harness.updates.push({ noteId, fields });
  };
  harness.deps.handleFieldGroupingAuto = async (
    _originalNoteId,
    _newNoteId,
    newNoteInfo,
    _expression,
  ) => {
    callOrder.push('auto');
    assert.equal(newNoteInfo.fields.Sentence?.value, 'subtitle-text');
  };

  await harness.workflow.execute(42);

  assert.deepEqual(callOrder, ['update', 'auto']);
  assert.equal(harness.updates.length, 1);
});

test('NoteUpdateWorkflow passes animated image lead-in when syncing avif to word audio', async () => {
  const harness = createWorkflowHarness();
  let receivedLeadInSeconds = 0;

  harness.deps.client.notesInfo = async () =>
    [
      {
        noteId: 42,
        fields: {
          Expression: { value: 'taberu' },
          ExpressionAudio: { value: '[sound:word.mp3]' },
          Sentence: { value: '' },
          Picture: { value: '' },
        },
      },
    ] satisfies NoteUpdateWorkflowNoteInfo[];
  harness.deps.getConfig = () => ({
    fields: {
      sentence: 'Sentence',
      image: 'Picture',
    },
    media: {
      generateImage: true,
      imageType: 'avif',
      syncAnimatedImageToWordAudio: true,
    },
    behavior: {},
  });
  harness.deps.getAnimatedImageLeadInSeconds = async () => 1.25;
  harness.deps.generateImage = async (leadInSeconds?: number) => {
    receivedLeadInSeconds = leadInSeconds ?? 0;
    return Buffer.from('image');
  };

  await harness.workflow.execute(42);

  assert.equal(receivedLeadInSeconds, 1.25);
});

test('NoteUpdateWorkflow uses subtitle sidebar context for sentence media timing', async () => {
  const harness = createWorkflowHarness();
  const sidebarContext = {
    source: 'subtitle-sidebar' as const,
    text: 'sidebar previous line',
    startTime: 10,
    endTime: 12,
    capturedAtMs: 123,
  };
  let audioContext: unknown = null;
  let imageContext: unknown = null;
  let miscInfoStartTime: number | undefined;

  harness.deps.client.notesInfo = async () =>
    [
      {
        noteId: 42,
        fields: {
          Expression: { value: 'taberu' },
          Sentence: { value: 'sidebar previous line' },
          SentenceAudio: { value: '' },
          Picture: { value: '' },
          MiscInfo: { value: '' },
        },
      },
    ] satisfies NoteUpdateWorkflowNoteInfo[];
  harness.deps.getConfig = () => ({
    fields: {
      sentence: 'Sentence',
      audio: 'SentenceAudio',
      image: 'Picture',
      miscInfo: 'MiscInfo',
    },
    media: {
      generateAudio: true,
      generateImage: true,
      imageType: 'avif',
    },
    behavior: {},
  });
  harness.deps.getCurrentSubtitleText = () => 'current primary line';
  harness.deps.getCurrentSubtitleStart = () => 20;
  harness.deps.generateAudio = async (context?: SubtitleMiningContext) => {
    audioContext = context ?? null;
    return Buffer.from('audio');
  };
  harness.deps.generateImage = async (_leadInSeconds?: number, context?: SubtitleMiningContext) => {
    imageContext = context ?? null;
    return Buffer.from('image');
  };
  harness.deps.formatMiscInfoPattern = (_fallbackFilename, startTimeSeconds) => {
    miscInfoStartTime = startTimeSeconds;
    return `start:${startTimeSeconds}`;
  };
  (
    harness.deps as NoteUpdateWorkflowDeps & {
      consumeSubtitleMiningContext: () => typeof sidebarContext | null;
    }
  ).consumeSubtitleMiningContext = () => sidebarContext;

  await harness.workflow.execute(42);

  assert.equal(harness.updates.length, 1);
  assert.equal(harness.updates[0]?.fields.Sentence, 'sidebar previous line');
  assert.deepEqual(audioContext, sidebarContext);
  assert.deepEqual(imageContext, sidebarContext);
  assert.equal(miscInfoStartTime, 10);
});

test('NoteUpdateWorkflow snapshots one media range for audio and image without a mining context', async () => {
  const harness = createWorkflowHarness();
  const capturedContext: SubtitleMiningContext = {
    source: 'overlay',
    text: 'subtitle-text',
    startTime: 31.5,
    endTime: 34.25,
  };
  let captureCalls = 0;
  let audioContext: SubtitleMiningContext | null = null;
  let imageContext: SubtitleMiningContext | null = null;
  let miscInfoStartTime: number | undefined;

  harness.deps.client.notesInfo = async () =>
    [
      {
        noteId: 42,
        fields: {
          Expression: { value: 'taberu' },
          Sentence: { value: '' },
          SentenceAudio: { value: '' },
          Picture: { value: '' },
          MiscInfo: { value: '' },
        },
      },
    ] satisfies NoteUpdateWorkflowNoteInfo[];
  harness.deps.getConfig = () => ({
    fields: {
      sentence: 'Sentence',
      audio: 'SentenceAudio',
      image: 'Picture',
      miscInfo: 'MiscInfo',
    },
    media: {
      generateAudio: true,
      generateImage: true,
      imageType: 'avif',
    },
    behavior: {},
  });
  const readNotes = harness.deps.client.notesInfo;
  harness.deps.client.notesInfo = async (ids) => {
    assert.equal(captureCalls, 1, 'capture live timings before requesting note details');
    return readNotes(ids);
  };
  harness.deps.captureSubtitleMediaContext = () => {
    captureCalls += 1;
    return capturedContext;
  };
  harness.deps.generateAudio = async (context?: SubtitleMiningContext) => {
    audioContext = context ?? null;
    return Buffer.from('audio');
  };
  harness.deps.generateImage = async (_leadInSeconds?: number, context?: SubtitleMiningContext) => {
    imageContext = context ?? null;
    return Buffer.from('image');
  };
  harness.deps.formatMiscInfoPattern = (_fallbackFilename, startTimeSeconds) => {
    miscInfoStartTime = startTimeSeconds;
    return `start:${startTimeSeconds}`;
  };

  await harness.workflow.execute(42);

  assert.equal(captureCalls, 1);
  assert.deepEqual(audioContext, capturedContext);
  assert.deepEqual(imageContext, capturedContext);
  assert.equal(miscInfoStartTime, 31.5);
});

test('NoteUpdateWorkflow queues media updates when YouTube cache is pending', async () => {
  const harness = createWorkflowHarness();
  const queuedUpdates: Array<{
    noteId: number;
    noteInfo: NoteUpdateWorkflowNoteInfo;
    context?: SubtitleMiningContext;
    label: string | number;
  }> = [];
  const mediaCalls: string[] = [];

  harness.deps.client.notesInfo = async () =>
    [
      {
        noteId: 42,
        fields: {
          Expression: { value: 'taberu' },
          Sentence: { value: '' },
          SentenceAudio: { value: '' },
          Picture: { value: '' },
        },
      },
    ] satisfies NoteUpdateWorkflowNoteInfo[];
  harness.deps.getConfig = () => ({
    fields: {
      sentence: 'Sentence',
      image: 'Picture',
    },
    media: {
      generateAudio: true,
      generateImage: true,
    },
    behavior: {},
  });
  harness.deps.generateAudio = async () => {
    mediaCalls.push('audio');
    return Buffer.from('audio');
  };
  harness.deps.generateImage = async () => {
    mediaCalls.push('image');
    return Buffer.from('image');
  };
  harness.deps.queuePendingYoutubeMediaUpdate = async (job) => {
    queuedUpdates.push(job);
    return true;
  };

  await harness.workflow.execute(42);

  assert.deepEqual(mediaCalls, []);
  assert.equal(queuedUpdates.length, 1);
  assert.equal(queuedUpdates[0]?.noteId, 42);
  assert.equal(queuedUpdates[0]?.label, 'taberu');
  assert.equal(queuedUpdates[0]?.context, undefined);
  assert.deepEqual(
    harness.notifications.map(({ notice }) => notice),
    [{ status: 'queued' }],
  );
  assert.deepEqual(harness.updates, [{ noteId: 42, fields: { Sentence: 'subtitle-text' } }]);
});

test('NoteUpdateWorkflow deletes an existing word card when timing review discards it', async () => {
  const harness = createWorkflowHarness();
  const deletedNoteIds: number[][] = [];
  const removedKnownWordNoteIds: number[] = [];
  let appendedKnownWords = false;
  harness.deps.captureSubtitleMediaContext = () => ({
    source: 'overlay',
    text: 'subtitle-text',
    startTime: 4,
    endTime: 6,
  });
  harness.deps.client.deleteNotes = async (noteIds) => {
    deletedNoteIds.push(noteIds);
  };
  harness.deps.appendKnownWordsFromNoteInfo = () => {
    appendedKnownWords = true;
  };
  harness.deps.removeKnownWordNote = (noteId) => {
    removedKnownWordNoteIds.push(noteId);
  };
  harness.deps.reviewMediaTiming = async () => ({ action: 'discard' });

  await harness.workflow.execute(42);

  assert.deepEqual(deletedNoteIds, [[42]]);
  assert.deepEqual(removedKnownWordNoteIds, [42]);
  assert.equal(appendedKnownWords, false);
  assert.deepEqual(harness.updates, []);
  assert.deepEqual(harness.notifications, []);
});

test('NoteUpdateWorkflow keeps the word card but skips media after timing review', async () => {
  const harness = createWorkflowHarness();
  const mediaCalls: string[] = [];
  const deletedNoteIds: number[][] = [];
  const queuedUpdates: unknown[] = [];
  harness.deps.captureSubtitleMediaContext = () => ({
    source: 'overlay',
    text: 'subtitle-text',
    startTime: 4,
    endTime: 6,
  });
  harness.deps.getConfig = () => ({
    fields: { sentence: 'Sentence', image: 'Picture' },
    media: { generateAudio: true, generateImage: true },
    behavior: {},
  });
  harness.deps.reviewMediaTiming = async () => ({ action: 'skip-media' });
  harness.deps.generateAudio = async () => {
    mediaCalls.push('audio');
    return Buffer.from('audio');
  };
  harness.deps.generateImage = async () => {
    mediaCalls.push('image');
    return Buffer.from('image');
  };
  harness.deps.queuePendingYoutubeMediaUpdate = async (update) => {
    queuedUpdates.push(update);
    return true;
  };
  harness.deps.client.deleteNotes = async (noteIds) => {
    deletedNoteIds.push(noteIds);
  };

  await harness.workflow.execute(42);

  assert.deepEqual(mediaCalls, []);
  assert.deepEqual(queuedUpdates, []);
  assert.deepEqual(deletedNoteIds, []);
  assert.deepEqual(harness.updates, [{ noteId: 42, fields: { Sentence: 'subtitle-text' } }]);
  assert.deepEqual(harness.notifications, [{ noteId: 42, label: 'taberu', notice: undefined }]);
});

test('NoteUpdateWorkflow uses the combined review sentence for the card and media range', async () => {
  const harness = createWorkflowHarness();
  const audioContexts: Array<SubtitleMiningContext | undefined> = [];
  harness.deps.client.notesInfo = async () => [
    {
      noteId: 42,
      fields: { Sentence: { value: '' }, SentenceAudio: { value: '' } },
    },
  ];
  harness.deps.captureSubtitleMediaContext = () => ({
    source: 'overlay',
    text: 'current-line',
    startTime: 4,
    endTime: 6,
  });
  harness.deps.getConfig = () => ({
    fields: { sentence: 'Sentence' },
    media: { generateAudio: true, generateImage: false },
    behavior: {},
  });
  harness.deps.reviewMediaTiming = async () => ({
    action: 'confirm',
    startTime: 2,
    endTime: 7,
    text: 'previous-line current-line next-line',
    screenshotTime: 8,
  });
  harness.deps.generateAudio = async (context) => {
    audioContexts.push(context);
    return null;
  };

  await harness.workflow.execute(42);

  assert.deepEqual(harness.updates, [
    { noteId: 42, fields: { Sentence: 'previous-line current-line next-line' } },
  ]);
  assert.equal(audioContexts.length, 1);
  assert.equal(audioContexts[0]?.text, 'previous-line current-line next-line');
  assert.equal(audioContexts[0]?.startTime, 2);
  assert.equal(audioContexts[0]?.endTime, 7);
  assert.equal(audioContexts[0]?.mediaPaddingSeconds, 0);
  assert.equal(audioContexts[0]?.screenshotTime, 8);
});

test('NoteUpdateWorkflow keeps cache unchanged and reports when deletion fails', async () => {
  const harness = createWorkflowHarness();
  const statusMessages: string[] = [];
  let removedKnownWord = false;
  harness.deps.captureSubtitleMediaContext = () => ({
    source: 'overlay',
    text: 'subtitle-text',
    startTime: 4,
    endTime: 6,
  });
  harness.deps.client.deleteNotes = async () => {
    throw new Error('delete failed');
  };
  harness.deps.removeKnownWordNote = () => {
    removedKnownWord = true;
  };
  harness.deps.showOsdNotification = (message) => {
    statusMessages.push(message);
  };
  harness.deps.reviewMediaTiming = async () => ({ action: 'discard' });

  await harness.workflow.execute(42);

  assert.equal(removedKnownWord, false);
  assert.deepEqual(statusMessages, ['Card deletion failed: delete failed']);
  assert.ok(harness.warnings.length === 0);
});

for (const outcome of ['success', 'unavailable', 'throws'] as const) {
  test(`NoteUpdateWorkflow regenerates expanded furigana (${outcome})`, async () => {
    const harness = createWorkflowHarness();
    harness.deps.client.notesInfo = async () => [
      {
        noteId: 42,
        fields: {
          Expression: { value: '猫' },
          Sentence: { value: '<b>猫</b>を見た。' },
          SentenceFurigana: { value: ' 猫[ねこ]を 見[み]た。' },
        },
      },
    ];
    harness.deps.captureSubtitleMediaContext = () => ({
      source: 'overlay',
      text: '猫を見た。',
      startTime: 4,
      endTime: 6,
    });
    harness.deps.reviewMediaTiming = async () => ({
      action: 'confirm',
      text: '猫を見た。犬もいた。',
      startTime: 2,
      endTime: 8,
    });
    harness.deps.generateSentenceFurigana = async (text, fields) => {
      assert.equal(text, '猫を見た。犬もいた。');
      assert.equal(fields.expression, '猫');
      if (outcome === 'throws') throw new Error('parser unavailable');
      return outcome === 'success' ? '<b> 猫[ねこ]</b>を 見[み]た。 犬[いぬ]もいた。' : null;
    };
    await harness.workflow.execute(42);
    assert.equal(harness.updates[0]?.fields.Sentence, '猫を見た。犬もいた。');
    assert.equal(
      harness.updates[0]?.fields.SentenceFurigana,
      outcome === 'success' ? '<b> 猫[ねこ]</b>を 見[み]た。 犬[いぬ]もいた。' : '',
    );
  });
}

test('NoteUpdateWorkflow preserves native furigana formatting when sentence context is unchanged', async () => {
  const harness = createWorkflowHarness();
  harness.deps.client.notesInfo = async () => [
    {
      noteId: 42,
      fields: {
        Expression: { value: '猫' },
        Sentence: { value: '<b>猫</b>を見た。' },
        SentenceFurigana: { value: '<ruby>猫<rt>ねこ</rt></ruby>を見た。' },
      },
    },
  ];
  harness.deps.getCurrentSubtitleText = () => '猫を見た。';
  harness.deps.generateSentenceFurigana = async () => {
    assert.fail('unchanged sentence must keep native formatting');
  };
  await harness.workflow.execute(42);
  assert.equal(harness.updates[0]?.fields.SentenceFurigana, undefined);
});

test('NoteUpdateWorkflow leaves cards outside the configured deck alone', async () => {
  const { deps, workflow, updates, notifications } = createWorkflowHarness();
  const statuses: string[] = [];
  deps.isNoteInConfiguredDeck = async (noteId) => noteId !== 42;
  deps.showOsdNotification = (message) => {
    statuses.push(message);
  };
  deps.reviewMediaTiming = async () => assert.fail('Must not review a card it will not update');
  deps.findDuplicateNote = async () => assert.fail('Must not look for duplicates');

  await workflow.execute(42);

  assert.deepEqual(updates, []);
  assert.deepEqual(notifications, []);
  assert.deepEqual(statuses, ['Card not updated: it is outside the configured Anki deck']);
});

for (const action of ['use-original', 'discard'] as const) {
  test(`NoteUpdateWorkflow only adds media to an overwritten note (review: ${action})`, async () => {
    const { deps, workflow, updates } = createWorkflowHarness();
    let reviewedExistingCard: boolean | undefined;
    // Recorded rather than thrown: the workflow catches errors from both calls.
    const forbiddenCalls: string[] = [];
    deps.client.notesInfo = async () => [
      {
        noteId: 42,
        fields: {
          Expression: { value: '猫' },
          Sentence: { value: '猫がいる。' },
          SentenceFurigana: { value: '猫[ねこ]がいる。' },
          SentenceAudio: { value: '' },
          Picture: { value: '' },
          MiscInfo: { value: 'before' },
          IsWordAndSentenceCard: { value: '' },
          IsClickCard: { value: 'x' },
        },
      },
    ];
    deps.client.deleteNotes = async () => {
      forbiddenCalls.push('deleteNotes');
    };
    deps.getConfig = () => ({
      fields: {
        sentence: 'Sentence',
        audio: 'SentenceAudio',
        image: 'Picture',
        miscInfo: 'MiscInfo',
      },
    });
    deps.getEffectiveSentenceCardConfig = () => ({
      sentenceField: 'Sentence',
      lapisEnabled: false,
      kikuEnabled: true,
      fieldGroupingMode: 'auto',
    });
    deps.findDuplicateNote = async () => {
      forbiddenCalls.push('findDuplicateNote');
      return null;
    };
    deps.captureSubtitleMediaContext = () => ({
      source: 'overlay',
      text: '別の字幕',
      startTime: 4,
      endTime: 6,
    });
    deps.reviewMediaTiming = async (request) => {
      reviewedExistingCard = request.existingCard;
      return { action };
    };
    deps.generateAudio = async () => Buffer.from('audio');
    deps.generateImage = async () => Buffer.from('image');
    deps.formatMiscInfoPattern = () => 'Show 01';

    await workflow.execute(42, { mediaOnly: true });

    assert.equal(reviewedExistingCard, true);
    assert.deepEqual(forbiddenCalls, []);
    assert.deepEqual(
      updates,
      action === 'discard'
        ? []
        : [
            {
              noteId: 42,
              fields: {
                SentenceAudio: '[sound:audio_1.mp3]',
                Picture: '<img src="image_1.jpg">',
                MiscInfo: 'Show 01',
              },
            },
          ],
    );
  });
}
