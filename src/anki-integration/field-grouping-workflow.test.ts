import test from 'node:test';
import assert from 'node:assert/strict';
import { FieldGroupingWorkflow } from './field-grouping-workflow';
import type { KikuDuplicateCardInfo, KikuFieldGroupingChoice } from '../types/anki';

type NoteInfo = {
  noteId: number;
  fields: Record<string, { value: string }>;
  tags?: string[];
};

type ManualChoice = {
  keepNoteId: number;
  deleteNoteId: number;
  deleteDuplicate: boolean;
  cancelled: boolean;
};

type FieldGroupingCallback = (data: {
  original: KikuDuplicateCardInfo;
  duplicate: KikuDuplicateCardInfo;
}) => Promise<KikuFieldGroupingChoice>;

function createWorkflowHarness() {
  const updates: Array<{ noteId: number; fields: Record<string, string> }> = [];
  const deleted: number[][] = [];
  const addedTags: Array<{ noteIds: number[]; tags: string[] }> = [];
  const statuses: string[] = [];
  const osdMessages: string[] = [];
  const rememberedMerges: Array<{ deletedNoteId: number; keptNoteId: number }> = [];
  const mergeCalls: Array<{
    keepNoteId: number;
    deleteNoteId: number;
    keepNoteInfoNoteId: number;
    deleteNoteInfoNoteId: number;
  }> = [];
  let manualChoice: ManualChoice | null = null;

  const deps = {
    client: {
      notesInfo: async (noteIds: number[]) =>
        noteIds.map(
          (noteId) =>
            ({
              noteId,
              fields: {
                Expression: { value: `word-${noteId}` },
                Sentence: { value: `line-${noteId}` },
              },
            }) satisfies NoteInfo,
        ),
      updateNoteFields: async (noteId: number, fields: Record<string, string>) => {
        updates.push({ noteId, fields });
      },
      addTags: async (noteIds: number[], tags: string[]) => {
        addedTags.push({ noteIds, tags });
      },
      deleteNotes: async (noteIds: number[]) => {
        deleted.push(noteIds);
      },
    },
    getConfig: () => ({
      fields: {
        audio: 'ExpressionAudio',
        image: 'Picture',
      },
      isKiku: {
        deleteDuplicateInAuto: true,
      },
    }),
    getEffectiveSentenceCardConfig: () => ({
      sentenceField: 'Sentence',
      audioField: 'SentenceAudio',
      fieldGroupingDeleteDuplicateInAuto: true,
    }),
    getCurrentSubtitleText: () => 'subtitle-text',
    getFieldGroupingCallback: (): FieldGroupingCallback | null => {
      const choice = manualChoice;
      if (choice === null) return null;
      return async () => choice;
    },
    setFieldGroupingCallback: () => undefined,
    computeFieldGroupingMergedFields: async (
      keepNoteId: number,
      deleteNoteId: number,
      keepNoteInfo: NoteInfo,
      deleteNoteInfo: NoteInfo,
      includeGeneratedMedia: boolean,
    ) => {
      // The preview merge without media only feeds the content check.
      if (includeGeneratedMedia) {
        mergeCalls.push({
          keepNoteId,
          deleteNoteId,
          keepNoteInfoNoteId: keepNoteInfo.noteId,
          deleteNoteInfoNoteId: deleteNoteInfo.noteId,
        });
      }
      return {
        Sentence: 'merged sentence',
      };
    },
    findUnmergedFields: (): string[] => [],
    extractFields: (fields: Record<string, { value: string }>) => {
      const out: Record<string, string> = {};
      for (const [key, value] of Object.entries(fields)) {
        out[key.toLowerCase()] = value.value;
      }
      return out;
    },
    hasFieldValue: (_noteInfo: NoteInfo, _field?: string) => false,
    addConfiguredTagsToNote: async () => undefined,
    removeTrackedNoteId: () => undefined,
    rememberMergedNoteIds: (deletedNoteId: number, keptNoteId: number) => {
      rememberedMerges.push({ deletedNoteId, keptNoteId });
    },
    showStatusNotification: (message: string) => {
      statuses.push(message);
    },
    showNotification: async () => undefined,
    showOsdNotification: (message: string) => {
      osdMessages.push(message);
    },
    logError: () => undefined,
    logInfo: () => undefined,
    truncateSentence: (value: string) => value,
  };

  return {
    workflow: new FieldGroupingWorkflow(deps),
    updates,
    deleted,
    addedTags,
    rememberedMerges,
    statuses,
    osdMessages,
    mergeCalls,
    setManualChoice: (choice: typeof manualChoice) => {
      manualChoice = choice;
    },
    deps,
  };
}

test('FieldGroupingWorkflow auto merge updates keep note and deletes duplicate by default', async () => {
  const harness = createWorkflowHarness();

  await harness.workflow.handleAuto(1, 2, {
    noteId: 2,
    fields: {
      Expression: { value: 'word-2' },
      Sentence: { value: 'line-2' },
    },
  });

  assert.equal(harness.updates.length, 1);
  assert.equal(harness.updates[0]?.noteId, 1);
  assert.deepEqual(harness.deleted, [[2]]);
  assert.deepEqual(harness.rememberedMerges, [{ deletedNoteId: 2, keptNoteId: 1 }]);
  assert.equal(harness.statuses.length, 1);
});

test('FieldGroupingWorkflow merges source tags into target and filters special source tags', async () => {
  const harness = createWorkflowHarness();
  harness.deps.client.notesInfo = async (noteIds: number[]) =>
    noteIds.map((noteId) => ({
      noteId,
      fields: {
        Expression: { value: `word-${noteId}` },
        Sentence: { value: `line-${noteId}` },
      },
      tags:
        noteId === 1 ? ['kinkoi', 'marked'] : ['SubMiner', 'marked', 'leech', 'potential_leech'],
    }));

  await harness.workflow.handleAuto(1, 2, {
    noteId: 2,
    fields: {
      Expression: { value: 'word-2' },
      Sentence: { value: 'line-2' },
    },
    tags: ['SubMiner', 'marked', 'leech', 'potential_leech'],
  });

  assert.deepEqual(harness.addedTags, [{ noteIds: [1], tags: ['SubMiner'] }]);
});

test('FieldGroupingWorkflow manual mode returns false when callback unavailable', async () => {
  const harness = createWorkflowHarness();

  const handled = await harness.workflow.handleManual(1, 2, {
    noteId: 2,
    fields: {
      Expression: { value: 'word-2' },
      Sentence: { value: 'line-2' },
    },
  });

  assert.equal(handled, false);
  assert.equal(harness.updates.length, 0);
});

test('FieldGroupingWorkflow manual cancel notifies exactly once', async () => {
  const harness = createWorkflowHarness();
  harness.setManualChoice({
    keepNoteId: 0,
    deleteNoteId: 0,
    deleteDuplicate: true,
    cancelled: true,
  });

  const handled = await harness.workflow.handleManual(1, 2, {
    noteId: 2,
    fields: {
      Expression: { value: 'word-2' },
      Sentence: { value: 'line-2' },
    },
  });

  assert.equal(handled, false);
  assert.deepEqual(harness.osdMessages, ['Field grouping cancelled']);
  assert.equal(harness.updates.length, 0);
});

test('FieldGroupingWorkflow manual mode notifies when the original card cannot be loaded', async () => {
  const harness = createWorkflowHarness();
  harness.setManualChoice({
    keepNoteId: 1,
    deleteNoteId: 2,
    deleteDuplicate: true,
    cancelled: false,
  });
  harness.deps.client.notesInfo = async () => [];

  const handled = await harness.workflow.handleManual(1, 2, {
    noteId: 2,
    fields: {
      Expression: { value: 'word-2' },
      Sentence: { value: 'line-2' },
    },
  });

  assert.equal(handled, false);
  assert.deepEqual(harness.osdMessages, ['Field grouping failed: original card not found']);
});

test('FieldGroupingWorkflow manual keep-new uses new note as merge target and old note as source', async () => {
  const harness = createWorkflowHarness();
  harness.setManualChoice({
    keepNoteId: 2,
    deleteNoteId: 1,
    deleteDuplicate: false,
    cancelled: false,
  });

  const handled = await harness.workflow.handleManual(1, 2, {
    noteId: 2,
    fields: {
      Expression: { value: 'word-2' },
      Sentence: { value: 'line-2' },
    },
  });

  assert.equal(handled, true);
  assert.deepEqual(harness.mergeCalls, [
    {
      keepNoteId: 2,
      deleteNoteId: 1,
      keepNoteInfoNoteId: 2,
      deleteNoteInfoNoteId: 1,
    },
  ]);
});

test('FieldGroupingWorkflow changes nothing when deleting would lose content', async () => {
  const harness = createWorkflowHarness();
  harness.deps.findUnmergedFields = () => ['SentenceAudio', 'Picture'];
  harness.deps.client.notesInfo = async (noteIds: number[]) =>
    noteIds.map((noteId) => ({
      noteId,
      fields: { Expression: { value: 'word-2' }, Sentence: { value: `line-${noteId}` } },
      tags: [`tag-${noteId}`],
    }));
  const newNote = { noteId: 2, fields: { Expression: { value: 'word-2' } } };

  await harness.workflow.handleAuto(1, 2, newNote);
  harness.setManualChoice({
    keepNoteId: 1,
    deleteNoteId: 2,
    deleteDuplicate: true,
    cancelled: false,
  });
  await harness.workflow.handleManual(1, 2, newNote);

  assert.deepEqual(harness.mergeCalls, [], 'no media is generated for a blocked merge');
  assert.deepEqual(harness.deleted, []);
  assert.deepEqual(harness.updates, []);
  assert.deepEqual(harness.addedTags, []);
  assert.deepEqual(harness.rememberedMerges, []);
  assert.equal(harness.statuses.length, 2);
  for (const status of harness.statuses) {
    assert.match(status, /^Kept both cards for word-2: .*SentenceAudio, Picture$/);
  }
});

test('FieldGroupingWorkflow still groups what it can when both cards are kept', async () => {
  const harness = createWorkflowHarness();
  harness.deps.findUnmergedFields = () => ['Picture'];
  harness.setManualChoice({
    keepNoteId: 1,
    deleteNoteId: 2,
    deleteDuplicate: false,
    cancelled: false,
  });

  await harness.workflow.handleManual(1, 2, { noteId: 2, fields: {} });

  assert.deepEqual(harness.deleted, []);
  assert.deepEqual(harness.updates, [{ noteId: 1, fields: { Sentence: 'merged sentence' } }]);
});
