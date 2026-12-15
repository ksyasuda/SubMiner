import assert from 'node:assert/strict';
import test from 'node:test';

import type { CardUpdateNotice } from './ui-feedback';
import type { AnkiConnectConfig } from '../types/anki';
import {
  PendingYoutubeMediaQueue,
  type PendingYoutubeMediaQueueDeps,
} from './pending-youtube-media-queue';

function createDeps(
  overrides: Partial<PendingYoutubeMediaQueueDeps> = {},
): PendingYoutubeMediaQueueDeps {
  const warnings: unknown[][] = [];
  const deps: PendingYoutubeMediaQueueDeps & { warnings: unknown[][] } = {
    client: {
      notesInfo: async () => [],
      updateNoteFields: async () => {},
      storeMediaFile: async () => {},
    },
    mediaGenerator: {
      generateAudio: async () => Buffer.from('audio'),
      generateScreenshot: async () => Buffer.from('image'),
      generateAnimatedImage: async () => Buffer.from('image'),
    },
    getConfig: () =>
      ({
        media: { generateAudio: true, generateImage: true },
        fields: {},
      }) as AnkiConnectConfig,
    getCurrentVideoPath: () => 'https://www.youtube.com/watch?v=abc123',
    getCachedMediaPath: async () => null,
    shouldRequireRemoteMediaCache: () => true,
    getSubtitleMediaRange: () => ({ startTime: 1, endTime: 2 }),
    resolveConfiguredFieldName: (note, ...names) =>
      names.find((name) => name && name in note.fields) ?? null,
    mergeFieldValue: (_existing, newValue) => newValue,
    getAnimatedImageLeadInSeconds: async () => 0,
    getMpvVolumeScale: async () => 1,
    generateAudioFilename: () => 'audio.mp3',
    generateImageFilename: () => 'image.webp',
    formatMiscInfoPatternForMediaPath: () => '',
    showStatusNotification: () => {},
    showNotification: async () => {},
    logInfo: () => {},
    logWarn: (...args) => {
      warnings.push(args);
    },
    logError: () => {},
    warnings,
    ...overrides,
  };
  return deps;
}

test('queued media keeps a chosen screenshot separate from the reviewed audio range', async () => {
  const screenshots: number[] = [];
  const audioRanges: number[][] = [];
  const deps = createDeps();
  deps.client.notesInfo = async () => [
    {
      noteId: 42,
      fields: { SentenceAudio: { value: '' }, Picture: { value: '' } },
    },
  ];
  deps.mediaGenerator.generateScreenshot = async (_media, time) => {
    screenshots.push(time);
    return Buffer.from('image');
  };
  deps.mediaGenerator.generateAudio = async (_media, start, end, padding) => {
    audioRanges.push([start, end, padding ?? -1]);
    return Buffer.from('audio');
  };
  const queue = new PendingYoutubeMediaQueue(deps);
  assert.equal(
    await queue.queueFromNote({
      noteId: 42,
      noteInfo: { noteId: 42, fields: {} },
      label: 'test',
      context: {
        source: 'overlay',
        text: '字幕',
        startTime: 1,
        endTime: 2,
        mediaPaddingSeconds: 0,
        screenshotTime: 3.125,
      },
    }),
    true,
  );
  await queue.handleReady('https://youtu.be/abc123', '/cache/video.mkv');
  assert.deepEqual(screenshots, [3.125]);
  assert.deepEqual(audioRanges, [[1, 2, 0]]);
});

test('PendingYoutubeMediaQueue treats cache lookup failures as an immediate generation fallback', async () => {
  const deps = createDeps({
    getCachedMediaPath: async () => {
      throw new Error('cache unavailable');
    },
  });
  const queue = new PendingYoutubeMediaQueue(deps);

  const queued = await queue.queueFromNote({
    noteId: 42,
    noteInfo: { noteId: 42, fields: {} },
    label: 'demo',
  });

  assert.equal(queued, false);
  assert.deepEqual((deps as typeof deps & { warnings: unknown[][] }).warnings, [
    [
      'Failed to read YouTube cache state; falling back to immediate media generation:',
      'cache unavailable',
    ],
  ]);
});

test('PendingYoutubeMediaQueue drains matching queued jobs when the cache download fails', async () => {
  const statusMessages: string[] = [];
  const notifications: Array<{
    noteId: number;
    label: string | number;
    notice?: CardUpdateNotice;
  }> = [];
  const updatedNotes: number[] = [];
  const deps = createDeps({
    client: {
      notesInfo: async (noteIds) =>
        noteIds.map((noteId) => ({
          noteId,
          fields: {
            SentenceAudio: { value: '' },
            Picture: { value: '' },
          },
        })),
      updateNoteFields: async (noteId) => {
        updatedNotes.push(noteId);
      },
      storeMediaFile: async () => {},
    },
    showStatusNotification: (message) => {
      statusMessages.push(message);
    },
    showNotification: async (noteId, label, notice) => {
      notifications.push({ noteId, label, notice });
    },
  });
  const queue = new PendingYoutubeMediaQueue(deps);

  queue.enqueue({
    sourceUrl: 'https://www.youtube.com/watch?v=abc123',
    noteId: 42,
    startTime: 1,
    endTime: 2,
    label: 'queued',
    generateAudio: true,
    generateImage: true,
  });

  await queue.handleFailed('https://youtu.be/abc123');
  await queue.handleReady('https://youtu.be/abc123', '/tmp/media.mkv');

  assert.deepEqual(updatedNotes, []);
  assert.deepEqual(notifications, [
    { noteId: 42, label: 'queued', notice: { status: 'failed', detail: 'media cache failed' } },
  ]);
  assert.equal(
    statusMessages.includes('YouTube media cache failed. Media was not added to 1 queued card.'),
    true,
  );
});

test('PendingYoutubeMediaQueue defaults missing media flags to enabled when queuing from notes', async () => {
  const updatedNotes: Array<{ noteId: number; fields: Record<string, string> }> = [];
  const storedMedia: string[] = [];
  const deps = createDeps({
    client: {
      notesInfo: async (noteIds) =>
        noteIds.map((noteId) => ({
          noteId,
          fields: {
            ExpressionAudio: { value: '' },
            Picture: { value: '' },
          },
        })),
      updateNoteFields: async (noteId, fields) => {
        updatedNotes.push({ noteId, fields });
      },
      storeMediaFile: async (filename) => {
        storedMedia.push(filename);
      },
    },
    getConfig: () =>
      ({ media: {}, fields: { audio: 'ExpressionAudio', image: 'Picture' } }) as AnkiConnectConfig,
  });
  const queue = new PendingYoutubeMediaQueue(deps);

  const queued = await queue.queueFromNote({
    noteId: 42,
    noteInfo: { noteId: 42, fields: { ExpressionAudio: { value: '' } } },
    label: 'demo',
  });
  await queue.handleReady('https://youtu.be/abc123', '/tmp/media.mkv');

  assert.equal(queued, true);
  assert.equal(updatedNotes.length, 1);
  assert.equal(storedMedia.length, 2);
  assert.match(updatedNotes[0]?.fields.ExpressionAudio ?? '', /^\[sound:audio\.mp3\]$/);
  assert.equal('SentenceAudio' in (updatedNotes[0]?.fields ?? {}), false);
  assert.match(updatedNotes[0]?.fields.Picture ?? '', /^<img src="image\.webp">$/);
});

test('queued media rechecks destinations on the refreshed note before generation', async () => {
  const notices: Array<CardUpdateNotice | undefined> = [];
  const calls: string[] = [];
  const deps = createDeps({
    showNotification: async (_id, _label, notice) => {
      notices.push(notice);
    },
  });
  deps.client.notesInfo = async () => [{ noteId: 42, fields: { Picture: { value: '' } } }];
  deps.mediaGenerator.generateAudio = async () => {
    calls.push('generate audio');
    return Buffer.from('audio');
  };
  deps.client.storeMediaFile = async (name) => {
    calls.push(name);
  };
  const queue = new PendingYoutubeMediaQueue(deps);
  queue.enqueue({
    sourceUrl: 'https://youtu.be/abc123',
    noteId: 42,
    startTime: 1,
    endTime: 2,
    label: 'test',
    generateAudio: true,
    generateImage: true,
    audioFieldName: 'Clip',
    imageFieldName: 'Picture',
  });

  await queue.handleReady('https://youtu.be/abc123', '/cache/video.mkv');

  assert.deepEqual(calls, ['image.webp']);
  assert.deepEqual(notices, [{ status: 'partial', detail: 'missing audio field "Clip"' }]);
  assert.equal(queue.hasPendingNote(42), false);
});

test('PendingYoutubeMediaQueue only announces a download once per source while jobs collect', () => {
  const statusMessages: string[] = [];
  const deps = createDeps({
    showStatusNotification: (message) => {
      statusMessages.push(message);
    },
  });
  const queue = new PendingYoutubeMediaQueue(deps);

  queue.enqueue({
    sourceUrl: 'https://youtu.be/abc123',
    noteId: 1,
    startTime: 1,
    endTime: 2,
    label: 'first',
    generateAudio: true,
    generateImage: false,
  });
  queue.enqueue({
    sourceUrl: 'https://www.youtube.com/watch?v=abc123',
    noteId: 2,
    startTime: 3,
    endTime: 4,
    label: 'second',
    generateAudio: false,
    generateImage: true,
  });

  assert.equal(statusMessages.length, 1);
});
