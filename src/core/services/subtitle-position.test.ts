import assert from 'node:assert/strict';
import fs from 'node:fs';
import os from 'node:os';
import path from 'node:path';
import test, { after } from 'node:test';
import { SecondarySubMode } from '../../types';
import {
  cycleSecondarySubMode,
  loadSubtitlePosition,
  saveSubtitlePosition,
  updateCurrentMediaPath,
} from './subtitle-position';

const tempDirs: string[] = [];

function makeTempDir(): string {
  const dir = fs.mkdtempSync(path.join(os.tmpdir(), 'subminer-subtitle-position-test-'));
  tempDirs.push(dir);
  return dir;
}

after(() => {
  for (const dir of tempDirs.splice(0)) {
    fs.rmSync(dir, { recursive: true, force: true });
  }
});

test('saveSubtitlePosition queues pending position when media path is unavailable', () => {
  const queued: Array<{ yPercent: number }> = [];
  let persisted = false;

  saveSubtitlePosition({
    position: { yPercent: 21 },
    currentMediaPath: null,
    subtitlePositionsDir: makeTempDir(),
    onQueuePending: (position) => {
      queued.push(position);
    },
    onPersisted: () => {
      persisted = true;
    },
  });

  assert.deepEqual(queued, [{ yPercent: 21 }]);
  assert.equal(persisted, false);
});

test('saveSubtitlePosition persists and loadSubtitlePosition restores the stored position', () => {
  const dir = makeTempDir();
  const mediaPath = path.join(dir, 'episode.mkv');
  const position = { yPercent: 37 };
  let persisted = false;

  saveSubtitlePosition({
    position,
    currentMediaPath: mediaPath,
    subtitlePositionsDir: dir,
    onQueuePending: () => {
      throw new Error('unexpected queue');
    },
    onPersisted: () => {
      persisted = true;
    },
  });

  const loaded = loadSubtitlePosition({
    currentMediaPath: mediaPath,
    fallbackPosition: { yPercent: 0 },
    subtitlePositionsDir: dir,
  });

  assert.equal(persisted, true);
  assert.deepEqual(loaded, position);
  assert.equal(
    fs.readdirSync(dir).some((entry) => entry.endsWith('.json')),
    true,
  );
});

test('updateCurrentMediaPath persists a queued subtitle position before broadcasting', () => {
  const dir = makeTempDir();
  let currentMediaPath: string | null = null;
  let cleared = false;
  const setPositions: Array<{ yPercent: number } | null> = [];
  const broadcasts: Array<{ yPercent: number } | null> = [];
  const pending = { yPercent: 64 };

  updateCurrentMediaPath({
    mediaPath: path.join(dir, 'video.mkv'),
    currentMediaPath,
    pendingSubtitlePosition: pending,
    subtitlePositionsDir: dir,
    loadSubtitlePosition: () =>
      loadSubtitlePosition({
        currentMediaPath,
        fallbackPosition: { yPercent: 0 },
        subtitlePositionsDir: dir,
      }),
    setCurrentMediaPath: (next) => {
      currentMediaPath = next;
    },
    clearPendingSubtitlePosition: () => {
      cleared = true;
    },
    setSubtitlePosition: (position) => {
      setPositions.push(position);
    },
    broadcastSubtitlePosition: (position) => {
      broadcasts.push(position);
    },
  });

  assert.equal(currentMediaPath, path.join(dir, 'video.mkv'));
  assert.equal(cleared, true);
  assert.deepEqual(setPositions, [pending]);
  assert.deepEqual(broadcasts, [pending]);
  assert.deepEqual(
    loadSubtitlePosition({
      currentMediaPath,
      fallbackPosition: { yPercent: 0 },
      subtitlePositionsDir: dir,
    }),
    pending,
  );
});

test('cycleSecondarySubMode cycles, emits broadcast + OSD, and obeys debounce window', () => {
  let mode: SecondarySubMode = 'hover';
  let lastToggleAt = 0;
  const broadcasts: SecondarySubMode[] = [];
  const osd: string[] = [];

  const run = (nowMs: number) =>
    cycleSecondarySubMode({
      getSecondarySubMode: () => mode,
      setSecondarySubMode: (next) => {
        mode = next;
      },
      getLastSecondarySubToggleAtMs: () => lastToggleAt,
      setLastSecondarySubToggleAtMs: (value) => {
        lastToggleAt = value;
      },
      broadcastSecondarySubMode: (next) => {
        broadcasts.push(next);
      },
      showMpvOsd: (text) => {
        osd.push(text);
      },
      now: () => nowMs,
    });

  run(1000);
  assert.equal(mode, 'hidden');
  assert.deepEqual(broadcasts, ['hidden']);
  assert.deepEqual(osd, ['Secondary subtitle: hidden']);
  assert.equal(lastToggleAt, 1000);

  // Within debounce window: no state change or broadcasts
  run(1050);
  assert.equal(mode, 'hidden');
  assert.equal(broadcasts.length, 1);
  assert.equal(osd.length, 1);
});
