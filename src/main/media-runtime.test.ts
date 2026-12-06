import assert from 'node:assert/strict';
import test from 'node:test';

import { createMediaRuntimeService } from './media-runtime';

function createRuntime() {
  let currentPath: string | null = null;
  let currentTitle: string | null = null;
  const runtime = createMediaRuntimeService({
    isRemoteMediaPath: (mediaPath) => /^[a-z]+:\/\//i.test(mediaPath),
    loadSubtitlePosition: () => null,
    getCurrentMediaPath: () => currentPath,
    getPendingSubtitlePosition: () => null,
    getSubtitlePositionsDir: () => '/tmp/subtitle-positions',
    setCurrentMediaPath: (mediaPath) => {
      currentPath = mediaPath;
    },
    clearPendingSubtitlePosition: () => {},
    setSubtitlePosition: () => {},
    broadcastSubtitlePosition: () => {},
    getCurrentMediaTitle: () => currentTitle,
    setCurrentMediaTitle: (title) => {
      currentTitle = title;
    },
  });
  return { runtime, getTitle: () => currentTitle };
}

const STREAM = 'https://stream.example/watch/pokemon?ep=5';

test('a stream keeps a title set before mpv loaded it', () => {
  const { runtime, getTitle } = createRuntime();

  runtime.updateCurrentMediaTitle('Pocket Monsters - Episode 5');
  runtime.updateCurrentMediaPath(STREAM);

  assert.equal(getTitle(), 'Pocket Monsters - Episode 5');
  assert.equal(runtime.resolveMediaPathForJimaku(STREAM), 'Pocket Monsters - Episode 5');
});

test('a stream does not inherit the previous file title', () => {
  const { runtime, getTitle } = createRuntime();

  runtime.updateCurrentMediaPath('/tmp/show-a.mkv');
  runtime.updateCurrentMediaTitle('Show A');
  runtime.updateCurrentMediaPath(STREAM);

  assert.equal(getTitle(), null);
  assert.equal(runtime.resolveMediaPathForJimaku(STREAM), null);
});
