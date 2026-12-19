import assert from 'node:assert/strict';
import test from 'node:test';
import type { Episode, Show } from '../../home/types';
import { playbackTargets, type Playback } from './watching';

const episodes: Episode[] = [
  { path: 'finale', season: 2, episode: 1, category: 'episode' },
  { path: 'credits', season: 1, episode: 2, category: 'credits' },
  { path: 'pilot', season: 1, episode: 1, category: 'episode' },
  { path: 'special', season: 0, episode: 1, category: 'special' },
  { path: 'second', season: 1, episode: 2, category: 'episode' },
];
const show: Show = { key: 'show', title: 'Show', episodes };
const shows = new Map([[show.key, show]]);
function playback(path: string, start = 0): Playback {
  return {
    key: show.key,
    path,
    session: path,
    started: 0,
    watched: start ? 0 : 1,
    start,
    duration: 1200,
  };
}

test('next up skips credits and watched episodes and keeps existing progress across seasons', () => {
  const items = playbackTargets(shows, [
    playback('credits', 10),
    playback('pilot'),
    playback('second'),
    playback('finale', 123),
  ]);
  assert.deepEqual(
    items.map(({ path, start }) => [path, start]),
    [['finale', 123]],
  );
});

test('finishing a show hides older partial episodes without queuing extras', () => {
  assert.deepEqual(playbackTargets(shows, [playback('finale'), playback('pilot', 50)]), []);
});
