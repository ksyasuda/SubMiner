import assert from 'node:assert/strict';
import test from 'node:test';
import type { Episode, EpisodeProgress, Show } from '../../home/types';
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
function history(...entries: [string, EpisodeProgress][]) {
  const playback: Playback[] = entries.map(([path]) => ({
    key: show.key,
    path,
    session: path,
    started: 0,
  }));
  return { playback, progress: new Map(entries) };
}

test('next up skips credits and watched episodes and keeps existing progress across seasons', () => {
  const items = playbackTargets(
    shows,
    history(
      ['credits', { start: 10, duration: 1200 }],
      ['pilot', 'completed'],
      ['second', 'completed'],
      ['finale', { start: 123, duration: 1200 }],
    ),
  );
  assert.deepEqual(
    items.map(({ path, start }) => [path, start]),
    [['finale', 123]],
  );
});

test('finishing a show hides older partial episodes without queuing extras', () => {
  const finished = history(['finale', 'completed'], ['pilot', { start: 50, duration: 1200 }]);
  assert.deepEqual(playbackTargets(shows, finished), []);
});
