import assert from 'node:assert/strict';
import test from 'node:test';
import { mkdtempSync, mkdirSync, rmSync, writeFileSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import type { Show } from '../../home/types';
import { localEpisodeLabel } from '../../shared/library-media';
import {
  batchClient,
  conflictingTitles,
  fillEpisodeTitles,
  missingSeasons,
  type EpisodeClient,
} from './episode-titles';
import { createLibrary } from './library-test-support';

const result = {
  tmdbType: 'tv' as const,
  tmdbId: 33,
  title: 'Show',
  originalTitle: 'Show',
  year: 2021,
  isAnimation: true,
  originalLanguage: 'ja',
  overview: null,
  posterUrl: null,
};

test('placeholder labels yield to real filename titles or leave the episode untitled', () => {
  const episode = { episode: 2, path: 'Show - S02E02 - 014 - Pilot [1080p].mkv' };
  assert.equal(localEpisodeLabel({ ...episode, label: ' tbd ' }), 'Pilot');
  assert.equal(localEpisodeLabel({ episode: 2, path: 'Show_S02E02 - 014 - Pilot.mkv' }), 'Pilot');
  assert.equal(localEpisodeLabel({ ...episode, label: 'Episode 2' }), 'Pilot');
  assert.equal(localEpisodeLabel({ ...episode, label: 'Episode 2 Returns' }), 'Episode 2 Returns');
  assert.equal(localEpisodeLabel({ episode: 2, path: '02 - TBA.mkv' }), undefined);
  assert.equal(
    localEpisodeLabel({ episode: 1, path: 'S02E01 - 013 – Valentines Day.mkv' }),
    'Valentines Day',
  );
  assert.equal(
    localEpisodeLabel({ episode: 2, path: 'S02E01 - 013 – Valentines Day.mkv' }),
    undefined,
  );
  assert.equal(localEpisodeLabel({ episode: 1, path: 'S02E01 - 24 Hours.mkv' }), '24 Hours');
});

test('one search per series, one call per incomplete season, and no calls after restart or in local mode', async () => {
  const dir = mkdtempSync(join(tmpdir(), 'episode-cache-'));
  const root = join(dir, 'Videos');
  for (const n of [1, 2, 3]) {
    const folder = join(root, 'Show', 'Season ' + n);
    mkdirSync(folder, { recursive: true });
    writeFileSync(join(folder, 'S0' + n + 'E01-Local.mkv'), '');
    if (n === 1) writeFileSync(join(folder, '02.mkv'), '');
    if (n === 2) writeFileSync(join(folder, 'Show - S02E02 - 014 - TBA [1080p].mkv'), '');
  }
  const calls: string[] = [];
  let show: Show | undefined;
  let done: () => void;
  async function wait(action: () => void) {
    const idle = new Promise<void>((resolve) => {
      done = resolve;
    });
    action();
    await idle;
  }
  const open = () =>
    createLibrary(join(dir, 'test.sqlite'), {
      emit(event) {
        if (event.type === 'shows') show = event.shows[0];
        if (event.type === 'status' && !event.status.scanning && !event.status.pending) done();
      },
      lookup: async () => ({
        providerId: 44,
        name: 'Show',
        year: 2021,
        kind: 'anime',
        format: 'TV',
        description: 'Anime',
        poster: null,
      }),
      tmdb: {
        async search(name) {
          calls.push(name);
          return [result];
        },
        async getSeason(id, season) {
          calls.push(id + '/' + season);
          return new Map([
            [1, 'Ignore'],
            [2, 'Title ' + season],
            [3, 'Not indexed'],
          ]);
        },
      },
    });
  let home = open();
  try {
    await wait(() => home.setOnline(false));
    await wait(() => home.add([root]));
    assert.equal(calls.length, 0);
    await wait(() => home.setOnline(true));
    assert.deepEqual(calls.sort(), ['33/1', '33/2', 'Show']);
    assert.deepEqual(show?.episodeTitles?.[1]?.titles, { 2: 'Title 1' });
    home.close();
    home = open();
    await wait(home.scan);
    assert.equal(calls.length, 3);
    assert.deepEqual(show?.episodeTitles?.[2]?.titles, { 2: 'Title 2' });
    assert.equal(show?.details?.providerId, 44);

    writeFileSync(join(root, 'Show', 'Season 1', 'S01E02 - Different title.mkv'), '');
    await wait(() => home.setOnline(false));
    assert.deepEqual(show?.episodeTitles?.[1]?.titles, {});
    assert.deepEqual(show?.episodeTitles?.[2]?.titles, { 2: 'Title 2' });
    assert.equal(calls.length, 3);
  } finally {
    home.close();
    rmSync(dir, { recursive: true, force: true });
  }
});

test('a failed season does not block later seasons and retries without a rescan', async () => {
  const dir = mkdtempSync(join(tmpdir(), 'episode-retry-'));
  const root = join(dir, 'Videos');
  for (const n of [1, 2]) {
    const folder = join(root, 'Show', 'Season ' + n);
    mkdirSync(folder, { recursive: true });
    writeFileSync(join(folder, '01.mkv'), '');
  }
  const now = Date.now;
  const calls: number[] = [];
  let show: Show | undefined;
  let done: () => void;
  const idle = () =>
    new Promise<void>((resolve, reject) => {
      const timeout = setTimeout(() => reject(new Error('Episode lookups did not finish')), 4000);
      done = () => {
        clearTimeout(timeout);
        resolve();
      };
    });
  const home = createLibrary(join(dir, 'test.sqlite'), {
    emit(event) {
      if (event.type === 'shows') show = event.shows[0];
      if (event.type === 'status' && !event.status.scanning && !event.status.pending) done();
    },
    lookup: async () => null,
    tmdb: {
      search: async () => [result],
      getSeason: async (_, season) => {
        calls.push(season);
        if (calls.length === 1) throw new Error('temporary TMDB failure');
        return new Map([[1, 'Pilot']]);
      },
    },
  });
  try {
    const initial = idle();
    home.add([root]);
    await initial;
    assert.deepEqual([...calls].sort(), [1, 2]);
    const failed = calls[0]!;
    assert.equal(show?.episodeTitles?.[calls[1]!]?.titles[1], 'Pilot');
    const retry = show!.episodeTitles![failed]!.retryAt;
    assert.ok(retry > now());
    Date.now = () => retry + 1;
    await idle();
    assert.equal(calls.length, 3);
    assert.equal(calls[2], failed);
    assert.equal(show?.episodeTitles?.[failed]?.titles[1], 'Pilot');
  } finally {
    Date.now = now;
    home.close();
    rmSync(dir, { recursive: true, force: true });
  }
});

test('season-only library uses series identity for titles and preserves manual choices on rename', async () => {
  const dir = mkdtempSync(join(tmpdir(), 'episode-links-'));
  const root = join(dir, 'Videos');
  const folder = join(root, 'Show', 'Season 2');
  mkdirSync(folder, { recursive: true });
  writeFileSync(join(folder, '01.mkv'), '');
  writeFileSync(join(root, 'Show', 'season02-poster.jpg'), Buffer.from([255, 216, 255, 2]));
  const calls: string[] = [];
  let show: Show | undefined;
  let done: () => void;
  async function wait(action: () => void) {
    const idle = new Promise<void>((resolve) => {
      done = resolve;
    });
    action();
    await idle;
    assert.ok(show);
    return show;
  }
  let finishEarlier!: () => void;
  const poster = 'https://s4.anilist.co/season2.jpg';
  const home = createLibrary(join(dir, 'db.sqlite'), {
    emit(event) {
      if (event.type === 'shows' && event.shows.length) show = event.shows[0];
      if (event.type === 'status' && !event.status.scanning && !event.status.pending) done();
    },
    lookup: async () => {
      calls.push('lookup');
      return {
        providerId: 1,
        kind: 'anime',
        format: 'TV',
        name: 'Show',
        year: 2021,
        poster: null,
        description: 'Plot',
      };
    },
    download: async (url) => {
      calls.push(url);
      return Buffer.from([255, 216, 255, 3]);
    },
    tmdb: {
      async search(name) {
        calls.push(name);
        return [result];
      },
      async getSeason(id, season) {
        calls.push(id + '/' + season);
        if (id === 44)
          await new Promise<void>((resolve) => {
            finishEarlier = resolve;
          });
        return new Map([
          [1, 'Pilot'],
          [3, 'Override'],
        ]);
      },
    },
  });
  try {
    home.setOnline(false);
    const first = await wait(() => home.add([root]));
    assert.ok(first.details?.poster);
    assert.equal(home.poster(first.key, 2), 'data:image/jpeg;base64,/9j/Ag==');
    await wait(() =>
      home.assign(
        first.key,
        {
          name: 'Show Season 2',
          year: 2026,
          providerId: 2,
          kind: 'anime',
          format: 'TV',
          poster,
          description: 'Sequel',
        },
        2,
      ),
    );
    assert.deepEqual(calls, [poster]);
    assert.equal(home.poster(first.key, 2), 'data:image/jpeg;base64,/9j/Aw==');
    const linked = await wait(() => home.setOnline(true));
    assert.deepEqual(calls, [poster, 'lookup', 'Show', '33/2']);
    assert.equal(linked.episodeTitles?.[2]?.titles[1], 'Pilot');
    const cancelled = new AbortController();
    const stale = home.linkEpisodes(first.key, 2, 33, 2, 1, cancelled.signal);
    cancelled.abort();
    await assert.rejects(stale, { name: 'AbortError' });
    const earlier = home.linkEpisodes(first.key, 2, 44, 1);
    await home.linkEpisodes(first.key, 2, 33, 1, 3);
    finishEarlier();
    await assert.rejects(earlier, /Library changed/);
    assert.equal(linked.episodeTitles?.[2]?.tmdbId, 33);
    writeFileSync(join(root, 'Show', 'tvshow.nfo'), '<tvshow><title>Renamed</title></tvshow>');
    const renamed = await wait(home.scan);
    assert.equal(renamed.key, 'renamed');
    assert.equal(renamed.seasons?.[2]?.providerId, 2);
    assert.equal(renamed.episodeTitles?.[2]?.titles[1], 'Override');
  } finally {
    home.close();
    rmSync(dir, { recursive: true, force: true });
  }
});

function series(name: string): Show {
  return {
    key: name,
    title: name,
    episodes: [1, 2].map((episode) => ({
      episode,
      season: null,
      category: 'episode',
      path: name + '/' + episode + '.mkv',
    })),
  };
}
async function resolve(show: Show, client: EpisodeClient) {
  await fillEpisodeTitles(client, show, new AbortController().signal, (season, entry) => {
    (show.episodeTitles ??= {})[season] = entry;
  });
  return show.episodeTitles?.[1];
}

test('a missing TMDB season can use consistent absolute numbers confirmed by local titles', async () => {
  const show = series('Show');
  for (const ep of show.episodes) {
    ep.season = 2;
    ep.path =
      ep.episode === 1 ? 'S02E01 - 013 - Valentines Day.mkv' : 'Show_S02E02 - 014 - TBA.mkv';
    ep.label = localEpisodeLabel(ep);
  }
  const client: EpisodeClient = {
    search: async () => [result],
    getSeason: async (_, season) =>
      season === 1
        ? new Map([
            [13, "Valentine's Day"],
            [14, 'Winter'],
          ])
        : null,
  };
  await resolve(show, client);
  const match = show.episodeTitles?.[2];
  assert.equal(match?.season, 1);
  assert.equal(match?.firstEpisode, 13);
  assert.deepEqual(match?.titles, { 2: 'Winter' });

  const copy = { ...show.episodes[0]!, path: 'S02E01 - 013 - TBA.mkv', label: undefined };
  const overlapping: Show = { ...show, episodes: [...show.episodes, copy], episodeTitles: {} };
  await resolve(overlapping, client);
  // Only the first episode has a titled copy to confirm the match.
  assert.deepEqual(overlapping.episodeTitles?.[2]?.titles, { 1: "Valentine's Day" });

  show.episodes.push({ ...show.episodes[1]!, episode: 3, path: 'S02E03 - 016 - TBA.mkv' });
  await resolve(show, client);
  assert.deepEqual(show.episodeTitles?.[2]?.titles, {});
  show.episodes.pop();
  show.episodeTitles = {};
  show.episodes[0]!.label = 'Different title';
  await resolve(show, client);
  assert.deepEqual(show.episodeTitles[2]?.titles, {});
});

test('matching standalone arcs share one Specials lookup, with no guesses across gaps or ambiguous series', async () => {
  let requests = 0;
  const client = batchClient({
    async search() {
      return [result];
    },
    async getSeason(id, n) {
      requests++;
      assert.equal(n, 0);
      return new Map([
        [3, 'Arc: One'],
        [4, 'Arc: Two'],
        [5, 'Other: A (1)'],
        [6, 'Other: A (2)'],
        [7, 'Gap: One'],
        [9, 'Gap: Two'],
      ]);
    },
  });
  assert.deepEqual((await resolve(series('Arc'), client))?.titles, {
    1: 'Arc: One',
    2: 'Arc: Two',
  });
  assert.equal((await resolve(series('Other'), client))?.firstEpisode, 5);
  const gap = series('Gap');
  assert.deepEqual((await resolve(gap, client))?.titles, {});
  assert.equal(missingSeasons(gap).size, 0);
  assert.deepEqual(
    (
      await resolve(series('Show'), {
        ...client,
        search: async () => [result, { ...result, tmdbId: 55 }],
      })
    )?.titles,
    {},
  );
  assert.equal(requests, 1);
});

test('a complete animated arc outranks an unrelated exact live title and handles translated aliases', async () => {
  let requests = 0;
  const client = batchClient({
    async search(name) {
      return [result, { ...result, tmdbId: 44, title: name, isAnimation: false }];
    },
    async getSeason(id, season) {
      if (id === 44 && season === 1)
        return new Map([
          [1, 'Live pilot'],
          [2, 'Live finale'],
        ]);
      assert.deepEqual([id, season], [33, 0]);
      requests++;
      return new Map([
        [5, 'Nekomonogatari Kuro: A separate special'],
        [6, 'Nekomonogatari Kuro: Tsubasa Family (1)'],
        [7, 'Nekomonogatari Kuro: Tsubasa Family (2)'],
        [13, 'Hanamonogatari: Suruga Devil (1)'],
        [14, 'Hanamonogatari: Suruga Devil (2)'],
      ]);
    },
  });
  assert.equal((await resolve(series('Hanamonogatari v2'), client))?.firstEpisode, 13);
  const black = await resolve(series('Nekomonogatari (Black) (v2)'), client);
  assert.equal(black?.firstEpisode, 6);
  assert.equal(black?.titles[2], 'Nekomonogatari Kuro: Tsubasa Family (2)');
  const live = await resolve(series('Nekomonogatari White'), client);
  assert.equal(live?.tmdbId, 44);
  assert.equal(live?.titles[1], 'Live pilot');
  assert.equal(requests, 1);
});

test('a standalone Specials arc cannot override a conflicting release year', async () => {
  const show = series('Arc');
  show.details = {
    name: 'Arc',
    year: 2022,
    kind: 'anime',
    format: 'TV',
    description: null,
    poster: null,
  };
  const entry = await resolve(show, {
    search: async () => [result],
    getSeason: async () =>
      new Map([
        [1, 'Arc: One'],
        [2, 'Arc: Two'],
      ]),
  });
  assert.equal(entry?.tmdbId, null);
});

test('a new conflicting copy invalidates only its automatic cached title', async () => {
  const show = series('Show');
  const cached = await resolve(show, {
    search: async () => [result],
    getSeason: async () =>
      new Map([
        [1, 'Pilot'],
        [2, 'Finale'],
      ]),
  });
  assert.deepEqual(cached?.titles, { 1: 'Pilot', 2: 'Finale' });
  show.episodes.push({ ...show.episodes[0]!, path: 'copy.mkv', label: 'Different title' });
  assert.deepEqual(conflictingTitles(show).get(1)?.titles, { 2: 'Finale' });
  cached!.manual = true;
  assert.equal(conflictingTitles(show).size, 0);
});

test('an automatic season loses incompatible cached titles and can match again', async () => {
  const show = series('Show');
  for (const ep of show.episodes) ep.season = 1;
  let searches = 0;
  const client = {
    search: async () => [{ ...result, tmdbId: ++searches }],
    getSeason: async () =>
      new Map([
        [1, 'Pilot'],
        [2, 'Finale'],
      ]),
  };
  assert.equal((await resolve(show, client))?.tmdbId, 1);
  show.episodes.push({ ...show.episodes[0]!, path: '3.mkv', episode: 3 });
  const rejected = await resolve(show, client);
  assert.deepEqual(rejected?.titles, {});
  assert.equal(rejected?.tmdbId, null);
  assert.ok(rejected.retryAt > Date.now());
  rejected.retryAt = 0;
  show.episodes.pop();
  assert.equal((await resolve(show, client))?.tmdbId, 2);
});

test('an extra episode permits only titles confirmed by local copies, unless manually linked', async () => {
  const show = series('Show');
  show.episodes = [1, 2, 3, 4].map((episode) => ({
    path: episode + '.mkv',
    category: 'episode',
    season: 1,
    episode,
  }));
  show.episodes.push(
    { ...show.episodes[0]!, path: 'a.mkv', label: 'The Start!' },
    { ...show.episodes[1]!, path: 'b.mkv', label: 'Conflicting title' },
  );
  const client = {
    search: async () => [result],
    getSeason: async () =>
      new Map([
        [1, 'The Start'],
        [2, 'Another'],
        [3, 'Unconfirmed'],
      ]),
  };
  const match = await resolve(show, client);
  assert.deepEqual(match?.titles, { 1: 'The Start' });
  assert.equal(missingSeasons(show).size, 0);
  show.episodeTitles = { 1: { ...match!, manual: true, retryAt: 0 } };
  assert.deepEqual((await resolve(show, client))?.titles, {
    1: 'The Start',
    2: 'Another',
    3: 'Unconfirmed',
  });
});
