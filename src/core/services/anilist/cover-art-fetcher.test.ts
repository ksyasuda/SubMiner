import assert from 'node:assert/strict';
import fs from 'node:fs';
import os from 'node:os';
import path from 'node:path';
import test from 'node:test';
import {
  createCoverArtFetcher,
  downloadCoverImage,
  stripFilenameTags,
} from './cover-art-fetcher.js';
import { Database } from '../immersion-tracker/sqlite.js';
import {
  applyPragmas,
  ensureSchema,
  getOrCreateAnimeRecord,
  getOrCreateVideoRecord,
  linkVideoToAnimeRecord,
} from '../immersion-tracker/storage.js';
import { catalogVersion } from '../immersion-tracker/library-schema';
import { publishStats } from '../immersion-tracker/library-catalog';
import { getCoverArt } from '../immersion-tracker/query-library.js';
import { upsertCoverArt } from '../immersion-tracker/query-maintenance.js';
import { SOURCE_TYPE_LOCAL } from '../immersion-tracker/types.js';

function makeDbPath(): string {
  const dir = fs.mkdtempSync(path.join(os.tmpdir(), 'subminer-cover-art-test-'));
  return path.join(dir, 'immersion.sqlite');
}

function cleanupDbPath(dbPath: string): void {
  fs.rmSync(path.dirname(dbPath), { recursive: true, force: true });
}

test('cover downloads reject successful HTML responses and accept images without headers', async () => {
  const originalFetch = globalThis.fetch;
  try {
    globalThis.fetch = (async () =>
      new Response('<html>Sign in</html>', {
        headers: { 'content-type': 'text/html; charset=utf-8' },
      })) as typeof fetch;
    assert.equal(await downloadCoverImage('https://s4.anilist.co/cover'), null);
    const jpeg = Buffer.from([255, 216, 255, 217]);
    let requests = 0;
    globalThis.fetch = (async () => {
      requests++;
      return new Response(jpeg);
    }) as typeof fetch;
    assert.equal(await downloadCoverImage('https://127.0.0.1/cover'), null);
    assert.equal(await downloadCoverImage('https://s4.anilist.co.example.org/cover'), null);
    assert.equal(requests, 0);
    assert.deepEqual(await downloadCoverImage('https://s4.anilist.co/cover'), jpeg);
  } finally {
    globalThis.fetch = originalFetch;
  }
});

test('stripFilenameTags normalizes common media-title formats', () => {
  assert.equal(
    stripFilenameTags('[Jellyfin/direct] The Eminence in Shadow S01E05 I Am...'),
    'The Eminence in Shadow',
  );
  assert.equal(
    stripFilenameTags(
      '[Foxtrot] Kono Subarashii Sekai ni Shukufuku wo! S2 - 05: Servitude for this Masked Knight!',
    ),
    'Kono Subarashii Sekai ni Shukufuku wo!',
  );
  assert.equal(
    stripFilenameTags('Kono Subarashii Sekai ni Shukufuku wo! E03: A Panty Treasure'),
    'Kono Subarashii Sekai ni Shukufuku wo!',
  );
  assert.equal(
    stripFilenameTags(
      'Little Witch Academia (2017) - S01E05 - 005 - Pact of the Dragon [Bluray-1080p][10bit][h265][FLAC 2.0][JA]-FumeiRaws.mkv',
    ),
    'Little Witch Academia',
  );
});

async function backfillMissingCoverBlob(): Promise<void> {
  const dbPath = makeDbPath();
  const db = new Database(dbPath);
  applyPragmas(db);
  ensureSchema(db);
  const videoId = getOrCreateVideoRecord(db, 'local:/tmp/cover-fetcher-test.mkv', {
    canonicalTitle: 'Cover Fetcher Test',
    sourcePath: '/tmp/cover-fetcher-test.mkv',
    sourceUrl: null,
    sourceType: SOURCE_TYPE_LOCAL,
  });
  upsertCoverArt(db, videoId, {
    anilistId: 7,
    coverUrl: 'https://s4.anilist.co/cover.jpg',
    coverBlob: null,
    titleRomaji: 'Test Title',
    titleEnglish: 'Test Title',
    episodesTotal: 12,
  });

  const fetchCalls: string[] = [];
  const originalFetch = globalThis.fetch;
  globalThis.fetch = (async (input: RequestInfo | URL) => {
    const url = String(input);
    fetchCalls.push(url);
    assert.equal(url, 'https://s4.anilist.co/cover.jpg');
    return new Response(new Uint8Array([255, 216, 255, 4]), {
      status: 200,
      headers: { 'Content-Type': 'image/jpeg' },
    });
  }) as typeof fetch;

  try {
    const fetcher = createCoverArtFetcher(
      {
        acquire: async () => {},
        recordResponse: () => {},
      },
      console,
    );

    const fetched = await fetcher.fetchIfMissing(
      db,
      videoId,
      '[Jellyfin] Little Witch Academia S02E05 - 025 - Pact of the Dragon (2020) [1080p].mkv',
    );
    const stored = getCoverArt(db, videoId);

    assert.equal(fetched, true);
    assert.equal(fetchCalls.length, 1);
    assert.equal(stored?.coverBlob?.length, 4);
    assert.equal(stored?.titleEnglish, 'Test Title');
  } finally {
    globalThis.fetch = originalFetch;
    db.close();
    cleanupDbPath(dbPath);
  }
}

test(
  'fetchIfMissing backfills a missing blob from an existing cover URL',
  { timeout: 15_000 },
  backfillMissingCoverBlob,
);

async function reuseCachedAnimeCoverArt(): Promise<void> {
  const dbPath = makeDbPath();
  const db = new Database(dbPath);
  applyPragmas(db);
  ensureSchema(db);
  const firstVideoId = getOrCreateVideoRecord(db, 'local:/tmp/cover-fetcher-cache-1.mkv', {
    canonicalTitle: 'Shared Cover Show',
    sourcePath: '/tmp/cover-fetcher-cache-1.mkv',
    sourceUrl: null,
    sourceType: SOURCE_TYPE_LOCAL,
  });
  const secondVideoId = getOrCreateVideoRecord(db, 'local:/tmp/cover-fetcher-cache-2.mkv', {
    canonicalTitle: 'Shared Cover Show',
    sourcePath: '/tmp/cover-fetcher-cache-2.mkv',
    sourceUrl: null,
    sourceType: SOURCE_TYPE_LOCAL,
  });
  const animeId = getOrCreateAnimeRecord(db, {
    parsedTitle: 'Shared Cover Show',
    canonicalTitle: 'Shared Cover Show',
    anilistId: 99,
    titleRomaji: 'Shared Cover Show',
    titleEnglish: 'Shared Cover Show',
    titleNative: null,
    metadataJson: null,
  });
  for (const videoId of [firstVideoId, secondVideoId]) {
    linkVideoToAnimeRecord(db, videoId, {
      animeId,
      parsedBasename: null,
      parsedTitle: 'Shared Cover Show',
      parsedSeason: 1,
      parsedEpisode: videoId,
      parserSource: 'fallback',
      parserConfidence: 1,
      parseMetadataJson: null,
    });
  }
  upsertCoverArt(db, firstVideoId, {
    anilistId: 99,
    coverUrl: 'https://s4.anilist.co/shared-cover.jpg',
    coverBlob: null,
    titleRomaji: 'Shared Cover Show',
    titleEnglish: 'Shared Cover Show',
    episodesTotal: 12,
  });

  publishStats(db, animeId);
  let fetchCalls = 0;
  const originalFetch = globalThis.fetch;
  globalThis.fetch = (async (url) => {
    fetchCalls += 1;
    assert.equal(String(url), 'https://s4.anilist.co/shared-cover.jpg');
    return new Response(new Uint8Array([255, 216, 255, 6]));
  }) as typeof fetch;

  try {
    const fetcher = createCoverArtFetcher(
      {
        acquire: async () => {},
        recordResponse: () => {},
      },
      console,
    );

    const storedUrl = db.prepare('UPDATE imm_media_art SET cover_url=? WHERE video_id=?');
    storedUrl.run('https://127.0.0.1/cover', firstVideoId);
    assert.equal(await fetcher.fetchIfMissing(db, secondVideoId, 'Shared Cover Show'), false);
    assert.equal(fetchCalls, 0);
    storedUrl.run('https://s4.anilist.co/shared-cover.jpg', firstVideoId);
    const before = catalogVersion(db);
    // The newest episode has no art row yet, and the first download failed.
    const fetched = await fetcher.fetchIfMissing(db, secondVideoId, 'Shared Cover Show');
    assert.ok(catalogVersion(db) > before);
    const updated = catalogVersion(db);
    assert.equal(await fetcher.fetchIfMissing(db, firstVideoId, 'Shared Cover Show'), true);
    assert.equal(catalogVersion(db), updated);
    const stored = getCoverArt(db, secondVideoId);

    assert.equal(fetched, true);
    assert.equal(fetchCalls, 1);
    assert.equal(stored?.anilistId, 99);
    assert.equal(Buffer.from(stored?.coverBlob ?? []).toString('hex'), 'ffd8ff06');
  } finally {
    globalThis.fetch = originalFetch;
    db.close();
    cleanupDbPath(dbPath);
  }
}

test(
  'fetchIfMissing reuses cached cover art from another video in the same anime',
  { timeout: 15_000 },
  reuseCachedAnimeCoverArt,
);

function createJsonResponse(payload: unknown): Response {
  return new Response(JSON.stringify(payload), {
    status: 200,
    headers: { 'content-type': 'application/json' },
  });
}

test('fetchIfMissing uses guessit primary title and season when available', async () => {
  const dbPath = makeDbPath();
  const db = new Database(dbPath);
  applyPragmas(db);
  ensureSchema(db);
  const videoId = getOrCreateVideoRecord(db, 'local:/tmp/cover-fetcher-season-test.mkv', {
    canonicalTitle:
      '[Jellyfin] Little Witch Academia S02E05 - 025 - Pact of the Dragon (2020) [1080p].mkv',
    sourcePath: '/tmp/cover-fetcher-season-test.mkv',
    sourceUrl: null,
    sourceType: SOURCE_TYPE_LOCAL,
  });

  const searchCalls: Array<{ search: string }> = [];
  const relationCalls: number[] = [];
  const originalFetch = globalThis.fetch;
  globalThis.fetch = ((input: RequestInfo | URL, init?: RequestInit) => {
    const raw = (init?.body as string | undefined) ?? '';
    const payload = JSON.parse(raw) as { variables: { search?: string; id?: number } };

    if (typeof payload.variables.id === 'number') {
      relationCalls.push(payload.variables.id);
      return Promise.resolve(
        createJsonResponse({
          data: {
            Media: {
              relations: {
                edges: [
                  {
                    relationType: 'SEQUEL',
                    node: {
                      id: 20,
                      type: 'ANIME',
                      episodes: 25,
                      format: 'TV',
                      seasonYear: 2017,
                      coverImage: { large: 'https://s4.anilist.co/cover-s2.jpg', medium: null },
                      title: {
                        romaji: 'Little Witch Academia 2',
                        english: 'Little Witch Academia 2',
                        native: null,
                      },
                    },
                  },
                ],
              },
            },
          },
        }),
      );
    }

    searchCalls.push({ search: String(payload.variables.search) });
    return Promise.resolve(
      createJsonResponse({
        data: {
          Page: {
            media: [
              {
                id: 19,
                episodes: 24,
                format: 'TV',
                seasonYear: 2013,
                coverImage: { large: 'https://s4.anilist.co/cover.jpg', medium: null },
                title: {
                  romaji: 'Little Witch Academia',
                  english: 'Little Witch Academia',
                  native: null,
                },
              },
            ],
          },
        },
      }),
    );
  }) as typeof fetch;

  try {
    const fetcher = createCoverArtFetcher(
      {
        acquire: async () => {},
        recordResponse: () => {},
      },
      console,
      {
        runGuessit: async () =>
          JSON.stringify({ title: 'Little Witch Academia', season: 2, episode: 5 }),
      },
    );

    const fetched = await fetcher.fetchIfMissing(db, videoId, 'School Vlog S01E01');
    const stored = getCoverArt(db, videoId);

    assert.equal(fetched, true);
    // One search on the bare title, then a sequel hop to reach season 2.
    assert.equal(searchCalls.length, 1);
    assert.equal(searchCalls[0]!.search, 'Little Witch Academia');
    assert.deepEqual(relationCalls, [19]);
    assert.equal(stored?.anilistId, 20);
  } finally {
    globalThis.fetch = originalFetch;
    db.close();
    cleanupDbPath(dbPath);
  }
});

test('fetchIfMissing falls back to internal parser when guessit throws', async () => {
  const dbPath = makeDbPath();
  const db = new Database(dbPath);
  applyPragmas(db);
  ensureSchema(db);
  const videoId = getOrCreateVideoRecord(db, 'local:/tmp/cover-fetcher-fallback-test.mkv', {
    canonicalTitle: 'School Vlog S01E01',
    sourcePath: '/tmp/cover-fetcher-fallback-test.mkv',
    sourceUrl: null,
    sourceType: SOURCE_TYPE_LOCAL,
  });

  let requestCount = 0;
  const originalFetch = globalThis.fetch;
  globalThis.fetch = ((input: RequestInfo | URL, init?: RequestInit) => {
    requestCount += 1;
    const raw = (init?.body as string | undefined) ?? '';
    const payload = JSON.parse(raw) as { variables: { search: string } };
    assert.equal(payload.variables.search, 'School Vlog');

    return Promise.resolve(
      createJsonResponse({
        data: {
          Page: {
            media: [
              {
                id: 21,
                episodes: 12,
                coverImage: { large: 'https://s4.anilist.co/fallback-cover.jpg', medium: null },
                title: { romaji: 'School Vlog', english: 'School Vlog', native: null },
              },
            ],
          },
        },
      }),
    );
  }) as typeof fetch;

  try {
    const fetcher = createCoverArtFetcher(
      {
        acquire: async () => {},
        recordResponse: () => {},
      },
      console,
      {
        runGuessit: async () => {
          throw new Error('guessit unavailable');
        },
      },
    );

    const fetched = await fetcher.fetchIfMissing(db, videoId, 'Ignored Title');
    const stored = getCoverArt(db, videoId);

    assert.equal(fetched, true);
    assert.equal(requestCount, 2);
    assert.equal(stored?.anilistId, 21);
  } finally {
    globalThis.fetch = originalFetch;
    db.close();
    cleanupDbPath(dbPath);
  }
});

test('fetchIfMissing caches a no-match when the season cannot be resolved', async () => {
  const dbPath = makeDbPath();
  const db = new Database(dbPath);
  applyPragmas(db);
  ensureSchema(db);
  const videoId = getOrCreateVideoRecord(db, 'local:/tmp/cover-fetcher-unresolved.mkv', {
    canonicalTitle: 'Unresolved Show (2013) - S03E01 - Something [1080p].mkv',
    sourcePath: '/tmp/cover-fetcher-unresolved.mkv',
    sourceType: SOURCE_TYPE_LOCAL,
    sourceUrl: null,
  });

  const originalFetch = globalThis.fetch;
  globalThis.fetch = ((input: RequestInfo | URL, init?: RequestInit) => {
    const url = typeof input === 'string' ? input : input instanceof URL ? input.href : input.url;
    if (!url.includes('graphql')) {
      return Promise.resolve(
        new Response(Buffer.from([255, 216, 255, 4]), {
          status: 200,
          headers: { 'content-type': 'image/png' },
        }),
      );
    }

    const payload = JSON.parse(String(init?.body ?? '{}')) as {
      variables?: { search?: string; id?: number };
    };
    if (typeof payload.variables?.id === 'number') {
      // No sequel edges, so season 3 cannot be reached from the season 1 anchor.
      return Promise.resolve(createJsonResponse({ data: { Media: { relations: { edges: [] } } } }));
    }
    return Promise.resolve(
      createJsonResponse({
        data: {
          Page: {
            media: [
              {
                id: 55,
                episodes: 13,
                format: 'TV',
                seasonYear: 2013,
                coverImage: { large: 'https://s4.anilist.co/s1.jpg', medium: null },
                title: { romaji: 'Unresolved Show', english: 'Unresolved Show', native: null },
              },
            ],
          },
        },
      }),
    );
  }) as typeof fetch;

  try {
    const fetcher = createCoverArtFetcher(
      { acquire: async () => {}, recordResponse: () => {} },
      console,
      {
        runGuessit: async () =>
          JSON.stringify({ title: 'Unresolved Show', season: 3, episode: 1, year: 2013 }),
      },
    );

    const rename = db.prepare('UPDATE imm_videos SET canonical_title=? WHERE video_id=?');
    const stale = await fetcher.fetchIfMissing(db, videoId, 'Unresolved Show', async (work) => {
      rename.run('Different Show', videoId);
      return work();
    });
    assert.equal(stale, false);
    assert.equal(getCoverArt(db, videoId), null);
    rename.run('Unresolved Show', videoId);
    const fetched = await fetcher.fetchIfMissing(db, videoId, 'Unresolved Show');
    assert.equal(
      await fetcher.fetchIfMissing(db, videoId, 'Unresolved Show', async () => {
        assert.fail('A fresh negative cache hit must not acquire the writer');
      }),
      false,
    );
    const stored = getCoverArt(db, videoId);

    assert.equal(fetched, false);
    // Storing the season 1 artwork would leave a blob with no AniList id, which the
    // `existing.coverBlob` early return serves forever - the season could then never
    // re-resolve. A plain no-match keeps the existing retry window in play instead.
    assert.equal(stored?.coverBlob, null);
    assert.equal(stored?.coverUrl, null);
    assert.equal(stored?.anilistId, null);
    assert.equal(stored?.episodesTotal, null);
  } finally {
    globalThis.fetch = originalFetch;
    db.close();
    cleanupDbPath(dbPath);
  }
});

test('fetchIfMissing re-resolves an unresolved season once AniList publishes the relation', async () => {
  const dbPath = makeDbPath();
  const db = new Database(dbPath);
  applyPragmas(db);
  ensureSchema(db);
  const videoId = getOrCreateVideoRecord(db, 'local:/tmp/cover-fetcher-recovers.mkv', {
    canonicalTitle: 'Recovering Show (2013) - S02E01 - Something [1080p].mkv',
    sourcePath: '/tmp/cover-fetcher-recovers.mkv',
    sourceType: SOURCE_TYPE_LOCAL,
    sourceUrl: null,
  });

  let sequelPublished = false;
  const originalFetch = globalThis.fetch;
  const originalNow = Date.now;
  globalThis.fetch = ((input: RequestInfo | URL, init?: RequestInit) => {
    const url = typeof input === 'string' ? input : input instanceof URL ? input.href : input.url;
    if (!url.includes('graphql')) {
      return Promise.resolve(
        new Response(Buffer.from([255, 216, 255, 4]), {
          status: 200,
          headers: { 'content-type': 'image/png' },
        }),
      );
    }

    const payload = JSON.parse(String(init?.body ?? '{}')) as {
      variables?: { search?: string; id?: number };
    };
    if (typeof payload.variables?.id === 'number') {
      return Promise.resolve(
        createJsonResponse({
          data: {
            Media: {
              relations: {
                edges: sequelPublished
                  ? [
                      {
                        relationType: 'SEQUEL',
                        node: {
                          id: 66,
                          type: 'ANIME',
                          episodes: 12,
                          format: 'TV',
                          seasonYear: 2015,
                          coverImage: { large: 'https://s4.anilist.co/s2.jpg', medium: null },
                          title: { romaji: 'Recovering Show 2', english: null, native: null },
                        },
                      },
                    ]
                  : [],
              },
            },
          },
        }),
      );
    }
    return Promise.resolve(
      createJsonResponse({
        data: {
          Page: {
            media: [
              {
                id: 65,
                episodes: 13,
                format: 'TV',
                seasonYear: 2013,
                coverImage: { large: 'https://s4.anilist.co/s1.jpg', medium: null },
                title: { romaji: 'Recovering Show', english: null, native: null },
              },
            ],
          },
        },
      }),
    );
  }) as typeof fetch;

  try {
    const fetcher = createCoverArtFetcher(
      { acquire: async () => {}, recordResponse: () => {} },
      console,
      {
        runGuessit: async () =>
          JSON.stringify({ title: 'Recovering Show', season: 2, episode: 1, year: 2013 }),
      },
    );

    assert.equal(await fetcher.fetchIfMissing(db, videoId, 'Recovering Show'), false);
    assert.equal(getCoverArt(db, videoId)?.anilistId, null);

    // AniList publishes the sequel relation, and the no-match retry window elapses.
    sequelPublished = true;
    const base = originalNow();
    Date.now = () => base + 10 * 60 * 1000;

    assert.equal(await fetcher.fetchIfMissing(db, videoId, 'Recovering Show'), true);
    const recovered = getCoverArt(db, videoId);
    assert.equal(recovered?.anilistId, 66);
    assert.equal(recovered?.episodesTotal, 12);
  } finally {
    Date.now = originalNow;
    globalThis.fetch = originalFetch;
    db.close();
    cleanupDbPath(dbPath);
  }
});

for (const linkedToAnilist of [false, true]) {
  test(`TMDB fallback preserves AniList identity when linked=${linkedToAnilist}`, async () => {
    const dbPath = makeDbPath();
    const db = new Database(dbPath);
    applyPragmas(db);
    ensureSchema(db);
    const videoId = getOrCreateVideoRecord(db, 'local:/tmp/hanzawa-01.mkv', {
      canonicalTitle: 'Hanzawa Naoki - 01.mkv',
      sourcePath: '/tmp/hanzawa-01.mkv',
      sourceUrl: null,
      sourceType: SOURCE_TYPE_LOCAL,
    });
    const animeId = getOrCreateAnimeRecord(db, {
      parsedTitle: 'Hanzawa Naoki',
      canonicalTitle: 'Hanzawa Naoki',
      anilistId: linkedToAnilist ? 42 : null,
      titleRomaji: null,
      titleEnglish: null,
      titleNative: null,
      metadataJson: null,
    });
    linkVideoToAnimeRecord(db, videoId, {
      animeId,
      parsedBasename: null,
      parsedTitle: 'Hanzawa Naoki',
      parsedSeason: null,
      parsedEpisode: 1,
      parserSource: 'fallback',
      parserConfidence: 1,
      parseMetadataJson: null,
    });

    const fetchCalls: string[] = [];
    const originalFetch = globalThis.fetch;
    globalThis.fetch = (async (input: RequestInfo | URL) => {
      const url = String(input);
      fetchCalls.push(url);
      if (url.startsWith('https://graphql.anilist.co')) {
        return createJsonResponse({ data: { Page: { media: [] } } });
      }
      assert.equal(url, 'https://image.tmdb.org/t/p/w500/hanzawa.jpg');
      return new Response(new Uint8Array([255, 216, 255]), {
        status: 200,
        headers: { 'Content-Type': 'image/jpeg' },
      });
    }) as typeof fetch;

    const resolvedTitles: string[] = [];
    try {
      const fetcher = createCoverArtFetcher(
        { acquire: async () => {}, recordResponse: () => {} },
        console,
        {
          runGuessit: async () => {
            throw new Error('guessit unavailable');
          },
          liveAction: {
            async resolveByTitle(title) {
              resolvedTitles.push(title);
              if (title !== 'Hanzawa Naoki') return null;
              return {
                tmdbId: 61222,
                tmdbType: 'tv',
                titleEnglish: 'Hanzawa Naoki',
                titleNative: '半沢直樹',
                description: 'A banker fights back.',
                posterUrl: 'https://image.tmdb.org/t/p/w500/hanzawa.jpg',
                episodesTotal: 10,
                year: 2013,
                originalLanguage: 'ja',
                isAnimation: false,
                allTitles: ['Hanzawa Naoki', '半沢直樹'],
              };
            },
            async resolveById() {
              return null;
            },
          },
        },
      );

      const fetched = await fetcher.fetchIfMissing(db, videoId, 'Hanzawa Naoki - 01.mkv');
      const stored = getCoverArt(db, videoId);
      const anime = db
        .prepare(
          'SELECT media_kind AS mediaKind, tmdb_id AS tmdbId, COALESCE(description,(SELECT description FROM library_descriptions WHERE anime_id=imm_anime.anime_id)) AS description FROM imm_anime WHERE anime_id = ?',
        )
        .get(animeId) as { mediaKind: string; tmdbId: number | null; description: string | null };

      if (linkedToAnilist) {
        assert.equal(fetched, false);
        assert.equal(stored?.coverBlob, null);
        assert.equal(stored?.coverUrl, null);
        assert.equal(anime.mediaKind, 'anime');
        assert.equal(anime.tmdbId, null);
        assert.deepEqual(resolvedTitles, []);
        const requestCount = fetchCalls.length;
        assert.equal(await fetcher.fetchIfMissing(db, videoId, 'Hanzawa Naoki - 01.mkv'), false);
        assert.equal(fetchCalls.length, requestCount);
        return;
      }
      assert.equal(fetched, true);
      // The raw fallback-parser title is tried first, then the tag-stripped one.
      assert.deepEqual(resolvedTitles, ['Hanzawa Naoki - 01', 'Hanzawa Naoki']);
      assert.equal(stored?.anilistId, null);
      assert.equal(stored?.coverUrl, 'https://image.tmdb.org/t/p/w500/hanzawa.jpg');
      assert.equal(Buffer.from(stored?.coverBlob ?? []).toString('hex'), 'ffd8ff');
      assert.equal(anime.mediaKind, 'live_action');
      assert.equal(anime.tmdbId, 61222);
      assert.equal(anime.description, 'A banker fights back.');
      assert.ok(fetchCalls.some((url) => url.startsWith('https://graphql.anilist.co')));
    } finally {
      globalThis.fetch = originalFetch;
      db.close();
      cleanupDbPath(dbPath);
    }
  });
}

test('fetchIfMissing skips AniList for an entry already linked to TMDB', async () => {
  const dbPath = makeDbPath();
  const db = new Database(dbPath);
  applyPragmas(db);
  ensureSchema(db);
  const videoId = getOrCreateVideoRecord(db, 'local:/tmp/hanzawa-02.mkv', {
    canonicalTitle: 'Hanzawa Naoki - 02.mkv',
    sourcePath: '/tmp/hanzawa-02.mkv',
    sourceUrl: null,
    sourceType: SOURCE_TYPE_LOCAL,
  });
  const animeId = getOrCreateAnimeRecord(db, {
    parsedTitle: 'Hanzawa Naoki',
    canonicalTitle: 'Hanzawa Naoki',
    anilistId: null,
    titleRomaji: null,
    titleEnglish: null,
    titleNative: null,
    metadataJson: null,
  });
  linkVideoToAnimeRecord(db, videoId, {
    animeId,
    parsedBasename: null,
    parsedTitle: 'Hanzawa Naoki',
    parsedSeason: null,
    parsedEpisode: 2,
    parserSource: 'fallback',
    parserConfidence: 1,
    parseMetadataJson: null,
  });
  db.prepare(
    "UPDATE imm_anime SET media_kind = 'live_action', tmdb_id = 61222, tmdb_type = 'tv' WHERE anime_id = ?",
  ).run(animeId);

  let reassign = false;
  const originalFetch = globalThis.fetch;
  globalThis.fetch = (async (input: RequestInfo | URL) => {
    assert.equal(String(input), 'https://image.tmdb.org/t/p/w500/hanzawa.jpg');
    if (reassign) db.prepare('UPDATE imm_anime SET tmdb_id=1234 WHERE anime_id=?').run(animeId);
    return new Response(new Uint8Array([255, 216, 255]), { status: 200 });
  }) as typeof fetch;

  const byIdCalls: Array<[string, number]> = [];
  try {
    const fetcher = createCoverArtFetcher(
      { acquire: async () => {}, recordResponse: () => {} },
      console,
      {
        liveAction: {
          async resolveByTitle() {
            throw new Error('title search must not run for a linked entry');
          },
          async resolveById(tmdbType, tmdbId) {
            byIdCalls.push([tmdbType, tmdbId]);
            if (byIdCalls.length === 1)
              db.prepare('UPDATE imm_anime SET tmdb_id=61223 WHERE anime_id=?').run(animeId);
            return {
              tmdbId,
              tmdbType,
              titleEnglish: 'Hanzawa Naoki',
              titleNative: null,
              description: null,
              posterUrl: 'https://image.tmdb.org/t/p/w500/hanzawa.jpg',
              episodesTotal: 10,
              year: null,
              originalLanguage: 'ja',
              isAnimation: false,
              allTitles: [],
            };
          },
        },
      },
    );

    assert.equal(await fetcher.fetchIfMissing(db, videoId, 'Hanzawa Naoki - 02.mkv'), false);
    assert.ok(!getCoverArt(db, videoId));
    reassign = true;
    assert.equal(await fetcher.fetchIfMissing(db, videoId, 'Hanzawa Naoki - 02.mkv'), false);
    assert.ok(db.prepare('SELECT 1 FROM imm_anime WHERE anime_id=? AND tmdb_id=1234').get(animeId));
    assert.equal(getCoverArt(db, videoId), null);
    reassign = false;
    assert.equal(await fetcher.fetchIfMissing(db, videoId, 'Hanzawa Naoki - 02.mkv'), true);
    assert.deepEqual(byIdCalls, [
      ['tv', 61222],
      ['tv', 61223],
      ['tv', 1234],
    ]);
    assert.equal(getCoverArt(db, videoId)?.coverBlob?.length, 3);
  } finally {
    globalThis.fetch = originalFetch;
    db.close();
    cleanupDbPath(dbPath);
  }
});

test('Stats uses the explicit AniList ID in the parent NFO instead of searching a release name', async () => {
  const dbPath = makeDbPath();
  const db = new Database(dbPath);
  const originalFetch = globalThis.fetch;
  try {
    applyPragmas(db);
    ensureSchema(db);
    const root = path.dirname(dbPath);
    fs.writeFileSync(
      path.join(root, 'tvshow.nfo'),
      '<tvshow><uniqueid type="anilist">123</uniqueid></tvshow>',
    );
    const sourcePath = path.join(root, 'Season-01', '01.mkv');
    const videoId = getOrCreateVideoRecord(db, 'local:' + sourcePath, {
      canonicalTitle: '01.mkv',
      sourcePath,
      sourceUrl: null,
      sourceType: SOURCE_TYPE_LOCAL,
    });
    const variables: unknown[] = [];
    globalThis.fetch = (async (_url, init) => {
      const body = JSON.parse(String(init?.body));
      variables.push(body.variables);
      if (body.query.includes('relations'))
        return Response.json({
          data: {
            Media: {
              relations: {
                edges: [
                  {
                    relationType: 'SEQUEL',
                    node: {
                      id: 124,
                      type: 'ANIME',
                      format: 'TV',
                      title: { english: 'Show Season 2' },
                    },
                  },
                ],
              },
            },
          },
        });
      return Response.json({
        data: { Media: { id: 123, format: 'TV', title: { english: 'Show' } } },
      });
    }) as typeof fetch;
    const fetcher = createCoverArtFetcher(
      { acquire: async () => {}, recordResponse: () => {} },
      console,
      { runGuessit: async () => '{}' },
    );
    await fetcher.fetchIfMissing(db, videoId, '01.mkv');
    assert.deepEqual(variables, [{ id: 123 }]);
    assert.equal(getCoverArt(db, videoId)?.anilistId, 123);
    const second = path.join(root, 'Season-02', '01.mkv');
    const nextId = getOrCreateVideoRecord(db, 'local:' + second, {
      canonicalTitle: '01.mkv',
      sourcePath: second,
      sourceUrl: null,
      sourceType: SOURCE_TYPE_LOCAL,
    });
    await fetcher.fetchIfMissing(db, nextId, '01.mkv');
    assert.equal(getCoverArt(db, nextId)?.anilistId, 124);

    const flat = path.join(root, '03.mkv');
    fs.writeFileSync(
      path.join(root, '03.nfo'),
      '<episodedetails><season>2</season></episodedetails>',
    );
    const flatId = getOrCreateVideoRecord(db, 'local:' + flat, {
      canonicalTitle: '03.mkv',
      sourcePath: flat,
      sourceUrl: null,
      sourceType: SOURCE_TYPE_LOCAL,
    });
    await fetcher.fetchIfMissing(db, flatId, '03.mkv');
    assert.equal(getCoverArt(db, flatId)?.anilistId, 124);

    for (const directory of ['Arc Two', 'Season 1']) {
      const dir = path.join(root, directory);
      fs.mkdirSync(dir);
      fs.writeFileSync(
        path.join(dir, 'season.nfo'),
        '<season><seasonnumber>2</seasonnumber></season>',
      );
      const video = path.join(dir, '04.mkv');
      const id = getOrCreateVideoRecord(db, 'local:' + video, {
        canonicalTitle: '04.mkv',
        sourcePath: video,
        sourceUrl: null,
        sourceType: SOURCE_TYPE_LOCAL,
      });
      await fetcher.fetchIfMissing(db, id, '04.mkv');
      assert.equal(getCoverArt(db, id)?.anilistId, 124);
    }

    const folder = path.join(root, 'Show Season 2');
    fs.mkdirSync(folder);
    fs.copyFileSync(path.join(root, 'tvshow.nfo'), path.join(folder, 'tvshow.nfo'));
    const direct = path.join(folder, 'Show S02E01.mkv');
    const directId = getOrCreateVideoRecord(db, 'local:' + direct, {
      canonicalTitle: 'Show S02E01.mkv',
      sourcePath: direct,
      sourceUrl: null,
      sourceType: SOURCE_TYPE_LOCAL,
    });
    variables.length = 0;
    await fetcher.fetchIfMissing(db, directId, 'Show S02E01.mkv');
    assert.deepEqual(variables, [{ id: 123 }]);
    assert.equal(getCoverArt(db, directId)?.anilistId, 123);
  } finally {
    globalThis.fetch = originalFetch;
    db.close();
    cleanupDbPath(dbPath);
  }
});
