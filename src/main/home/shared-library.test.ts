import assert from 'node:assert/strict';
import test from 'node:test';
import { mkdir, mkdtemp, writeFile, rm } from 'node:fs/promises';
import os from 'node:os';
import path from 'node:path';
import { setTimeout as delay } from 'node:timers/promises';
import { SCHEMA_VERSION } from '../../core/services/immersion-tracker/types';
import { Database } from '../../core/services/immersion-tracker/sqlite';
import { ensureSchema } from '../../core/services/immersion-tracker/storage';
import { ImmersionTrackerService } from '../../core/services/immersion-tracker-service';
import { createCoverArtFetcher } from '../../core/services/anilist/cover-art-fetcher';
import { Hono } from 'hono';
import { registerStatsCoverRoutes } from '../../core/services/stats-cover-routes';
import { createDbSnapshot } from '../../core/services/stats-sync/shared';
import type { Show } from '../../home/types';
import { createLibrary } from './library';
import { openLibraryStore } from './library-store';

test('Home interrupts local maintenance before opening and writing the shared catalog', async () => {
  const dir = await mkdtemp(path.join(os.tmpdir(), 'home-maintenance-'));
  const file = path.join(dir, 'immersion.sqlite');
  const writer = new Database(file);
  let store: ReturnType<typeof openLibraryStore> | undefined;
  try {
    ensureSchema(writer);
    const yieldWriter = () => {
      if (writer.inTransaction) writer.exec('ROLLBACK');
    };
    writer.exec('BEGIN IMMEDIATE');
    store = openLibraryStore(file, undefined, yieldWriter);
    writer.exec('BEGIN IMMEDIATE');
    store.addFolder(dir);
    assert.ok(writer.prepare('SELECT 1 FROM home_folders WHERE path=?').get(dir));
    writer.exec('BEGIN IMMEDIATE');
    store.removeFolder(dir);
    assert.ok(!writer.prepare('SELECT 1 FROM home_folders WHERE path=?').get(dir));
  } finally {
    writer.close();
    store?.close();
    await rm(dir, { recursive: true, force: true });
  }
});

test('a timed-out Home change leaves the shared database writable and keeps the saved setting', async () => {
  const dir = await mkdtemp(path.join(os.tmpdir(), 'home-locked-'));
  const file = path.join(dir, 'immersion.sqlite');
  const stats = new Database(file);
  let online: boolean | undefined;
  let settled = () => {};
  const scan = async (start: () => void) => {
    const done = new Promise<void>((resolve) => {
      settled = resolve;
    });
    start();
    await done;
  };
  let home: ReturnType<typeof createLibrary> | undefined;
  try {
    ensureSchema(stats);
    stats.exec('PRAGMA busy_timeout=0');
    const library = createLibrary(file, {
      lookup: async () => null,
      emit(event) {
        if (event.type !== 'status' || event.status.scanning) return;
        online = event.status.online;
        settled();
      },
    });
    home = library;
    stats.exec('BEGIN IMMEDIATE');
    assert.throws(() => library.setOnline(false), /locked/);
    stats.exec('ROLLBACK');
    await scan(() => library.scan());
    assert.equal(online, true);

    await scan(() => library.setOnline(false));
    assert.equal(online, false);
    assert.ok(stats.prepare('SELECT 1 FROM home_preferences WHERE online=0').get());
    stats.exec('BEGIN IMMEDIATE; ROLLBACK');
  } finally {
    home?.close();
    stats.close();
    await rm(dir, { recursive: true, force: true });
  }
});

test('a local poster survives Stats matching and does not block an episode count', async () => {
  const dir = await mkdtemp(path.join(os.tmpdir(), 'home-sidecar-'));
  const root = path.join(dir, 'Videos');
  const folder = path.join(root, 'School Vlog');
  const file = path.join(folder, '01.mkv');
  const dbPath = path.join(dir, 'immersion.sqlite');
  const poster = Buffer.from([255, 216, 255, 7]);
  await mkdir(folder, { recursive: true });
  await writeFile(file, '');
  await writeFile(path.join(folder, 'poster.jpg'), poster);

  let scanned: () => void;
  const ready = new Promise<void>((resolve) => {
    scanned = resolve;
  });
  const home = createLibrary(dbPath, {
    emit(event) {
      if (event.type === 'status' && event.status.total && !event.status.scanning) scanned();
    },
    lookup: async () => null,
  });
  const previous = globalThis.fetch;
  let tracker: ImmersionTrackerService | undefined;
  try {
    home.add([root]);
    await ready;
    let queries = 0;
    let available = false;
    let release!: () => void;
    const waiting = new Promise<void>((resolve) => {
      release = resolve;
    });
    globalThis.fetch = (async (url: RequestInfo | URL) => {
      queries++;
      assert.equal(String(url), 'https://graphql.anilist.co');
      if (!available) return Response.json({ data: { Page: { media: [] } } });
      await waiting;
      return Response.json({
        data: {
          Page: {
            media: [
              {
                id: 21,
                episodes: 12,
                format: 'TV',
                title: { romaji: 'School Vlog' },
                coverImage: { large: 'https://images.test/poster.jpg' },
              },
            ],
          },
        },
      });
    }) as typeof fetch;
    tracker = new ImmersionTrackerService({ dbPath });
    tracker.handleMediaChange(file, null);
    for (let i = 0; i < 100 && !(await tracker.getAnimeCoverArt(1)); i++) await delay(10);
    assert.deepEqual((await tracker.getAnimeCoverArt(1))?.coverBlob, poster);
    const fetcher = () =>
      createCoverArtFetcher({ acquire: async () => {}, recordResponse: () => {} }, console);
    tracker.setCoverArtFetcher(fetcher());
    await tracker.ensureAnimeCoverArt(1);
    await tracker.ensureAnimeCoverArt(1);
    assert.equal(queries, 1);
    assert.deepEqual((await tracker.getAnimeCoverArt(1))?.coverBlob, poster);
    // A new session can resolve the title via the Stats route without another playback.
    available = true;
    tracker.setCoverArtFetcher(fetcher());
    const server = new Hono();
    registerStatsCoverRoutes(server, tracker);
    const response = await server.request('/api/stats/anime/1/cover');
    assert.equal(response.status, 200);
    assert.deepEqual(Buffer.from(await response.arrayBuffer()), poster);
    assert.equal((await tracker.getAnimeCoverArt(1))?.anilistId, null);
    release();
    for (let i = 0; i < 100 && !(await tracker.getAnimeCoverArt(1))?.anilistId; i++)
      await delay(10);
    const catalog = new Database(dbPath);
    try {
      assert.ok(
        catalog
          .prepare(
            "SELECT 1 FROM library_titles WHERE json_extract(data,'$.poster')='https://images.test/poster.jpg'",
          )
          .get(),
      );
    } finally {
      catalog.close();
    }
    const art = await tracker.getAnimeCoverArt(1);
    assert.equal(art?.anilistId, 21);
    assert.equal(art?.episodesTotal, 12);
    assert.deepEqual(art?.coverBlob, poster);
    assert.ok(await tracker.ensureAnimeCoverArt(1));
    assert.equal(queries, 2);
  } finally {
    globalThis.fetch = previous;
    tracker?.destroy();
    home.close();
    await rm(dir, { recursive: true, force: true });
  }
});

test('one catalog survives tracking being disabled, separate Stats connections, season edits, sync and removing the folder', async () => {
  const dir = await mkdtemp(path.join(os.tmpdir(), 'shared-home-'));
  const folder = path.join(dir, 'Videos');
  const dbPath = path.join(dir, 'immersion.sqlite');
  const localSeason = Buffer.from([255, 216, 255, 8]);
  const files = [1, 2].map((season) =>
    path.join(folder, 'Test Show', 'Season ' + season, '01.mkv'),
  );
  for (const file of files) {
    await mkdir(path.dirname(file), { recursive: true });
    await writeFile(file, '');
  }
  let show: Show | undefined;
  let idle: () => void;
  let scanning = false;
  // macOS can report files created just before the watcher opened, which starts a
  // rescan at any point here. Edits are rejected while a scan is running.
  const scanFinished = async () => {
    while (scanning) await delay(10);
  };
  const run = async (action: () => void) => {
    await scanFinished();
    const ready = new Promise<void>((resolve) => {
      idle = resolve;
    });
    action();
    await ready;
  };
  let lookups = 0;
  const home = createLibrary(dbPath, {
    emit(event) {
      if (event.type === 'shows') show = event.shows[0];
      if (event.type !== 'status') return;
      scanning = event.status.scanning;
      if (!event.status.pending && !scanning) idle();
    },
    tmdb: {
      async search() {
        return [];
      },
      async getSeason() {
        return new Map([[1, 'Episode from TMDB']]);
      },
    },
    lookup: async () => {
      lookups++;
      return {
        name: 'First',
        kind: 'anime',
        format: 'TV',
        providerId: 123,
        episodesTotal: 12,
        description: 'Shared plot',
        poster: 'https://s4.anilist.co/test.jpg',
      };
    },
    download: async () => Buffer.from([255, 216, 255]),
  });
  let tracker: ImmersionTrackerService | undefined;
  const db = new Database(dbPath);
  try {
    await writeFile(path.join(folder, 'Test Show', 'season02-poster.jpg'), localSeason);
    await run(() => home.add([folder]));
    assert.equal(lookups, 1);
    assert.equal(db.prepare('SELECT 1 FROM imm_sessions').get(), undefined);
    assert.ok(
      db.prepare('SELECT 1 FROM imm_schema_version WHERE schema_version=?').get(SCHEMA_VERSION),
    );
    tracker = new ImmersionTrackerService({ dbPath });
    tracker.setCoverArtFetcher({
      fetchIfMissing: async () => {
        lookups++;
        return false;
      },
    });
    const ids: number[] = [];
    for (const file of files) {
      tracker.handleMediaChange(file, null);
      for (
        let i = 0;
        i < 60 &&
        !db
          .prepare('SELECT 1 FROM imm_videos WHERE source_path=? AND anime_id IS NOT NULL')
          .get(file);
        i++
      )
        await delay(10);
      const row = db
        .prepare('SELECT anime_id id FROM imm_videos WHERE source_path=?')
        .get(file) as { id: number };
      ids.push(row.id);
      tracker.handleMediaChange(null, null);
    }
    assert.notEqual(ids[0], ids[1]);
    const beforeTitles = tracker.getLibraryVersion();
    await scanFinished();
    await home.linkEpisodes('test show', 2, 33, 4);
    assert.equal((await tracker.getAnimeEpisodes(ids[1]!))[0]?.episodeTitle, 'Episode from TMDB');
    assert.equal((await tracker.getAnimeEpisodes(ids[0]!))[0]?.episodeTitle, null);
    assert.ok(tracker.getLibraryVersion() > beforeTitles);
    assert.equal(lookups, 2); // Season 2 gets its own lookup despite the cached series poster.
    assert.ok(
      db.prepare('SELECT 1 FROM imm_anime WHERE anime_id=? AND episodes_total=12').get(ids[0]!),
    );
    assert.equal((await tracker.getAnimeDetail(ids[0]!))?.anilistId, 123);
    assert.equal((await tracker.getAnimeDetail(ids[0]!))?.description, 'Shared plot');
    assert.equal((await tracker.getAnimeDetail(ids[1]!))?.anilistId, null);
    assert.deepEqual((await tracker.getAnimeCoverArt(ids[1]!))?.coverBlob, localSeason);
    assert.equal(
      (db.prepare('SELECT COUNT(*) n FROM imm_cover_art_blobs').get() as { n: number }).n,
      2,
    );
    await tracker.reassignAnimeAnilist(ids[1]!, {
      anilistId: 456,
      titleEnglish: 'Season Two',
      description: 'Second plot',
    });
    await tracker.reassignAnimeAnilist(ids[0]!, {
      anilistId: 321,
      titleEnglish: 'Corrected',
      description: 'Corrected plot',
    });
    for (let i = 0; i < 100 && show?.details?.providerId !== 321; i++) await delay(15);
    assert.equal(show?.details?.name, 'Corrected');
    assert.equal(show?.seasons?.[2]?.providerId, 456);
    await run(() =>
      home.assign('test show', {
        name: 'New',
        episodesTotal: 8,
        kind: 'live_action',
        format: 'TV',
        providerId: 92,
        description: 'Updated',
        poster: null,
      }),
    );
    assert.equal((await tracker.getAnimeDetail(ids[0]!))?.tmdbId, 92);
    assert.ok(
      db.prepare('SELECT 1 FROM imm_anime WHERE anime_id=? AND episodes_total=8').get(ids[0]!),
    );
    assert.equal((await tracker.getAnimeDetail(ids[1]!))?.anilistId, 456);
    await run(() =>
      home.assign(
        'test show',
        {
          name: 'Other season',
          kind: 'anime',
          format: 'TV',
          providerId: 654,
          description: 'Specific',
          poster: null,
        },
        2,
      ),
    );
    assert.equal((await tracker.getAnimeDetail(ids[1]!))?.anilistId, 654);
    const snapshot = path.join(dir, 'snapshot.sqlite');
    createDbSnapshot(dbPath, snapshot);
    const synced = new Database(snapshot);
    try {
      assert.equal(
        synced.prepare("SELECT 1 FROM sqlite_master WHERE name='library_episode_titles'").get(),
        undefined,
      );
      assert.equal(
        synced.prepare("SELECT 1 FROM sqlite_master WHERE name='home_files'").get(),
        undefined,
      );
      assert.equal(
        (
          synced.prepare('SELECT description FROM imm_anime WHERE anime_id=?').get(ids[1]) as {
            description: string;
          }
        ).description,
        'Specific',
      );
    } finally {
      synced.close();
    }
    await run(() => home.remove(folder));
    assert.equal((await tracker.getAnimeDetail(ids[0]!))?.description, 'Updated');
    await run(() => home.add([folder]));
    assert.equal(show?.details?.providerId, 92);
    assert.equal(lookups, 2);
  } finally {
    tracker?.destroy();
    home.close();
    db.close();
    await rm(dir, { force: true, recursive: true });
  }
});

test('legacy Home index, local-only preference, overrides and posters migrate once into the configured DB', async () => {
  const dir = await mkdtemp(path.join(os.tmpdir(), 'legacy-library-'));
  const root = path.join(dir, 'Shows');
  const folder = path.join(root, 'Show');
  await mkdir(folder, { recursive: true });
  const file = path.join(folder, '01.mkv');
  await writeFile(file, '');
  const legacyPath = path.join(dir, 'home.sqlite');
  const dbPath = path.join(dir, 'custom.sqlite');
  const legacy = new Database(legacyPath);
  legacy.exec(`CREATE TABLE metadata(key TEXT PRIMARY KEY,data TEXT,retryAt INTEGER,local TEXT);
    CREATE TABLE folders(path TEXT PRIMARY KEY);
    CREATE TABLE preferences(online INTEGER);
    INSERT INTO preferences VALUES(0);
    CREATE TABLE files(path TEXT PRIMARY KEY,title TEXT,season INTEGER,episode INTEGER,key TEXT,label TEXT,stamp TEXT);
    CREATE TABLE posters(url TEXT PRIMARY KEY,image BLOB NOT NULL);
    INSERT INTO posters VALUES('https://s4.anilist.co/old.jpg',X'ffd8ff');`);
  legacy.prepare('INSERT INTO folders VALUES(?)').run(root);
  legacy.prepare("INSERT INTO files VALUES(?,'Show',1,1,'show',NULL,'old')").run(file);
  legacy.prepare("INSERT INTO metadata VALUES('show',?,NULL,'{}')").run(
    JSON.stringify({
      name: 'Manual',
      providerId: 23,
      manual: true,
      kind: 'anime',
      poster: 'https://s4.anilist.co/old.jpg',
      description: 'Saved',
      format: 'TV',
    }),
  );
  legacy.close();
  try {
    for (let i = 0; i < 2; i++) {
      let finish: () => void;
      const done = new Promise<void>((resolve) => {
        finish = resolve;
      });
      let show: Show | undefined;
      let online = true;
      const home = createLibrary(dbPath, {
        legacyPath,
        lookup: async () => null,
        emit: (event) => {
          if (event.type === 'shows') show = event.shows[0];
          if (event.type === 'status' && !event.status.scanning) {
            online = event.status.online;
            finish();
          }
        },
      });
      try {
        home.scan();
        await done;
        assert.equal(online, false);
        assert.equal(show?.details?.providerId, 23);
        assert.equal(show?.details?.manual, true);
        assert.equal(home.poster('show'), 'data:image/jpeg;base64,/9j/');
      } finally {
        home.close();
      }
    }
  } finally {
    await rm(dir, { force: true, recursive: true });
  }
});

test('Home fills missing series and season descriptions by ID together without changing manual choices', async () => {
  const dir = await mkdtemp(path.join(os.tmpdir(), 'shared-synopses-'));
  const dbPath = path.join(dir, 'immersion.sqlite');
  const folder = path.join(dir, 'Shows');
  for (const season of [1, 2]) {
    const root = path.join(folder, 'Series', 'Season ' + season);
    await mkdir(root, { recursive: true });
    await writeFile(path.join(root, '01.mkv'), '');
  }
  const db = new Database(dbPath);
  const batches: number[][] = [];
  let searches = 0;
  let show: Show | undefined;
  let idle: () => void;
  function open() {
    show = undefined;
    return createLibrary(dbPath, {
      lookup: async () => {
        searches++;
        return null;
      },
      descriptions: async (ids) => {
        batches.push(ids);
        if (batches.length === 1) throw new Error('temporary failure');
        return ids.map((id) => ({ id, description: 'Plot ' + id, episodes: 12, format: 'TV' }));
      },
      emit(event) {
        if (event.type === 'shows') show = event.shows[0];
        if (event.type === 'status' && !event.status.pending && !event.status.scanning) idle();
      },
    });
  }
  try {
    ensureSchema(db);
    db.exec(`INSERT INTO library_titles(key,data,local) VALUES('series','{"name":"Manual","kind":"anime","manual":true,"providerId":21,"description":null}','{}');
      INSERT INTO library_seasons VALUES('series',2,'{"name":"Second","kind":"anime","providerId":22,"description":null}');`);
    for (let i = 0; i < 2; i++) {
      const home = open();
      try {
        const ready = new Promise<void>((resolve) => {
          idle = resolve;
        });
        home.add([folder]);
        await ready;
        if (i === 0) {
          assert.equal(batches.length, 1);
          const retry = new Promise<void>((resolve) => {
            idle = resolve;
          });
          home.scan();
          await retry;
        }
        assert.equal(show?.details?.episodesTotal, 12);
        assert.equal(show?.details?.description, 'Plot 21');
        assert.equal(show?.details?.manual, true);
        assert.equal(show?.seasons?.[2]?.description, 'Plot 22');
      } finally {
        home.close();
      }
    }
    assert.deepEqual(batches, [
      [21, 22],
      [21, 22],
    ]);
    assert.equal(searches, 0);
  } finally {
    db.close();
    await rm(dir, { recursive: true, force: true });
  }
});
