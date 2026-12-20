import assert from 'node:assert/strict';
import { mkdtempSync, rmSync, readFileSync, readdirSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import test from 'node:test';
import { Database } from '../../core/services/immersion-tracker/sqlite';
import { ImmersionTrackerService } from '../../core/services/immersion-tracker-service';
import { pruneRawRetention } from '../../core/services/immersion-tracker/maintenance';
import {
  deleteAnime,
  upsertCoverArt,
} from '../../core/services/immersion-tracker/query-maintenance';
import { ensureSchema } from '../../core/services/immersion-tracker/storage';
import { mergeSnapshotIntoDb } from '../../core/services/stats-sync/merge';
import { createDbSnapshot } from '../../core/services/stats-sync/shared';
import type { Show } from '../../home/types';
import { openLibraryStore } from './library-store';
import { playbackTargets } from './watching';

function device(file: string, path: string) {
  const db = new Database(file);
  ensureSchema(db);
  db.prepare(
    "INSERT INTO home_files(key,title,path,season,episode) VALUES('show','Show',?,1,1)",
  ).run(path);
  db.prepare(
    `INSERT INTO imm_videos(video_id,video_key,source_type,source_path,canonical_title,parsed_title,parsed_season,parsed_episode,duration_ms)
    VALUES(1,?,1,?,'Pilot','Show',1,1,1200000)`,
  ).run('local:' + path, path);
  const record =
    db.prepare(`INSERT INTO imm_sessions(session_uuid,video_id,started_at_ms,ended_at_ms,status,ended_media_ms)
    VALUES(?,1,?,?,2,?)`);
  const show: Show = {
    key: 'show',
    title: 'Show',
    episodes: [{ path, season: 1, episode: 1, category: 'episode' }],
  };
  const shows = new Map([[show.key, show]]);
  const store = openLibraryStore(file);
  return {
    db,
    store,
    file,
    play(session: string, time: number, position: number) {
      record.run(session, time, time + position, position);
    },
    shows,
    items: () => playbackTargets(shows, store.history(shows)).filter((item) => !item.dismissed),
    close() {
      store.close();
      db.close();
    },
  };
}

test('a failed strip leaves the last published snapshot intact and no staged copy', () => {
  const dir = mkdtempSync(join(tmpdir(), 'home-private-'));
  const source = device(join(dir, 'source.sqlite'), '/private/01.mkv');
  const snapshot = join(dir, 'published.sqlite');
  try {
    createDbSnapshot(source.file, snapshot);
    const previous = readFileSync(snapshot);
    source.db.exec(`DROP VIEW library_descriptions;
      CREATE VIEW library_descriptions AS SELECT * FROM missing_table;`);
    assert.throws(() => createDbSnapshot(source.file, snapshot), /missing_table/);
    assert.ok(readFileSync(snapshot).equals(previous));
    assert.ok(!readdirSync(dir).some((name) => name.startsWith('.snapshot-')));
  } finally {
    source.close();
    rmSync(dir, { recursive: true, force: true });
  }
});

test('sync keeps a local catalog description ahead of remote Stats metadata', () => {
  const dir = mkdtempSync(join(tmpdir(), 'home-description-'));
  const local = device(join(dir, 'local.sqlite'), '/Show/01.mkv');
  const remote = device(join(dir, 'remote.sqlite'), '/Show/01.mkv');
  const snapshot = join(dir, 'snapshot.sqlite');
  try {
    for (const { db } of [local, remote]) {
      db.exec(`INSERT INTO imm_anime(anime_id,normalized_title_key,canonical_title,anilist_id) VALUES(1,'show','Show',5);
        UPDATE imm_videos SET anime_id=1`);
    }
    remote.db.exec("UPDATE imm_anime SET description='Remote'");
    createDbSnapshot(remote.file, snapshot);
    local.db.exec(`INSERT INTO library_bindings VALUES(1,'show',1,1);
      INSERT INTO library_titles(key,data,local) VALUES('show','{"manual":true,"providerId":5,"description":"Manual"}','{"description":"Local"}')`);
    mergeSnapshotIntoDb(local.file, snapshot);
    const row = local.db
      .prepare(
        'SELECT a.description inline, d.description catalog FROM imm_anime a JOIN library_descriptions d USING(anime_id)',
      )
      .get() as { inline: string | null; catalog: string };
    assert.equal(row.inline, null);
    assert.equal(row.catalog, 'Manual');
    local.db.exec(`UPDATE library_titles SET data=json_set(data,'$.description','')`);
    mergeSnapshotIntoDb(local.file, snapshot);
    const filled = local.db.prepare('SELECT description FROM imm_anime').get() as {
      description: string;
    };
    assert.equal(filled.description, 'Remote');
  } finally {
    local.close();
    remote.close();
    rmSync(dir, { recursive: true, force: true });
  }
});

test('a Home-only manual match invalidates an older scan before the first watch', () => {
  const store = openLibraryStore(':memory:');
  try {
    const version = store.version();
    const info = { local: {}, remote: null, retryAt: null };
    store.saveInfo(
      'show',
      {
        ...info,
        remote: {
          kind: 'anime',
          name: 'Selected',
          providerId: 42,
          manual: true,
          format: 'TV',
          poster: null,
          description: null,
        },
      },
      version,
      true,
    );
    assert.equal(
      store.commit(new Map(), new Map(), new Map([['show', info]]), version, new Set()),
      null,
    );
    assert.equal(store.metadata().get('show')?.remote?.providerId, 42);
  } finally {
    store.close();
  }
});

test('sync publishes a newly matched title to an existing Home binding and keeps the plot on rescan', () => {
  const dir = mkdtempSync(join(tmpdir(), 'home-match-'));
  const local = device(join(dir, 'local.sqlite'), '/Show/01.mkv');
  const remote = device(join(dir, 'remote.sqlite'), '/Show/01.mkv');
  const snapshot = join(dir, 'snapshot.sqlite');
  try {
    for (const { db } of [local, remote])
      db.exec(`INSERT INTO imm_anime(anime_id,normalized_title_key,canonical_title)
        VALUES(1,'show','Show'); UPDATE imm_videos SET anime_id=1`);
    local.db.exec(`INSERT INTO library_bindings VALUES(1,'show',1,0);
      INSERT INTO library_titles(key,data,local) VALUES('show','null','{}')`);
    remote.db.exec(
      "UPDATE imm_anime SET anilist_id=32,description='Synced plot',episodes_total=12",
    );
    createDbSnapshot(remote.file, snapshot);
    const version = local.store.version();
    mergeSnapshotIntoDb(local.file, snapshot);
    assert.ok(local.store.version() > version);
    const info = local.store.metadata().get('show')!;
    assert.equal(info.remote?.providerId, 32);
    assert.equal(info.remote?.episodesTotal, 12);
    local.store.saveInfo('show', info);
    assert.ok(
      local.db.prepare("SELECT 1 FROM library_descriptions WHERE description='Synced plot'").get(),
    );
  } finally {
    local.close();
    remote.close();
    rmSync(dir, { recursive: true, force: true });
  }
});

test('sync binds locally unwatched shows and preserves provider artwork behind local posters', () => {
  const dir = mkdtempSync(join(tmpdir(), 'home-sync-art-'));
  const local = device(join(dir, 'local.sqlite'), '/Show/01.mkv');
  const remote = device(join(dir, 'remote.sqlite'), '/Show/01.mkv');
  try {
    local.db.exec(
      "DELETE FROM imm_videos; INSERT INTO library_titles(key,data,local) VALUES('show','null','{}')",
    );
    remote.db
      .exec(`INSERT INTO imm_anime(anime_id,normalized_title_key,canonical_title,anilist_id,description)
      VALUES(1,'show','Show',5,'Synced'); UPDATE imm_videos SET anime_id=1`);
    const version = local.store.version();
    const first = join(dir, 'first.sqlite');
    createDbSnapshot(remote.file, first);
    mergeSnapshotIntoDb(local.file, first);
    assert.ok(local.store.version() > version);
    assert.equal(local.store.metadata().get('show')?.remote?.providerId, 5);
    const art = { anilistId: 5, titleEnglish: 'Show', titleRomaji: null, episodesTotal: 12 };
    const video = local.db
      .prepare("SELECT video_id FROM imm_videos WHERE source_path='/Show/01.mkv'")
      .get() as { video_id: number };
    upsertCoverArt(local.db, video.video_id, {
      ...art,
      coverUrl: 'local:first',
      coverBlob: Buffer.from([255, 216, 255, 1]),
    });
    remote.db
      .exec(`INSERT INTO imm_videos(video_id,video_key,source_type,source_path,canonical_title,parsed_title,parsed_season,parsed_episode,anime_id,duration_ms)
      VALUES(2,'local:/Show/02.mkv',1,'/Show/02.mkv','Second','Show',1,2,1,1200000)`);
    const coverUrl = 'https://images.test/show.jpg';
    upsertCoverArt(remote.db, 2, { ...art, coverUrl, coverBlob: Buffer.from([255, 216, 255, 2]) });
    const second = join(dir, 'second.sqlite');
    createDbSnapshot(remote.file, second);
    mergeSnapshotIntoDb(local.file, second);
    assert.equal(local.store.metadata().get('show')?.remote?.poster, coverUrl);
    assert.equal(local.store.poster(coverUrl), 'data:image/jpeg;base64,/9j/Ag==');
    deleteAnime(local.db, 1);
    assert.equal(local.db.prepare('SELECT 1 FROM library_bindings').get(), undefined);
  } finally {
    local.close();
    remote.close();
    rmSync(dir, { recursive: true, force: true });
  }
});

test('Home advances after a resumed completion and syncs later rewatches after retention', async () => {
  const dir = mkdtempSync(join(tmpdir(), 'home-completion-'));
  const path = join(dir, 'Show S01E01.mkv');
  const desktop = device(join(dir, 'desktop.sqlite'), path);
  const laptop = device(join(dir, 'laptop.sqlite'), path);
  const tracker = new ImmersionTrackerService({ dbPath: desktop.file });
  const previousTime = globalThis.__subminerTestNowMs;
  let time = Date.now();
  const play = async (positions: number[], mark = false) => {
    time += 2000000;
    globalThis.__subminerTestNowMs = time;
    tracker.handleMediaChange(path, 'Show S01E01');
    tracker.recordMediaDuration(1200);
    for (const position of positions) {
      globalThis.__subminerTestNowMs = ++time;
      tracker.recordPlaybackPosition(position);
    }
    if (mark) assert.equal(await tracker.markActiveVideoWatched(), true);
    tracker.handleMediaChange(null, null);
    await new Promise<void>((resolve) => setImmediate(resolve));
  };
  const snapshot = join(dir, 'snapshot.sqlite');
  const sync = () => {
    createDbSnapshot(desktop.file, snapshot);
    mergeSnapshotIntoDb(laptop.file, snapshot);
  };
  try {
    for (const peer of [desktop, laptop]) {
      peer.shows
        .get('show')!
        .episodes.push({ path: '02.mkv', season: 1, episode: 2, category: 'episode' });
    }
    await play([0, 300]);
    await play([300, 600], true);
    assert.equal(desktop.items()[0]?.episode, 2);
    await play([0, 400]);
    assert.equal(desktop.items()[0]?.start, 400);
    const result = pruneRawRetention(desktop.db, time, {
      eventsRetentionMs: 1000,
      telemetryRetentionMs: 1000,
      sessionsRetentionMs: 1000,
    });
    assert.equal(result.deletedEndedSessions, 2);
    laptop.db.exec('DELETE FROM imm_videos');
    sync();
    assert.equal(laptop.items()[0]?.start, 400);
    const rewatch = desktop.items()[0]?.session;
    await play([0, 0.5]);
    assert.equal(desktop.items()[0]?.session, rewatch);
    assert.equal(desktop.items()[0]?.start, 400);
    const stale = join(dir, 'stale.sqlite');
    createDbSnapshot(laptop.file, stale);
    await play([400, 1030, 1000]);
    assert.equal(desktop.items()[0]?.episode, 2);
    sync();
    assert.equal(laptop.items()[0]?.episode, 2);
    mergeSnapshotIntoDb(laptop.file, stale);
    assert.equal(laptop.items()[0]?.episode, 2);
    globalThis.__subminerTestNowMs = ++time;
    await tracker.setVideoWatched(1, false);
    sync();
    mergeSnapshotIntoDb(laptop.file, stale);
    assert.equal(laptop.items()[0]?.start, 1000);
    await play([0], true);
    assert.equal(desktop.items()[0]?.episode, 2);
  } finally {
    globalThis.__subminerTestNowMs = previousTime;
    tracker.destroy();
    desktop.close();
    laptop.close();
    rmSync(dir, { recursive: true, force: true });
  }
});

test('legacy rewatches resume after pruning and sync until they reach the threshold again', () => {
  const dir = mkdtempSync(join(tmpdir(), 'home-rewatch-'));
  const desktop = device(join(dir, 'desktop.sqlite'), '/Show/01.mkv');
  const laptop = device(join(dir, 'laptop.sqlite'), '/Show/01.mkv');
  try {
    desktop.shows
      .get('show')!
      .episodes.push({ path: '/Show/02.mkv', season: 1, episode: 2, category: 'episode' });
    desktop.play('first', 1700000000000, 1200000);
    desktop.db.exec('UPDATE imm_videos SET watched=1');
    desktop.play('again', 1700100000000, 300000);
    assert.equal(desktop.items()[0]?.episode, 1);
    assert.equal(desktop.items()[0]?.start, 300);
    desktop.db.exec(`DELETE FROM imm_sessions WHERE session_uuid='first';
      INSERT INTO imm_lifetime_media(video_id,total_sessions,completed,first_watched_ms)
      VALUES(1,2,1,1700000000000)`);
    assert.equal(desktop.items()[0]?.start, 300);
    const snapshot = join(dir, 'pruned.sqlite');
    createDbSnapshot(desktop.file, snapshot);
    mergeSnapshotIntoDb(laptop.file, snapshot);
    assert.equal(laptop.items()[0]?.start, 300);
    desktop.db.exec("UPDATE imm_sessions SET ended_media_ms=1020000 WHERE session_uuid='again'");
    assert.equal(desktop.items()[0]?.episode, 2);
  } finally {
    desktop.close();
    laptop.close();
    rmSync(dir, { recursive: true, force: true });
  }
});

test('a legacy completion synced before the first local session still permits a rewatch', () => {
  const dir = mkdtempSync(join(tmpdir(), 'home-pruned-'));
  const source = device(join(dir, 'source.sqlite'), '/Show/01.mkv');
  const target = device(join(dir, 'target.sqlite'), '/Show/01.mkv');
  try {
    source.db.exec(`UPDATE imm_videos SET watched=1;
      INSERT INTO imm_lifetime_media(video_id,total_sessions,completed,first_watched_ms)
      VALUES(1,1,1,1700000000000)`);
    target.db.exec('DELETE FROM imm_videos');
    const snapshot = join(dir, 'snapshot.sqlite');
    createDbSnapshot(source.file, snapshot);
    mergeSnapshotIntoDb(target.file, snapshot);
    assert.equal(target.db.prepare('SELECT 1 FROM imm_lifetime_media').get(), undefined);
    assert.equal(target.items().length, 0);
    const video = target.db.prepare('SELECT video_id FROM imm_videos').get() as {
      video_id: number;
    };
    target.db
      .prepare(
        `INSERT INTO imm_sessions(session_uuid,video_id,started_at_ms,ended_at_ms,status,ended_media_ms)
      VALUES('again',?,1700100000000,1700100300000,2,300000)`,
      )
      .run(video.video_id);
    assert.equal(target.items()[0]?.start, 300);
    target.db
      .prepare('INSERT INTO imm_lifetime_media(video_id,total_sessions,completed) VALUES(?,1,1)')
      .run(video.video_id);
    mergeSnapshotIntoDb(target.file, snapshot);
    assert.equal(target.items()[0]?.start, 300);
  } finally {
    source.close();
    target.close();
    rmSync(dir, { recursive: true, force: true });
  }
});

test('next up skips a watched episode whose session was pruned', () => {
  const dir = mkdtempSync(join(tmpdir(), 'home-next-'));
  const desktop = device(join(dir, 'desktop.sqlite'), '/Show/01.mkv');
  try {
    const show = desktop.shows.get('show')!;
    show.episodes.push(
      { path: '/Show/02.mkv', season: 1, episode: 2, category: 'episode' },
      { path: '/Show/03.mkv', season: 1, episode: 3, category: 'episode' },
    );
    desktop.play('pilot', 1700000000000, 1200000);
    desktop.db.exec(`
      INSERT INTO home_files(key,title,path,season,episode) VALUES('show','Show','/Show/02.mkv',1,2);
      INSERT INTO imm_videos(video_key,source_type,source_path,canonical_title,duration_ms,watched)
      VALUES('local:/Show/02.mkv',1,'/Show/02.mkv','Second',1200000,1)`);
    assert.deepEqual(
      desktop.items().map(({ episode, session, start }) => [episode, session, start]),
      [[3, 'pilot', 0]],
    );
    desktop.db.exec('DELETE FROM imm_sessions');
    assert.deepEqual(desktop.items(), []);
  } finally {
    desktop.close();
    rmSync(dir, { recursive: true, force: true });
  }
});

test('pruning raw sessions does not make a watched show new or invent a resume point', () => {
  const dir = mkdtempSync(join(tmpdir(), 'home-retention-'));
  const desktop = device(join(dir, 'desktop.sqlite'), '/Show/01.mkv');
  try {
    desktop.play('old', 1700000000000, 2000);
    desktop.db.exec('UPDATE imm_videos SET watched=1; DELETE FROM imm_sessions');
    assert.deepEqual(desktop.store.history(desktop.shows), {
      started: new Set(['show']),
      progress: new Map([['/Show/01.mkv', 'completed']]),
      playback: [],
    });
    desktop.db.exec(
      'UPDATE imm_videos SET watched=0; INSERT INTO imm_lifetime_media(video_id,total_sessions) VALUES(1,1)',
    );
    const history = desktop.store.history(desktop.shows);
    assert.ok(history.started.has('show'));
    assert.equal(history.progress.size, 0);
  } finally {
    desktop.close();
    rmSync(dir, { recursive: true, force: true });
  }
});

test('synced dismissals and Undo survive stale snapshots and new playback maps to the local mount', () => {
  const dir = mkdtempSync(join(tmpdir(), 'watching-sync-'));
  const desktop = device(join(dir, 'desktop.sqlite'), '/nas/Show/01.mkv');
  const laptop = device(join(dir, 'laptop.sqlite'), 'D:\\Shows\\Show\\01.mkv');
  const hidden = join(dir, 'hidden.sqlite');
  const snapshot = join(dir, 'current.sqlite');
  try {
    laptop.play('old', 1700000000000, 2000);
    desktop.play('recent', 1700000100000, 6000);
    desktop.store.setDismissed('show', 'recent', true);
    createDbSnapshot(desktop.file, hidden);
    mergeSnapshotIntoDb(laptop.file, hidden);
    assert.deepEqual(laptop.items(), []);
    assert.deepEqual(laptop.store.history(laptop.shows).progress.get('D:\\Shows\\Show\\01.mkv'), {
      start: 6,
      duration: 1200,
    });
    desktop.store.setDismissed('show', 'recent', false);
    createDbSnapshot(desktop.file, snapshot);
    mergeSnapshotIntoDb(laptop.file, snapshot);
    mergeSnapshotIntoDb(laptop.file, hidden);
    assert.equal(laptop.items()[0]?.start, 6);
    assert.equal(laptop.items()[0]?.path, 'D:\\Shows\\Show\\01.mkv');
    laptop.store.setDismissed('show', 'recent', true);
    createDbSnapshot(laptop.file, snapshot);
    mergeSnapshotIntoDb(desktop.file, snapshot);
    assert.deepEqual(desktop.items(), []);
    laptop.play('again', 1700000200000, 23000);
    createDbSnapshot(laptop.file, snapshot);
    mergeSnapshotIntoDb(desktop.file, snapshot);
    mergeSnapshotIntoDb(desktop.file, hidden);
    assert.equal(desktop.items()[0]?.session, 'again');
    assert.equal(desktop.items()[0]?.path, '/nas/Show/01.mkv');
    assert.equal(desktop.items()[0]?.start, 23);
  } finally {
    desktop.close();
    laptop.close();
    rmSync(dir, { recursive: true, force: true });
  }
});

test('early v28 catalogs accept legacy dismissals once and an older snapshot cannot undo a decision', () => {
  const dir = mkdtempSync(join(tmpdir(), 'watching-upgrade-'));
  const local = device(join(dir, 'early.sqlite'), '/Show/1.mkv');
  try {
    local.play('existing', 1700000000000, 5000);
    local.db.exec('DROP TABLE imm_watching_dismissals');
    const snapshot = join(dir, 'old.sqlite');
    createDbSnapshot(local.file, snapshot);
    ensureSchema(local.db);
    assert.deepEqual(
      local.store.importDismissals([
        ['show', 'existing'],
        ['other', 'missing'],
      ]),
      ['show'],
    );
    mergeSnapshotIntoDb(local.file, snapshot);
    assert.deepEqual(local.items(), []);
    local.store.setDismissed('show', 'existing', false);
    local.store.importDismissals([['show', 'existing']]);
    assert.equal(local.items()[0]?.session, 'existing');
  } finally {
    local.close();
    rmSync(dir, { recursive: true, force: true });
  }
});
