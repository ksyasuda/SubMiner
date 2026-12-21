import assert from 'node:assert/strict';
import test from 'node:test';
import { mkdtempSync, rmSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { Database } from './sqlite';
import { catalogVersion } from './library-schema';
import { ensureSchema } from './storage';
import { SCHEMA_VERSION } from './types';
import { mergeAnimeRecords } from './anime-merge';
import {
  getSeason,
  publishHome,
  publishStats,
  readPoster,
  reconcileLibrary,
  storePoster,
} from './library-catalog';
import { deleteAnime, upsertCoverArt } from './query-maintenance';

test('deleting Stats entries prunes unowned matches and retains indexed matches and release years', () => {
  const db = new Database(':memory:');
  try {
    ensureSchema(db);
    db.exec(`INSERT INTO imm_anime(anime_id,normalized_title_key,canonical_title,anilist_id) VALUES
      (1,'one','One',100),(2,'two','Two',200);
      INSERT INTO imm_videos(video_id,video_key,anime_id,canonical_title,source_type,source_path,duration_ms)
        VALUES (1,'a',1,'One',1,'/one',100),(2,'b',2,'Two',1,'/two',100);
      INSERT INTO home_files(key,title,path) VALUES('two','Two','/two');
      INSERT INTO library_titles(key,data,local) VALUES('two','{"providerId":200,"year":2022,"description":"Legacy plot","format":"TV"}','{}');`);
    reconcileLibrary(db);
    upsertCoverArt(db, 1, {
      anilistId: 100,
      coverUrl: 'https://example.org/one.jpg',
      coverBlob: Buffer.from([1, 2]),
      titleEnglish: 'One',
      titleRomaji: null,
      episodesTotal: 1,
    });
    publishStats(db, 1, true);
    publishStats(db, 2, true);
    assert.ok(db.prepare('SELECT 1 FROM library_posters').get());
    deleteAnime(db, 1);
    deleteAnime(db, 2);
    assert.ok(!db.prepare("SELECT 1 FROM library_titles WHERE key='one'").get());
    assert.ok(!db.prepare('SELECT 1 FROM library_posters').get());
    assert.ok(!db.prepare('SELECT 1 FROM imm_cover_art_blobs').get());
    assert.ok(
      db
        .prepare(
          `SELECT 1 FROM library_titles WHERE key='two' AND json_extract(data,'$.year')=2022
           AND json_extract(data,'$.description')='Legacy plot' AND json_extract(data,'$.format')='TV'
           AND json_extract(data,'$.kind')='anime'`,
        )
        .get(),
    );
  } finally {
    db.close();
  }
});

test('deleting the last owner of a season releases only that season and its cover', () => {
  const db = new Database(':memory:');
  try {
    ensureSchema(db);
    db.exec(`INSERT INTO imm_anime(anime_id,normalized_title_key,canonical_title,anilist_id)
      VALUES (2,'show season 2','Show Season 2',202);
      INSERT INTO imm_videos(video_id,video_key,anime_id,canonical_title,source_type,duration_ms)
        VALUES (2,'v2',2,'Show',1,100);
      INSERT INTO home_files(key,title,path,season) VALUES('show','Show','/one',NULL),('show','Show','/three',3);
      INSERT INTO library_bindings VALUES(2,'show',2,0);
      INSERT INTO library_titles(key,data,local) VALUES('show','null','{}');
      INSERT INTO library_seasons VALUES ('show',1,'{"providerId":101}'),
        ('show',2,'{"providerId":202,"poster":"two.jpg"}'),
        ('show',3,'{"providerId":303}');`);
    storePoster(db, 'two.jpg', Buffer.from([1, 2]));
    deleteAnime(db, 2);
    assert.equal(getSeason(db, 'show', 1)?.providerId, 101);
    assert.equal(getSeason(db, 'show', 2), null);
    assert.equal(getSeason(db, 'show', 3)?.providerId, 303);
    assert.ok(!db.prepare('SELECT 1 FROM imm_cover_art_blobs').get());
  } finally {
    db.close();
  }
});

test('a conflicting Home match does not block upgrade or take an existing Stats ID', () => {
  const db = new Database(':memory:');
  try {
    ensureSchema(db);
    const remote = {
      kind: 'anime' as const,
      name: 'Frieren',
      format: 'TV',
      poster: null,
      description: null,
      manual: true,
      providerId: 154587,
    };
    db.prepare("INSERT INTO library_titles(key,data,local) VALUES('frieren',?,'{}')").run(
      JSON.stringify(remote),
    );
    db.exec(`UPDATE imm_schema_version SET schema_version=27;
      INSERT INTO imm_anime(anime_id,normalized_title_key,canonical_title,anilist_id)
        VALUES (1,'first','First',154587),(2,'frieren','Frieren',NULL);
      INSERT INTO imm_videos(video_id,video_key,anime_id,canonical_title,source_type,source_path,duration_ms)
        VALUES(1,'a',1,'First',1,'/first',100),(2,'b',2,'Frieren',1,'/frieren',100);`);
    ensureSchema(db);
    assert.ok(
      db.prepare('SELECT 1 FROM imm_schema_version WHERE schema_version=?').get(SCHEMA_VERSION),
    );
    assert.ok(db.prepare('SELECT 1 FROM imm_anime WHERE anime_id=2 AND anilist_id IS NULL').get());
    const info = { local: {}, remote, retryAt: null };
    publishHome(db, 'frieren', info);
    assert.throws(() => publishHome(db, 'frieren', info, undefined, 1), /another Stats entry/);
  } finally {
    db.close();
  }
});

test('merging a manually linked season preserves the target identity on rescan', () => {
  const db = new Database(':memory:');
  try {
    ensureSchema(db);
    db.exec(`INSERT INTO imm_anime(anime_id,normalized_title_key,canonical_title,anilist_id)
        VALUES (1,'show','Show',100),(2,'show season 2','Show Season 2',200);
      INSERT INTO imm_videos(video_id,video_key,anime_id,canonical_title,source_type,source_path,duration_ms)
        VALUES(1,'second',2,'Show Season 2',1,'/second',100),(2,'first',1,'Show',1,'/first',100);
      INSERT INTO home_files(key,title,path,season,episode)
        VALUES('show','Show','/second',2,1),('show','Show','/first',1,1);`);
    // Only the source has a catalog binding before the merge.
    publishStats(db, 2, true);
    mergeAnimeRecords(db, 1, [2]);
    reconcileLibrary(db);
    assert.ok(
      db
        .prepare(
          "SELECT 1 FROM imm_anime JOIN library_bindings USING(anime_id) WHERE anime_id=1 AND anilist_id=100 AND key='show' AND season=1",
        )
        .get(),
    );
    assert.equal(getSeason(db, 'show', 2)?.providerId, 200);
  } finally {
    db.close();
  }
});

test('reconciliation follows season edits and merges preserve catalog descriptions', () => {
  const db = new Database(':memory:');
  try {
    ensureSchema(db);
    db.exec(`INSERT INTO imm_anime(anime_id,normalized_title_key,canonical_title,anilist_id,description) VALUES
        (1,'a','A',99,'First'), (2,'b','B',123,'Plot');
      INSERT INTO imm_videos(video_id,video_key,anime_id,canonical_title,source_type,source_path,duration_ms)
        VALUES (1,'a',1,'A',1,'/a',100),(2,'b',2,'B',1,'/b',100),
          (3,'synced',1,'A',1,'/remote/a',100);
      INSERT INTO home_files(key,title,path,season,episode) VALUES('a','A','/a',1,1);`);
    reconcileLibrary(db);
    db.exec("UPDATE home_files SET key='renamed', season=2");
    reconcileLibrary(db);
    assert.ok(
      db
        .prepare("SELECT 1 FROM library_bindings WHERE anime_id=1 AND key='renamed' AND season=2")
        .get(),
    );
    assert.equal(getSeason(db, 'renamed', 2), null);
    assert.ok(db.prepare('SELECT 1 FROM imm_anime WHERE anime_id=1 AND anilist_id IS NULL').get());
    mergeAnimeRecords(db, 1, [2]);
    assert.ok(
      db
        .prepare("SELECT 1 FROM library_descriptions WHERE anime_id=1 AND description='Plot'")
        .get(),
    );
    assert.equal(db.prepare('SELECT 1 FROM library_bindings WHERE anime_id=2').get(), undefined);
  } finally {
    db.close();
  }
});

test('v27 upgrade preserves distinct titles, unlinked season metadata, per-episode art and watch history', () => {
  const db = new Database(':memory:');
  try {
    ensureSchema(db);
    db.exec(`DROP VIEW library_descriptions;
      DROP TABLE imm_watching_dismissals; DROP TABLE library_episode_titles;
      DROP TABLE library_bindings; DROP TABLE library_posters; DROP TABLE library_titles;
      DROP TABLE library_seasons; DROP TABLE library_revision;
      DROP TABLE home_files; DROP TABLE home_folders; DROP TABLE home_preferences; DROP TABLE home_devices;
      UPDATE imm_schema_version SET schema_version=27;
      INSERT INTO imm_anime(anime_id,normalized_title_key,canonical_title,anilist_id,description) VALUES
        (1,'show','Show',101,'Series'),
        (2,'show season 2','Show Season 2',NULL,'Second season'),
        (3,'show:sync:1','Show',202,'Remake');
      INSERT INTO imm_videos(video_id,video_key,anime_id,canonical_title,source_type,duration_ms,parsed_title,parsed_season)
        VALUES (1,'a',1,'Show',1,100,'Show',1),(2,'b',2,'Show',1,100,'Show',2),(3,'c',3,'Show',1,100,'Show',1);
      INSERT INTO imm_sessions(session_uuid,video_id,started_at_ms,status,active_watched_ms)
        VALUES ('session',2,'123',1,99);`);
    upsertCoverArt(db, 2, {
      anilistId: 303,
      coverUrl: 'episode.jpg',
      coverBlob: Buffer.from([1, 2]),
      titleEnglish: 'Episode',
      titleRomaji: null,
      episodesTotal: 12,
    });

    ensureSchema(db);
    ensureSchema(db);
    assert.ok(
      db.prepare('SELECT 1 FROM imm_schema_version WHERE schema_version=?').get(SCHEMA_VERSION),
    );
    assert.deepEqual(db.prepare('SELECT * FROM imm_watching_dismissals').all(), []);
    assert.deepEqual(db.prepare('SELECT * FROM library_episode_titles').all(), []);
    assert.ok(
      db
        .prepare("SELECT 1 FROM imm_sessions WHERE session_uuid='session' AND active_watched_ms=99")
        .get(),
    );
    const rows = db
      .prepare('SELECT description FROM library_descriptions ORDER BY anime_id')
      .all() as { description: string }[];
    assert.deepEqual(
      rows.map((row) => row.description),
      ['Series', 'Second season', 'Remake'],
    );
    assert.equal(getSeason(db, 'show', 2)?.poster, 'episode.jpg');
    storePoster(db, 'local:poster', Buffer.from([3, 4]));
    publishHome(db, 'show', { local: { poster: 'local:poster' }, remote: null, retryAt: null });
    assert.ok(
      db
        .prepare(
          "SELECT 1 FROM imm_media_art WHERE video_id=2 AND anilist_id=303 AND cover_url='episode.jpg' AND episodes_total=12",
        )
        .get(),
    );
  } finally {
    db.close();
  }
});

test('a late Home import publishes unbound titles and preserves newer artwork', () => {
  const dir = mkdtempSync(join(tmpdir(), 'late-home-'));
  const file = join(dir, 'home.sqlite');
  const db = new Database(':memory:');
  try {
    ensureSchema(db);
    storePoster(db, 'cover', Buffer.from([2]));
    const version = catalogVersion(db);
    const home = new Database(file);
    home.exec(`CREATE TABLE metadata(key TEXT PRIMARY KEY,data TEXT,expires INTEGER,poster BLOB);
      INSERT INTO metadata VALUES('show','{"poster":"cover"}',0,X'01');`);
    home.close();
    ensureSchema(db, file);
    assert.ok(catalogVersion(db) > version);
    assert.deepEqual(readPoster(db, 'cover'), Buffer.from([2]));
  } finally {
    db.close();
    rmSync(dir, { recursive: true, force: true });
  }
});

test('failed upgrade commit leaves the old Home cache and unversioned catalog retryable', () => {
  const dir = mkdtempSync(join(tmpdir(), 'library-upgrade-'));
  const file = join(dir, 'home.sqlite');
  const db = new Database(':memory:');
  try {
    const home = new Database(file);
    home.exec(`CREATE TABLE metadata(key TEXT PRIMARY KEY,data TEXT,expires INTEGER,local TEXT);
      INSERT INTO metadata VALUES('other','{"manual":true,"providerId":99}',0,NULL),('empty','{"providerId":42}',0,'{"name":"Name"}');`);
    home.close();
    ensureSchema(db);
    db.exec(`UPDATE imm_schema_version SET schema_version=1;
      ALTER TABLE imm_videos ADD COLUMN created_at_ms INTEGER;
      ALTER TABLE imm_sessions ADD COLUMN created_at_ms INTEGER;
      INSERT INTO library_titles(key,data,local) VALUES('empty','null','{}');
      INSERT INTO library_titles(key,data) VALUES('show','{"manual":true,"providerId":11}');
      CREATE TRIGGER fail_upgrade BEFORE INSERT ON imm_schema_version WHEN NEW.schema_version=${SCHEMA_VERSION}
        BEGIN SELECT RAISE(ABORT,'interrupted upgrade'); END;`);
    assert.throws(() => ensureSchema(db, file), /interrupted upgrade/);
    assert.ok(
      db.prepare("SELECT 1 FROM pragma_table_info('imm_videos') WHERE name='created_at_ms'").get(),
    );
    assert.equal(db.prepare("SELECT 1 FROM library_titles WHERE key='other'").get(), undefined);
    assert.equal(
      db.prepare('SELECT 1 FROM imm_schema_version WHERE schema_version=?').get(SCHEMA_VERSION),
      undefined,
    );
    db.exec('DROP TRIGGER fail_upgrade');
    ensureSchema(db, file);
    ensureSchema(db, file);
    const choices = db
      .prepare("SELECT json_extract(data,'$.providerId') AS id FROM library_titles ORDER BY key")
      .all() as { id: number }[];
    assert.deepEqual(
      choices.map((row) => row.id),
      [42, 99, 11],
    );
    assert.ok(
      db.prepare('SELECT 1 FROM imm_schema_version WHERE schema_version=?').get(SCHEMA_VERSION),
    );
  } finally {
    db.close();
    rmSync(dir, { recursive: true, force: true });
  }
});

test('an early v28 profile gains the episode cache once without rebuilding the catalog', () => {
  const db = new Database(':memory:');
  try {
    ensureSchema(db);
    const pathIndex = () =>
      !!db
        .prepare("SELECT 1 FROM sqlite_master WHERE type='index' AND name='home_path_nocase'")
        .get();
    assert.equal(pathIndex(), process.platform === 'win32');
    db.exec(
      `UPDATE imm_schema_version SET schema_version=28;
       ALTER TABLE imm_videos DROP COLUMN watched_updated_at_ms;
       ALTER TABLE imm_videos DROP COLUMN legacy_first_watched_ms;
       INSERT INTO imm_videos(video_key,canonical_title,source_type,duration_ms,watched)
         VALUES('video','Episode',1,1200000,1);
       DROP INDEX IF EXISTS home_path_nocase; DROP TABLE library_episode_titles;
       INSERT INTO library_titles(key,data) VALUES ('existing','null')`,
    );
    ensureSchema(db);
    assert.ok(
      db
        .prepare(
          'SELECT 1 FROM imm_videos WHERE watched=1 AND watched_updated_at_ms IS NULL AND legacy_first_watched_ms IS NULL',
        )
        .get(),
    );
    assert.equal(pathIndex(), process.platform === 'win32');
    db.exec("INSERT INTO library_episode_titles VALUES('existing',2,'{}')");
    ensureSchema(db);
    assert.ok(
      db
        .prepare(
          "SELECT 1 FROM library_titles JOIN library_episode_titles USING(key) WHERE key='existing'",
        )
        .get(),
    );
    assert.equal(
      (db.prepare('SELECT MAX(schema_version) AS v FROM imm_schema_version').get() as { v: number })
        .v,
      SCHEMA_VERSION,
    );
  } finally {
    db.close();
  }
});
