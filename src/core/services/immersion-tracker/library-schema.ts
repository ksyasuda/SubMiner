import type { DatabaseSync } from './sqlite';

// mpv may report a different drive-letter case or slash style from the Windows picker.
// Normalize only the lookup side so the indexed Home path remains usable.
export function libraryPathMatch(source: 'v.source_path' | '?') {
  return process.platform === 'win32'
    ? `f.path = replace(${source}, '/', char(92)) COLLATE NOCASE`
    : `f.path = ${source}`;
}
export const libraryFileMatch = libraryPathMatch('v.source_path');

export const HOME_PATH_INDEX =
  process.platform === 'win32'
    ? 'CREATE INDEX IF NOT EXISTS home_path_nocase ON home_files(path COLLATE NOCASE);'
    : '';

// Keep one decision per normalized series key. Undo must survive a stale snapshot,
// and the playback session can expire independently of this record.
export const WATCHING_DISMISSALS_SCHEMA = `
  CREATE TABLE IF NOT EXISTS imm_watching_dismissals(
    show_key TEXT PRIMARY KEY,
    session_uuid TEXT NOT NULL,
    started_at_ms INTEGER NOT NULL,
    dismissed INTEGER NOT NULL CHECK(dismissed IN (0,1)),
    updated_at_ms INTEGER NOT NULL
  ) WITHOUT ROWID;`;

// One compact record per local season. Only missing local titles are stored.
export const EPISODE_TITLES_SCHEMA = `
  CREATE TABLE IF NOT EXISTS library_episode_titles(
    key TEXT NOT NULL, season INTEGER NOT NULL, data TEXT NOT NULL,
    PRIMARY KEY(key, season)
  ) WITHOUT ROWID;`;

export function ensureLibrarySchema(db: DatabaseSync) {
  db.exec(`
    ${WATCHING_DISMISSALS_SCHEMA}
    ${EPISODE_TITLES_SCHEMA}
    CREATE TABLE IF NOT EXISTS home_devices(path TEXT PRIMARY KEY,device TEXT);
    CREATE TABLE IF NOT EXISTS home_preferences(online INTEGER);
    CREATE TABLE IF NOT EXISTS home_folders(path TEXT PRIMARY KEY);
    CREATE TABLE IF NOT EXISTS home_files(path TEXT PRIMARY KEY, title TEXT, season INTEGER, episode INTEGER, key TEXT, label TEXT, stamp TEXT) WITHOUT ROWID;
    ${HOME_PATH_INDEX}
    CREATE INDEX IF NOT EXISTS home_series ON home_files(key);
    CREATE TABLE IF NOT EXISTS library_titles(key TEXT PRIMARY KEY, data TEXT, retryAt INTEGER, local TEXT) WITHOUT ROWID;
    CREATE TABLE IF NOT EXISTS library_seasons(key TEXT,season INTEGER,data TEXT,PRIMARY KEY(key,season)) WITHOUT ROWID;
    CREATE TABLE IF NOT EXISTS library_posters(url TEXT PRIMARY KEY, hash TEXT NOT NULL) WITHOUT ROWID;
    CREATE INDEX IF NOT EXISTS library_poster_hash ON library_posters(hash);
    CREATE TABLE IF NOT EXISTS library_bindings(anime_id INTEGER PRIMARY KEY,key TEXT NOT NULL,season INTEGER NOT NULL,manual INTEGER NOT NULL DEFAULT 0);
    CREATE INDEX IF NOT EXISTS library_binding_series ON library_bindings(key,season);
    CREATE VIEW IF NOT EXISTS library_descriptions AS
      SELECT b.anime_id,
        CASE WHEN s.data IS NOT NULL THEN json_extract(s.data,'$.name')
          WHEN b.season>1 THEN NULL
          WHEN json_extract(t.data,'$.manual') THEN json_extract(t.data,'$.name')
          ELSE COALESCE(json_extract(t.local,'$.name'),json_extract(t.data,'$.name')) END AS name,
        CASE WHEN s.data IS NOT NULL THEN json_extract(s.data,'$.description')
        WHEN json_extract(t.data,'$.manual') THEN json_extract(t.data,'$.description')
        ELSE COALESCE(json_extract(t.local,'$.description'),json_extract(t.data,'$.description')) END AS description
      FROM library_bindings b JOIN library_titles t ON t.key=b.key LEFT JOIN library_seasons s ON s.key=b.key AND s.season=b.season;
    CREATE TABLE IF NOT EXISTS library_revision(id INTEGER PRIMARY KEY,version INTEGER NOT NULL);
    INSERT OR IGNORE INTO library_revision VALUES(1,0);
  `);
}

// The description view can fall back to season one for display. Only transfer
// metadata belonging to the season being persisted.
export const catalogDescription = `(SELECT NULLIF(TRIM(d.description), '') FROM library_descriptions d
  JOIN library_bindings b ON b.anime_id=d.anime_id
  WHERE d.anime_id=imm_anime.anime_id AND (b.season=1 OR EXISTS (
    SELECT 1 FROM library_seasons s WHERE s.key=b.key AND s.season=b.season)))`;

export function catalogVersion(db: DatabaseSync) {
  return (
    db.prepare('SELECT version FROM library_revision WHERE id=1').get() as { version: number }
  ).version;
}

export function catalogChanged(db: DatabaseSync) {
  db.exec('UPDATE library_revision SET version=version+1 WHERE id=1');
}

// Run inside the writer transaction so a shared title or cover cannot be
// removed between checking references and deleting its last owner.
export function pruneLibraryEntries(db: DatabaseSync) {
  db.exec(`DELETE FROM library_titles WHERE key NOT IN (SELECT key FROM home_files UNION SELECT key FROM library_bindings);
        DELETE FROM library_seasons AS s WHERE NOT EXISTS (
          SELECT 1 FROM home_files f WHERE f.key=s.key AND COALESCE(f.season,1)=s.season
        ) AND NOT EXISTS (
          SELECT 1 FROM library_bindings b WHERE b.key=s.key AND b.season=s.season
        );
        DELETE FROM library_episode_titles AS t WHERE NOT EXISTS (
          SELECT 1 FROM home_files f WHERE f.key=t.key AND COALESCE(f.season,1)=t.season
        );`);
}

export function pruneLibraryPosters(db: DatabaseSync) {
  const tracked = !!db.prepare("SELECT 1 FROM sqlite_master WHERE name='imm_media_art'").get();
  const unused = db
    .prepare(
      `DELETE FROM library_posters WHERE url NOT IN (
        SELECT json_extract(data,'$.poster') FROM library_titles WHERE json_extract(data,'$.poster') IS NOT NULL
        UNION SELECT json_extract(local,'$.poster') FROM library_titles WHERE json_extract(local,'$.poster') IS NOT NULL
        UNION SELECT value FROM library_titles,json_each(local,'$.seasonPosters') WHERE value IS NOT NULL
        UNION SELECT json_extract(data,'$.poster') FROM library_seasons WHERE json_extract(data,'$.poster') IS NOT NULL
      ) RETURNING hash`,
    )
    .all() as { hash: string }[];
  const remove = db.prepare(`DELETE FROM imm_cover_art_blobs WHERE blob_hash=?
        AND NOT EXISTS (SELECT 1 FROM library_posters WHERE hash=blob_hash)
        ${tracked ? 'AND NOT EXISTS (SELECT 1 FROM imm_media_art WHERE cover_blob_hash=blob_hash)' : ''}`);
  for (const { hash } of unused) remove.run(hash);
}

export function pruneLibrary(db: DatabaseSync) {
  pruneLibraryEntries(db);
  pruneLibraryPosters(db);
}
