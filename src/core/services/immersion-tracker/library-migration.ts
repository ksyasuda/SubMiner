import { existsSync, realpathSync } from 'node:fs';
import { bindWatched, reconcileLibrary, storePoster } from './library-catalog';
import {
  catalogChanged,
  ensureLibrarySchema,
  HOME_PATH_INDEX,
  EPISODE_TITLES_SCHEMA,
  WATCHING_DISMISSALS_SCHEMA,
} from './library-schema';
import { Database, type DatabaseSync } from './sqlite';

function columns(db: DatabaseSync, table: string) {
  const rows = db.prepare('SELECT name FROM pragma_table_info(?)').all(table) as { name: string }[];
  return new Set(rows.map((row) => row.name));
}

function legacySource(db: DatabaseSync, file?: string) {
  if (!file || !existsSync(file)) return null;
  const main = db.prepare("SELECT file FROM pragma_database_list WHERE name='main'").get() as {
    file: string;
  };
  return main.file && realpathSync(main.file) === realpathSync(file) ? db : new Database(file);
}

// Read both generations of Home's cache without altering the source before
// commit. Old successful matches had an expiry, and some held poster bytes inline.
function importHome(db: DatabaseSync, source: DatabaseSync, fields: Set<string>) {
  for (const [table, names] of [
    ['devices', ['path', 'device']],
    ['folders', ['path']],
    ['preferences', ['online']],
    ['files', ['path', 'title', 'season', 'episode', 'key', 'label', 'stamp']],
  ] as const) {
    const available = columns(source, table);
    if (!available.size) continue;
    const select = names.map((name) => (available.has(name) ? name : 'NULL AS ' + name));
    const rows = source.prepare(`SELECT ${select.join(',')} FROM ${table}`).all() as Record<
      string,
      unknown
    >[];
    const insert = db.prepare(
      table === 'preferences'
        ? 'INSERT OR IGNORE INTO home_preferences(rowid,online) VALUES(1,?)'
        : `INSERT OR IGNORE INTO home_${table}(${names.join(',')}) VALUES(${names.map(() => '?').join(',')})`,
    );
    for (const row of rows) insert.run(...names.map((name) => row[name]));
  }

  const put = db.prepare(`INSERT INTO library_titles(key,data,retryAt,local) VALUES(?,?,?,?)
    ON CONFLICT(key) DO UPDATE SET data=excluded.data,retryAt=excluded.retryAt,local=excluded.local
    WHERE (COALESCE(library_titles.data,'null')='null' AND COALESCE(library_titles.local,'{}')='{}')
       OR (json_extract(excluded.data,'$.manual') AND NOT COALESCE(json_extract(library_titles.data,'$.manual'),0))`);
  const retry = fields.has('retryAt') ? 'retryAt' : "CASE WHEN data='null' THEN expires END";
  const rows = source
    .prepare(
      `SELECT key,data,${retry} AS retryAt,${fields.has('local') ? 'local' : 'NULL'} AS local
    FROM metadata`,
    )
    .all() as { key: string; data: string; retryAt: number | null; local: string | null }[];
  const imported = rows.filter((row) => put.run(row.key, row.data, row.retryAt, row.local).changes);

  const existing = db.prepare('SELECT 1 FROM library_posters WHERE url=?');
  function copyPosters(sql: string) {
    const posters = source.prepare(sql).all() as { url: string; image: Buffer | ArrayBuffer }[];
    for (const { url, image } of posters)
      if (url && image && !existing.get(url))
        storePoster(db, url, Buffer.isBuffer(image) ? image : Buffer.from(image));
  }
  if (fields.has('poster'))
    copyPosters(
      "SELECT json_extract(data,'$.poster') AS url,poster AS image FROM metadata WHERE poster IS NOT NULL",
    );
  if (columns(source, 'posters').has('image')) copyPosters('SELECT url,image FROM posters');

  if (imported.length) catalogChanged(db);

  // Some builds have already bound watched titles before importing Home.
  const bound = db.prepare('SELECT anime_id FROM library_bindings WHERE key=? AND season=1');
  for (const row of imported) {
    const ids = bound.all(row.key) as { anime_id: number }[];
    for (const { anime_id } of ids) bindWatched(db, anime_id);
  }
}

function retireHome(source: DatabaseSync) {
  source.exec(`DROP TABLE metadata; DROP TABLE IF EXISTS posters; DROP TABLE IF EXISTS devices;
    DROP TABLE IF EXISTS folders; DROP TABLE IF EXISTS preferences; DROP TABLE IF EXISTS files;`);
}

export function withLegacyHome(
  db: DatabaseSync,
  legacyHomePath: string | undefined,
  applySchema: (source: DatabaseSync | null) => boolean,
) {
  const source = legacySource(db, legacyHomePath);
  if (!source || source === db) {
    applySchema(source);
    return;
  }
  let sourceLocked = false;
  try {
    // Serialize imports from a separate profile cache across app processes.
    if (columns(source, 'metadata').size) {
      source.exec('PRAGMA busy_timeout=2500; BEGIN IMMEDIATE');
      sourceLocked = true;
    }
    const imported = applySchema(sourceLocked ? source : null);
    // A separate file cannot share the WAL commit. Retire it only after success.
    // If interrupted, importing again preserves existing choices and hashes.
    if (imported) {
      retireHome(source);
      source.exec('COMMIT');
      sourceLocked = false;
      try {
        source.exec('VACUUM');
      } catch {
        // Both commits succeeded. A busy legacy cache can keep its free pages.
      }
    }
  } finally {
    if (sourceLocked) {
      try {
        source.exec('ROLLBACK');
      } catch {
        // SQLite can roll back automatically. Preserve the original failure.
      }
    }
    source.close();
  }
}

// Runs inside the tracker transaction. Report whether the legacy cache can be
// retired once that transaction commits.
export function migrateLibrary(
  db: DatabaseSync,
  source: DatabaseSync | null,
  upgrading: boolean,
): boolean {
  const fields = source ? columns(source, 'metadata') : new Set<string>();
  const hasHome =
    fields.has('key') && fields.has('data') && (fields.has('expires') || fields.has('retryAt'));
  if (
    !upgrading &&
    !hasHome &&
    db.prepare("SELECT 1 FROM sqlite_master WHERE name='library_revision'").get()
  ) {
    // Early v28 profiles already have the catalog. Preserve the index and overrides.
    db.exec(WATCHING_DISMISSALS_SCHEMA + EPISODE_TITLES_SCHEMA + HOME_PATH_INDEX);
    return false;
  }

  ensureLibrarySchema(db);
  if (source && hasHome) importHome(db, source, fields);
  reconcileLibrary(db);
  if (hasHome && source === db) retireHome(db);
  return hasHome;
}
