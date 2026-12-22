import { Database } from '../../core/services/immersion-tracker/sqlite';
import { recomputeLifetimeAnimeCompleted } from '../../core/services/immersion-tracker/lifetime';
import { SOURCE_TYPE_LOCAL } from '../../core/services/immersion-tracker/types';
import { DEFAULT_MIN_WATCH_RATIO } from '../../shared/watch-threshold';
import { localEpisode, type Playback } from './watching';
import { detectImageContentType } from '../../core/services/cover-thumbnail';
import { libraryDescription } from '../../shared/library-media';
import type { Episode, EpisodeProgress, EpisodeTitles, Show } from '../../home/types';
import { mkdirSync } from 'node:fs';
import { uniqueFolders } from './scan';
import { basename, dirname, relative } from 'node:path';
import { applyPragmas, ensureSchema } from '../../core/services/immersion-tracker/storage';
import {
  pruneLibraryEntries,
  pruneLibraryPosters,
  catalogChanged,
  catalogVersion,
  libraryFileMatch,
} from '../../core/services/immersion-tracker/library-schema';
import {
  publishHome,
  readPoster,
  reconcileLibrary,
  setSeason,
  storePoster,
  type Info,
} from '../../core/services/immersion-tracker/library-catalog';
import type { Details } from '../../home/types';
export type { Info } from '../../core/services/immersion-tracker/library-catalog';

export type AnimeMetadata = {
  id: number;
  description: string | null;
  episodes: number | null;
  format: string | null;
};

export type FileRow = Episode & { key: string; title: string; stamp: string };

export function openLibraryStore(dbPath: string, legacyPath?: string, beforeWrite?: () => void) {
  // Opening runs migrations under the same writer lock as catalog edits.
  beforeWrite?.();
  mkdirSync(dirname(dbPath), { recursive: true });
  const db = new Database(dbPath);
  try {
    applyPragmas(db);
    ensureSchema(db, legacyPath ?? (basename(dbPath) === 'home.sqlite' ? dbPath : undefined));
  } catch (error) {
    db.close();
    throw error;
  }

  const putFile = db.prepare(
    'INSERT OR REPLACE INTO home_files(path,title,season,episode,key,label,stamp) VALUES(?,?,?,?,?,?,?)',
  );
  const putMeta = db.prepare(`INSERT INTO library_titles(key,local,data,retryAt) VALUES(?,?,?,?)
     ON CONFLICT(key) DO UPDATE SET local=excluded.local,data=excluded.data,retryAt=excluded.retryAt
     WHERE local IS NOT excluded.local OR data IS NOT excluded.data OR retryAt IS NOT excluded.retryAt`);
  function put(key: string, info: Info) {
    return putMeta.run(key, JSON.stringify(info.local), JSON.stringify(info.remote), info.retryAt)
      .changes;
  }
  // Every write goes through here. A prepared statement that times out on its own can
  // leave this connection holding the writer lock, which blocks Stats until Home closes.
  // A Stats process can commit a correction while Home scans or downloads.
  // Check the revision under the writer lock so stale results cannot replace it.
  function write(update: () => void, expected?: number) {
    beforeWrite?.();
    db.exec('BEGIN IMMEDIATE');
    try {
      if (expected !== undefined && expected !== catalogVersion(db)) {
        db.exec('ROLLBACK');
        return null;
      }
      update();
      const version = catalogVersion(db);
      db.exec('COMMIT');
      return version;
    } catch (err) {
      db.exec('ROLLBACK');
      throw err;
    }
  }
  function saveInfo(key: string, info: Info, expected?: number, selection = false) {
    return write(() => {
      put(key, info);
      publishHome(
        db,
        key,
        info,
        selection && !info.remote ? 1 : undefined,
        selection ? 1 : undefined,
      );
    }, expected);
  }
  function prune() {
    write(() => pruneLibraryPosters(db));
    db.exec('PRAGMA incremental_vacuum');
  }
  const storedFolders = (
    db.prepare('SELECT path FROM home_folders').all() as { path: string }[]
  ).map((row) => row.path);
  const folders = uniqueFolders(storedFolders);
  if (storedFolders.some((dir) => !folders.has(dir))) {
    write(() => {
      for (const dir of storedFolders) {
        if (folders.has(dir)) continue;
        const root = [...folders].find((folder) => relative(folder, dir) === '')!;
        db.prepare('INSERT OR IGNORE INTO home_folders VALUES (?)').run(root);
        db.prepare(
          'INSERT OR IGNORE INTO home_devices SELECT ?, device FROM home_devices WHERE path=?',
        ).run(root, dir);
        db.prepare('DELETE FROM home_devices WHERE path=?').run(dir);
        db.prepare('DELETE FROM home_folders WHERE path=?').run(dir);
      }
    });
  }
  const dataVersion = db.prepare('PRAGMA data_version');
  // Keep numeric ordering for older profiles storing millisecond timestamps as text.
  db.exec(
    'CREATE INDEX IF NOT EXISTS idx_home_sessions ON imm_sessions(video_id, CAST(started_at_ms AS INTEGER) DESC, session_uuid DESC)',
  );
  // A rewatch must start after the latest completion. Only legacy rows lack
  // that timestamp, so keep their prior session and lifetime heuristics.
  const history = db.prepare(`
    SELECT f.key, COALESCE(f.path, v.source_path) AS path, s.session_uuid AS session, v.watched,
      CASE WHEN v.watched=1 AND s.ended_media_ms >= 1000
        AND s.ended_media_ms < v.duration_ms * ${DEFAULT_MIN_WATCH_RATIO}
      THEN COALESCE(
        v.watched_updated_at_ms < CAST(s.started_at_ms AS INTEGER),
        v.legacy_first_watched_ms < CAST(s.started_at_ms AS INTEGER)
        OR (lm.completed=1 AND CAST(lm.first_watched_ms AS INTEGER) < CAST(s.started_at_ms AS INTEGER))
        OR EXISTS (
          SELECT 1 FROM imm_sessions prior WHERE prior.video_id=v.video_id
            AND CAST(prior.started_at_ms AS INTEGER) < CAST(s.started_at_ms AS INTEGER)
            AND prior.ended_media_ms >= v.duration_ms * ${DEFAULT_MIN_WATCH_RATIO}
        )
      )
      END AS rewatch,
      CAST(s.started_at_ms AS INTEGER) AS started, v.parsed_title AS title, v.parsed_season AS season, v.parsed_episode AS episode,
      CAST(COALESCE(s.ended_media_ms, 0) / 1000 AS INTEGER) AS start,
      CAST((v.duration_ms + 999) / 1000 AS INTEGER) AS duration
    FROM imm_videos v
    LEFT JOIN home_files f ON ${libraryFileMatch}
    LEFT JOIN imm_lifetime_media lm ON lm.video_id=v.video_id
    LEFT JOIN imm_sessions s ON s.session_id = (
      SELECT session_id FROM imm_sessions
      WHERE video_id = v.video_id AND (ended_media_ms >= 1000 OR
        (v.watched = 1 AND CAST(started_at_ms AS INTEGER) <= v.watched_updated_at_ms))
      ORDER BY CAST(started_at_ms AS INTEGER) DESC, session_uuid DESC LIMIT 1
    )
    WHERE v.source_type = ? AND v.source_path IS NOT NULL AND (f.key IS NOT NULL OR v.parsed_title IS NOT NULL)
      AND (s.session_id IS NOT NULL OR v.watched=1 OR lm.total_sessions>0)
    ORDER BY started DESC, s.session_uuid DESC`);
  const hidden = db.prepare(
    `SELECT show_key, session_uuid, started_at_ms FROM imm_watching_dismissals WHERE dismissed=1`,
  );
  const importDismissal = db.prepare(`INSERT OR IGNORE INTO imm_watching_dismissals
    (show_key,session_uuid,started_at_ms,dismissed,updated_at_ms)
    SELECT f.key,s.session_uuid,s.started_at_ms,1,0 FROM imm_sessions s
    JOIN imm_videos v ON v.video_id=s.video_id JOIN home_files f ON ${libraryFileMatch}
    WHERE s.session_uuid=? AND f.key=?`);
  return {
    dataVersion: () => (dataVersion.get() as { data_version: number }).data_version,
    history(shows: Map<string, Show>) {
      const decisions = hidden.all() as {
        show_key: string;
        session_uuid: string;
        started_at_ms: number;
      }[];
      const dismissed = new Map(decisions.map((row) => [row.show_key, row]));
      const rows = history.all(SOURCE_TYPE_LOCAL) as {
        path: string;
        watched: number;
        rewatch: number | null;
        start: number;
        duration: number;
        session: string | null;
        key: string | null;
        title: string | null;
        season: number | null;
        episode: number | null;
        started: number;
      }[];
      const started = new Set<string>();
      const progress = new Map<string, EpisodeProgress>();
      const playback: Playback[] = [];
      for (const row of rows) {
        const file = row.key
          ? { key: row.key, path: row.path }
          : row.title && localEpisode(shows, row.title, row.season, row.episode, row.path);
        if (!file) continue;
        started.add(file.key);
        if (progress.has(file.path)) continue;
        const { session, watched, start, duration } = row;
        if ((watched && !row.rewatch) || (duration > 0 && start >= duration))
          progress.set(file.path, 'completed');
        else if (start > 0) progress.set(file.path, { start, duration });
        if (!session) continue;
        const decision = dismissed.get(file.key);
        playback.push({
          ...file,
          session,
          started: row.started,
          dismissed:
            decision && (decision.session_uuid === session || row.started < decision.started_at_ms),
        });
      }
      return { started, progress, playback };
    },
    importDismissals(entries: [string, string][]) {
      const imported: string[] = [];
      write(() => {
        for (const [key, session] of entries) {
          if (
            importDismissal.run(session, key).changes ||
            db.prepare('SELECT 1 FROM imm_watching_dismissals WHERE show_key=?').get(key)
          )
            imported.push(key);
        }
      });
      return imported;
    },
    setDismissed(key: string, session: string, dismiss: boolean) {
      write(() => {
        const now = Date.now();
        const result = dismiss
          ? db
              .prepare(
                `INSERT INTO imm_watching_dismissals(show_key,session_uuid,started_at_ms,dismissed,updated_at_ms)
          SELECT ?,session_uuid,started_at_ms,1,? FROM imm_sessions WHERE session_uuid=?
          ON CONFLICT(show_key) DO UPDATE SET session_uuid=excluded.session_uuid,
            started_at_ms=excluded.started_at_ms,dismissed=1,updated_at_ms=MAX(updated_at_ms+1,excluded.updated_at_ms)`,
              )
              .run(key, now, session)
          : db
              .prepare(
                `UPDATE imm_watching_dismissals SET dismissed=0, updated_at_ms=MAX(updated_at_ms+1,?)
            WHERE show_key=? AND session_uuid=? AND dismissed=1`,
              )
              .run(now, key, session);
        if (!result.changes) throw new Error('This playback session is no longer current.');
      });
    },
    version: () => catalogVersion(db),
    saveDescriptions(entries: AnimeMetadata[]) {
      write(() => {
        let changed = 0;
        for (const table of ['library_titles', 'library_seasons']) {
          const update = db.prepare(`UPDATE ${table} SET data=json_set(data,
            '$.description', COALESCE(json_extract(data,'$.description'),?),
            '$.episodesTotal', COALESCE(json_extract(data,'$.episodesTotal'),?),
            '$.format', COALESCE(json_extract(data,'$.format'),?))
            WHERE json_extract(data,'$.kind')='anime' AND json_extract(data,'$.providerId')=?
              AND (json_extract(data,'$.description') IS NULL OR json_type(data,'$.episodesTotal') IS NULL)`);
          for (const { id, description, episodes, format } of entries)
            changed += update.run(description ?? '', episodes, format, id).changes;
        }
        const fillTotal = db.prepare(
          'UPDATE imm_anime SET episodes_total=? WHERE anilist_id=? AND episodes_total IS NULL',
        );
        let totals = 0;
        for (const { id, episodes } of entries) {
          if (episodes) totals += fillTotal.run(episodes, id).changes;
        }
        if (totals) recomputeLifetimeAnimeCompleted(db);
        if (changed || totals) catalogChanged(db);
      });
    },
    episodeTitles() {
      const rows = db.prepare('SELECT key,season,data FROM library_episode_titles').all() as {
        key: string;
        season: number;
        data: string;
      }[];
      const titles = new Map<string, Record<number, EpisodeTitles>>();
      for (const row of rows) {
        const entry = titles.get(row.key) ?? {};
        entry[row.season] = JSON.parse(row.data);
        titles.set(row.key, entry);
      }
      return titles;
    },
    saveEpisodeTitles(key: string, season: number, entry: EpisodeTitles | null, expected?: number) {
      return write(() => {
        const result = entry
          ? db
              .prepare(
                `INSERT INTO library_episode_titles VALUES (?,?,?)
                ON CONFLICT(key,season) DO UPDATE SET data=excluded.data WHERE data IS NOT excluded.data`,
              )
              .run(key, season, JSON.stringify(entry))
          : db
              .prepare('DELETE FROM library_episode_titles WHERE key=? AND season=?')
              .run(key, season);
        if (result.changes) catalogChanged(db);
      }, expected);
    },
    seasons() {
      const rows = db.prepare('SELECT key,season,data FROM library_seasons').all() as {
        key: string;
        season: number;
        data: string;
      }[];
      const byShow = new Map<string, Record<number, Details>>();
      for (const row of rows) {
        const entry = byShow.get(row.key) ?? {};
        const details: Details = JSON.parse(row.data);
        if (details.description) details.description = libraryDescription(details.description);
        entry[row.season] = details;
        byShow.set(row.key, entry);
      }
      return byShow;
    },
    assignSeason(key: string, season: number, details: Details | null, info: Info) {
      write(() => {
        setSeason(db, key, season, details);
        publishHome(db, key, info, details ? undefined : season, season);
      });
    },
    folders,
    online: !db.prepare('SELECT 1 FROM home_preferences WHERE online=0').get(),
    setOnline(value: boolean) {
      write(() => {
        db.prepare('INSERT OR REPLACE INTO home_preferences(rowid,online) VALUES(1,?)').run(
          Number(value),
        );
      });
    },
    addFolder(dir: string) {
      write(() => {
        db.prepare('INSERT OR IGNORE INTO home_folders VALUES (?)').run(dir);
      });
    },
    removeFolder(dir: string) {
      write(() => {
        db.prepare('DELETE FROM home_folders WHERE path=?').run(dir);
        db.prepare('DELETE FROM home_devices WHERE path=?').run(dir);
      });
    },
    mounted(dir: string, device: string, empty: boolean) {
      const prior = db.prepare('SELECT device FROM home_devices WHERE path=?').get(dir) as
        | { device: string }
        | undefined;
      if (prior && prior.device !== device && empty) return false;
      if (prior?.device !== device) {
        write(() => {
          db.prepare('INSERT OR REPLACE INTO home_devices VALUES(?,?)').run(dir, device);
        });
      }
      return true;
    },
    files() {
      return new Map(
        (db.prepare('SELECT * FROM home_files').all() as FileRow[]).map((row) => [row.path, row]),
      );
    },
    metadata() {
      const rows = db.prepare('SELECT * FROM library_titles').all() as {
        key: string;
        data: string;
        local: string | null;
        retryAt: number | null;
      }[];
      return new Map<string, Info>(
        rows.map((row) => [
          row.key,
          {
            local: JSON.parse(row.local || '{}'),
            remote: JSON.parse(row.data),
            retryAt: row.retryAt,
          },
        ]),
      );
    },
    commit(
      previous: Map<string, FileRow>,
      current: Map<string, FileRow>,
      metadata: Map<string, Info>,
      expected: number,
      corrected: Set<string>,
    ) {
      const remove = db.prepare('DELETE FROM home_files WHERE path=?');
      return write(() => {
        for (const file of previous.keys()) if (!current.has(file)) remove.run(file);
        const renames = new Map<string, Set<string>>();
        for (const row of current.values()) {
          if (previous.get(row.path) === row) continue;
          const prior = previous.get(row.path);
          if (
            prior &&
            prior.key !== row.key &&
            prior.season === row.season &&
            !metadata.has(prior.key)
          ) {
            const targets = renames.get(prior.key) ?? new Set<string>();
            targets.add(row.key);
            renames.set(prior.key, targets);
          }
          putFile.run(
            row.path,
            row.title,
            row.season,
            row.episode,
            row.key,
            row.label ?? null,
            row.stamp,
          );
        }
        // Transfer explicit choices only for unambiguous renames of the same files.
        for (const [oldKey, targets] of renames) {
          if (targets.size !== 1) continue;
          const [key] = targets;
          for (const table of ['library_seasons', 'library_episode_titles']) {
            db.prepare(
              `INSERT INTO ${table}(key,season,data)
              SELECT ?,season,data FROM ${table} WHERE key=? AND json_extract(data,'$.manual')
              ON CONFLICT(key,season) DO UPDATE SET data=excluded.data
              WHERE NOT COALESCE(json_extract(${table}.data,'$.manual'),0)`,
            ).run(key, oldKey);
          }
          catalogChanged(db);
        }
        for (const [key, info] of metadata)
          if (put(key, info)) {
            publishHome(db, key, info, corrected.has(key) ? 1 : undefined);
          }
        reconcileLibrary(db);
        pruneLibraryEntries(db);
      }, expected);
    },
    prune,
    saveInfo,
    hasPoster(url: string) {
      return Boolean(db.prepare('SELECT 1 FROM library_posters WHERE url=?').get(url));
    },
    savePoster(url: string, image: Buffer) {
      write(() => storePoster(db, url, image));
    },
    poster(url: string) {
      const image = readPoster(db, url);
      return image
        ? 'data:' + detectImageContentType(image) + ';base64,' + image.toString('base64')
        : null;
    },
    close() {
      db.close();
    },
  };
}
