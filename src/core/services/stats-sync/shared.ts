import fs from 'node:fs';
import { recoverForSync } from '../immersion-tracker/playback-writer';
import { withMaintenanceLock } from '../immersion-tracker/compaction-file';
import os from 'node:os';
import path from 'node:path';
import { catalogDescription } from '../immersion-tracker/library-schema';
import { SCHEMA_VERSION } from '../immersion-tracker/types';
import { getDefaultConfigDir } from '../../../shared/setup-state';
import { withReadonlyWalRetry } from './wal-retry';
import { openLibsqlSyncDb, selectOne, type SyncDb } from './libsql-driver';

export { SCHEMA_VERSION };

import type { SyncMergeSummary } from '../../../shared/sync/sync-events';
export type { SyncMergeSummary };

export function createEmptyMergeSummary(): SyncMergeSummary {
  return {
    sessionsMerged: 0,
    sessionsAlreadyPresent: 0,
    activeSessionsSkipped: 0,
    animeAdded: 0,
    videosAdded: 0,
    wordsAdded: 0,
    kanjiAdded: 0,
    subtitleLinesAdded: 0,
    telemetryRowsAdded: 0,
    eventsAdded: 0,
    excludedWordsAdded: 0,
    dailyRollupsCopied: 0,
    monthlyRollupsCopied: 0,
    rollupGroupsRecomputed: 0,
  };
}

export function nowDbTimestamp(): string {
  return String(Date.now());
}

export function tableExists(db: SyncDb, tableName: string): boolean {
  return Boolean(
    db.query(`SELECT 1 FROM sqlite_master WHERE type = 'table' AND name = ?`).get(tableName),
  );
}

function readSchemaVersion(db: SyncDb): number | null {
  if (!tableExists(db, 'imm_schema_version')) return null;
  const row = selectOne(db, 'SELECT MAX(schema_version) AS schema_version FROM imm_schema_version');
  return typeof row?.schema_version === 'number' ? row.schema_version : null;
}

export function assertMergeableSchema(db: SyncDb, label: string): void {
  const version = readSchemaVersion(db);
  if (version === null) {
    throw new Error(
      `${label} database has no schema version. Run SubMiner once on that machine so the stats database is initialized.`,
    );
  }
  if (version !== SCHEMA_VERSION) {
    throw new Error(
      `${label} database is at schema version ${version} but this SubMiner install expects ${SCHEMA_VERSION}. Update SubMiner on both machines to the same version and run each app once before syncing.`,
    );
  }
  for (const table of ['imm_sessions', 'imm_videos', 'imm_lifetime_global']) {
    if (!tableExists(db, table)) {
      throw new Error(`${label} database is missing table ${table}; cannot sync.`);
    }
  }
}

export function insertRow(
  db: SyncDb,
  table: string,
  columns: readonly string[],
  values: unknown[],
): number {
  const sql = `INSERT INTO ${table} (${columns.join(', ')}) VALUES (${columns.map(() => '?').join(', ')})`;
  // query() caches the prepared statement per SQL string; this runs once per
  // copied row, so re-preparing each time would dominate merge time.
  const result = db.query(sql).run(...values);
  return Number(result.lastInsertRowid);
}

export function createDbSnapshot(dbPath: string, outPath: string): void {
  if (!fs.existsSync(dbPath)) {
    throw new Error(`Stats database not found: ${dbPath}`);
  }
  if (path.resolve(dbPath) === path.resolve(outPath))
    throw new Error('Snapshot path must differ from the source');
  withMaintenanceLock(dbPath, 'snapshot', (file) => writeSnapshot(file, outPath));
}

function writeSnapshot(dbPath: string, outPath: string): void {
  fs.mkdirSync(path.dirname(outPath), { recursive: true });
  withReadonlyWalRetry(dbPath, (options) => {
    const staging = fs.mkdtempSync(path.join(path.dirname(outPath), '.snapshot-'));
    const file = path.join(staging, 'stats.sqlite');
    try {
      const db = openLibsqlSyncDb(dbPath, options);
      try {
        db.exec('PRAGMA busy_timeout = 5000');
        assertMergeableSchema(db, 'Local');
        db.query('VACUUM INTO ?').run(file);
      } finally {
        db.close();
      }
      recoverForSync(dbPath, file);
      const snapshot = openLibsqlSyncDb(file, { readwrite: true });
      try {
        snapshot.exec('BEGIN');
        if (
          tableExists(snapshot, 'library_bindings') &&
          snapshot.query("SELECT 1 FROM sqlite_master WHERE name='library_descriptions'").get()
        ) {
          snapshot.exec(`UPDATE imm_anime SET description=${catalogDescription}
            WHERE NULLIF(TRIM(description), '') IS NULL AND anime_id IN (SELECT anime_id FROM library_bindings)`);
        }
        snapshot.exec(`DROP VIEW IF EXISTS library_descriptions;
          DROP TABLE IF EXISTS library_bindings;
          DROP TABLE IF EXISTS library_posters;
          DROP TABLE IF EXISTS library_titles;
          DROP TABLE IF EXISTS library_seasons;
          DROP TABLE IF EXISTS library_episode_titles;
          DROP TABLE IF EXISTS library_revision;
          DROP TABLE IF EXISTS home_files;
          DROP TABLE IF EXISTS home_devices;
          DROP TABLE IF EXISTS home_preferences;
          DROP TABLE IF EXISTS home_folders;
          DROP INDEX IF EXISTS idx_home_sessions;`);
        if (tableExists(snapshot, 'imm_cover_art_blobs') && tableExists(snapshot, 'imm_media_art'))
          snapshot.exec(
            'DELETE FROM imm_cover_art_blobs WHERE blob_hash NOT IN (SELECT cover_blob_hash FROM imm_media_art WHERE cover_blob_hash IS NOT NULL)',
          );
        snapshot.exec('COMMIT; VACUUM;');
      } finally {
        snapshot.close();
      }
      fs.renameSync(file, outPath);
    } finally {
      fs.rmSync(staging, { recursive: true, force: true });
    }
  });
}

interface DaemonStateFile {
  pid?: unknown;
}

function isProcessAlive(pid: number): boolean {
  try {
    process.kill(pid, 0);
    return true;
  } catch (error) {
    // EPERM means the process exists but we can't signal it → still alive.
    // Only ESRCH (no such process) means it's actually gone.
    return (error as NodeJS.ErrnoException)?.code === 'EPERM';
  }
}

function statsDaemonStateCandidates(dbPath: string): string[] {
  const homeDir = os.homedir();
  const candidates = new Set<string>([path.join(path.dirname(dbPath), 'stats-daemon.json')]);
  candidates.add(path.join(getDefaultConfigDir(), 'stats-daemon.json'));
  if (process.platform === 'darwin') {
    candidates.add(
      path.join(homeDir, 'Library', 'Application Support', 'SubMiner', 'stats-daemon.json'),
    );
  }
  return [...candidates];
}

/**
 * Best-effort guard against merging while a SubMiner process holds the
 * tracker's write queue in memory. Detects the background stats daemon via
 * its pid state file; the interactive app is caught by the mpv-socket check
 * in the sync flow.
 */
export function findLiveStatsDaemonPid(dbPath: string): number | null {
  for (const statePath of statsDaemonStateCandidates(dbPath)) {
    let raw: string;
    try {
      raw = fs.readFileSync(statePath, 'utf8');
    } catch {
      continue;
    }
    try {
      const parsed = JSON.parse(raw) as DaemonStateFile;
      const pid = typeof parsed.pid === 'number' && Number.isInteger(parsed.pid) ? parsed.pid : 0;
      if (pid > 0 && isProcessAlive(pid)) {
        return pid;
      }
    } catch {
      continue;
    }
  }
  return null;
}
