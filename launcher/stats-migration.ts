import fs from 'node:fs';
import { Database } from 'bun:sqlite';
import {
  cleanupPending,
  legacyRollupsPending,
} from '../src/core/services/immersion-tracker/compaction.js';
import { SCHEMA_VERSION } from '../src/core/services/immersion-tracker/types.js';
import { resolvePlaybackStatsConfig } from '../src/core/services/stats-sync/db-path.js';
import { withReadonlyWalRetry } from '../src/core/services/stats-sync/wal-retry.js';
import { runStatsMigrationCommand, StatsMigrationCancelled } from './mpv.js';

// Keep the normal path to a read-only probe. Only the app owns schema upgrades.
export function needsStatsMigration(dbPath: string): boolean {
  if (!fs.existsSync(dbPath)) return false;
  return withReadonlyWalRetry(dbPath, (options) => {
    const db = new Database(dbPath, options);
    try {
      db.run('PRAGMA busy_timeout=2500');
      if (!db.query("SELECT 1 FROM sqlite_master WHERE name='imm_schema_version'").get())
        return false;
      const version = db
        .query<{ version: number }>('SELECT max(schema_version) AS version FROM imm_schema_version')
        .get()?.version;
      if (!version || version > SCHEMA_VERSION) return false;
      return version < SCHEMA_VERSION || cleanupPending(db) || legacyRollupsPending(db);
    } finally {
      db.close();
    }
  });
}

export function migrateBeforePlayback(appPath: string): void {
  try {
    const dbPath = resolvePlaybackStatsConfig()?.dbPath;
    if (dbPath && needsStatsMigration(dbPath)) runStatsMigrationCommand(appPath);
  } catch (error) {
    if (error instanceof StatsMigrationCancelled) throw error;
    const reason = error instanceof Error ? error.message : String(error);
    console.warn(
      `Stats maintenance deferred (${reason}). Continuing playback. Stats tracking may be unavailable.`,
    );
  }
}
