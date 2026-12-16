import fs from 'node:fs';
import { Database } from 'bun:sqlite';
import { cleanupPending } from '../src/core/services/immersion-tracker/compaction.js';
import { SCHEMA_VERSION } from '../src/core/services/immersion-tracker/types.js';
import { resolvePlaybackDbPath } from '../src/core/services/stats-sync/db-path.js';
import { withReadonlyWalRetry } from '../src/core/services/stats-sync/wal-retry.js';
import { runStatsMigrationCommand } from './mpv.js';

// Keep the normal path to a read-only probe. Only the app owns schema upgrades.
export function needsStatsMigration(dbPath: string): boolean {
  if (!fs.existsSync(dbPath)) return false;
  return withReadonlyWalRetry(dbPath, (options) => {
    const db = new Database(dbPath, options);
    try {
      if (!db.query("SELECT 1 FROM sqlite_master WHERE name='imm_schema_version'").get())
        return false;
      const version = db
        .query<{ version: number }>('SELECT max(schema_version) AS version FROM imm_schema_version')
        .get()?.version;
      if (!version || version > SCHEMA_VERSION) return false;
      return version < SCHEMA_VERSION || cleanupPending(db);
    } finally {
      db.close();
    }
  });
}

export function migrateBeforePlayback(appPath: string): void {
  const dbPath = resolvePlaybackDbPath();
  if (dbPath && needsStatsMigration(dbPath)) runStatsMigrationCommand(appPath);
}
