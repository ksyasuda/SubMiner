import fs from 'node:fs';
import { ensureSchema } from '../core/services/immersion-tracker/storage';
import { compactStats } from '../core/services/immersion-tracker/compaction';
import { withCompactionLock } from '../core/services/immersion-tracker/compaction-file';
import { SCHEMA_VERSION } from '../core/services/immersion-tracker/types';
import { resolvePlaybackDbPath } from '../core/services/stats-sync/db-path';

export function migratePlaybackStats(report: (message: string) => void): void {
  const dbPath = resolvePlaybackDbPath();
  if (!dbPath || !fs.existsSync(dbPath)) return;
  report(`Preparing Stats database (schema ${SCHEMA_VERSION})...`);
  const finished = withCompactionLock(dbPath, 'launcher', (db) => {
    const current = db
      .prepare('SELECT max(schema_version) AS version FROM imm_schema_version')
      .get() as { version: number };
    if (!current.version || current.version > SCHEMA_VERSION)
      throw new Error('Unsupported Stats schema');
    ensureSchema(db);
    return compactStats(db, { intervalMs: 0, report });
  });
  report(
    finished
      ? 'Stats migration complete. Starting playback.'
      : 'Stats cleanup deferred while a session is active. Starting playback.',
  );
}
