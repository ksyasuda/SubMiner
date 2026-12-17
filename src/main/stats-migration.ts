import fs from 'node:fs';
import { resolveConfig } from '../config/resolve';
import { runRollupMaintenance } from '../core/services/immersion-tracker/maintenance';
import { recoverPlayback } from '../core/services/immersion-tracker/playback-writer';
import { ensureSchema } from '../core/services/immersion-tracker/storage';
import { compactStats, legacyRollupsPending } from '../core/services/immersion-tracker/compaction';
import { withCompactionLock } from '../core/services/immersion-tracker/compaction-file';
import { SCHEMA_VERSION } from '../core/services/immersion-tracker/types';
import { resolvePlaybackStatsConfig } from '../core/services/stats-sync/db-path';

export function migratePlaybackStats(report: (message: string) => void): void {
  const config = resolvePlaybackStatsConfig();
  if (!config || !fs.existsSync(config.dbPath)) return;
  const { dbPath, tracking } = config;
  report(
    `Preparing Stats database (schema ${SCHEMA_VERSION}). Waiting up to 3 seconds for other maintenance...`,
  );
  const finished = withCompactionLock(dbPath, 'launcher', (db) => {
    const current = db
      .prepare('SELECT max(schema_version) AS version FROM imm_schema_version')
      .get() as { version: number };
    if (!current.version || current.version > SCHEMA_VERSION)
      throw new Error('Unsupported Stats schema');
    ensureSchema(db);
    recoverPlayback(dbPath, db);
    if (!compactStats(db, { intervalMs: 0, report })) return false;
    if (legacyRollupsPending(db)) {
      report('Rebuilding daily and monthly Stats history...');
      const { retention } = resolveConfig({ immersionTracking: tracking }).resolved
        .immersionTracking;
      runRollupMaintenance(db, false, {
        dailyRollupRetentionMs: retention.dailyRollupsDays * 86_400_000 || Infinity,
        monthlyRollupRetentionMs: retention.monthlyRollupsDays * 86_400_000 || Infinity,
      });
    }
    return true;
  });
  report(
    finished
      ? 'Stats migration complete. Starting playback.'
      : 'Stats cleanup deferred while a session is active. Starting playback.',
  );
}
