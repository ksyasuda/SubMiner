import { rollupZoneChanged, runRollupMaintenance } from './maintenance';
import { recoverPlayback } from './playback-writer';
import { compactStats } from './compaction';
import { isDatabaseBusy } from './sqlite';
import { withCompactionLock } from './compaction-file';

const [, , dbPath, interval, daily, monthly] = process.argv;
if (!dbPath || !interval) throw new Error('Missing Stats compaction arguments');

try {
  const finished = withCompactionLock(dbPath, 'idle', (db) => {
    recoverPlayback(dbPath, db);
    if (daily !== undefined && monthly !== undefined) {
      if (db.prepare('SELECT 1 FROM imm_sessions WHERE status=1 LIMIT 1').get()) return false;
      if (rollupZoneChanged(db))
        runRollupMaintenance(db, false, {
          dailyRollupRetentionMs: Number(daily),
          monthlyRollupRetentionMs: Number(monthly),
        });
      return true;
    }
    return compactStats(db, { intervalMs: Number(interval) });
  });
  if (!finished) process.exitCode = 75;
} catch (error) {
  if (!isDatabaseBusy(error)) throw error;
  process.exitCode = 75;
}
