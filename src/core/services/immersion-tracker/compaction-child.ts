import { recoverPlayback } from './playback-writer';
import { compactStats } from './compaction';
import { isDatabaseBusy } from './sqlite';
import { withCompactionLock } from './compaction-file';

const [, , dbPath, interval] = process.argv;
if (!dbPath || !interval) throw new Error('Missing Stats compaction arguments');

try {
  const finished = withCompactionLock(dbPath, 'idle', (db) => {
    recoverPlayback(dbPath, db);
    return compactStats(db, { intervalMs: Number(interval) });
  });
  if (!finished) process.exitCode = 75;
} catch (error) {
  if (!isDatabaseBusy(error)) throw error;
  process.exitCode = 75;
}
