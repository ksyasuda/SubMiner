import { parentPort, workerData } from 'node:worker_threads';
import { compactStats } from './compaction';
import { withCompactionLock } from './compaction-file';

if (!parentPort) throw new Error('Stats compaction worker missing parent port');
const { dbPath, intervalMs, interrupt } = workerData as {
  dbPath: string;
  intervalMs: number;
  interrupt: Int32Array;
};
const finished = withCompactionLock(dbPath, 'idle', (db) =>
  compactStats(db, {
    intervalMs,
    interrupted: () => Atomics.load(interrupt, 0) !== 0,
  }),
);
parentPort.postMessage(finished);
