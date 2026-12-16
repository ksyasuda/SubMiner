import { realpathSync } from 'node:fs';
import { Database, isDatabaseBusy, type DatabaseSync } from './sqlite';
import { applyPragmas } from './storage';

// Desktop, daemon, sync and launcher share the same file. Hold a SQLite lock
// on an empty sidecar across commits and VACUUM without locking playback writes.
// SQLite releases it even on process exit. Never unlink it under another waiter.
export function withMaintenanceLock<T>(
  dbPath: string,
  mode: 'idle' | 'launcher' | 'sync',
  run: (file: string) => T,
): T {
  const file = realpathSync(dbPath);
  const lock = new Database(file + '.maintenance');
  try {
    lock.exec(mode === 'idle' ? 'PRAGMA busy_timeout=0' : 'PRAGMA busy_timeout=120000');
    try {
      lock.exec('BEGIN IMMEDIATE');
    } catch (error) {
      if (mode !== 'idle' && isDatabaseBusy(error)) {
        throw new Error('Timed out waiting for Stats maintenance. Try again later.', {
          cause: error,
        });
      }
      throw error;
    }
    return run(file);
  } finally {
    lock.close();
  }
}

export function withCompactionLock(
  dbPath: string,
  mode: 'idle' | 'launcher',
  run: (db: DatabaseSync) => boolean,
): boolean {
  return withMaintenanceLock(dbPath, mode, (file) => {
    const db = new Database(file);
    try {
      applyPragmas(db);
      return run(db);
    } finally {
      db.close();
    }
  });
}
