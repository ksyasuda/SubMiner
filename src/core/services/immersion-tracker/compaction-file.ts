import { accessSync, constants, existsSync, realpathSync } from 'node:fs';
import { dirname } from 'node:path';
import { Database, isDatabaseBusy, type DatabaseSync } from './sqlite';
import { applyPragmas } from './storage';

// Desktop, daemon, sync and launcher share the same file. Hold a SQLite lock
// on an empty sidecar across commits and VACUUM without locking playback writes.
// SQLite releases it even on process exit. Never unlink it under another waiter.
export function withMaintenanceLock<T>(
  dbPath: string,
  mode: 'idle' | 'launcher' | 'sync' | 'snapshot',
  run: (file: string) => T,
): T {
  const file = realpathSync(dbPath);
  const sidecar = file + '.maintenance';
  if (mode === 'snapshot') {
    // Backups on read-only media cannot create a sidecar. SQLite still
    // takes its normal consistent read snapshot for VACUUM INTO.
    try {
      accessSync(dirname(file), constants.W_OK);
      if (existsSync(sidecar)) accessSync(sidecar, constants.W_OK);
    } catch (error) {
      if (['EACCES', 'EPERM', 'EROFS'].includes((error as NodeJS.ErrnoException).code ?? ''))
        return run(file);
      throw error;
    }
  }
  const lock = new Database(sidecar);
  try {
    const timeout = mode === 'idle' ? 0 : mode === 'launcher' ? 3000 : 120000;
    lock.exec(`PRAGMA busy_timeout=${timeout}`);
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
