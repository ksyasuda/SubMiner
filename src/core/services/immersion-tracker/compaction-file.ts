import { realpathSync } from 'node:fs';
import { Database, type DatabaseSync } from './sqlite';
import { applyPragmas } from './storage';

// Desktop, daemon and launcher can all reach the same file. Hold a SQLite lock
// on an empty sidecar across commits and VACUUM without locking playback writes.
// SQLite releases it even on process exit. Never unlink it under another waiter.
export function withCompactionLock(
  dbPath: string,
  mode: 'idle' | 'launcher',
  run: (db: DatabaseSync) => boolean,
): boolean {
  const file = realpathSync(dbPath);
  const lock = new Database(file + '.maintenance');
  try {
    lock.exec(mode === 'launcher' ? 'PRAGMA busy_timeout=120000' : 'PRAGMA busy_timeout=0');
    try {
      lock.exec('BEGIN IMMEDIATE');
    } catch (error) {
      if (mode === 'idle' && error instanceof Error && /busy|locked/i.test(error.message))
        return false;
      throw error;
    }
    const db = new Database(file);
    try {
      applyPragmas(db);
      return run(db);
    } finally {
      db.close();
    }
  } finally {
    lock.close();
  }
}
