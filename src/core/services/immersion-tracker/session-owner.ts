import fs from 'node:fs';
import { randomUUID } from 'node:crypto';
import { Database, isDatabaseBusy, type DatabaseSync } from './sqlite';

// A session's owner can disappear without a clean quit. A unique SQLite
// lock dies with its connection, even when the OS later reuses the PID.
export function holdPlaybackOwner(dbPath: string) {
  const id = randomUUID();
  if (dbPath === ':memory:') return { id, close: () => {} };
  const file = fs.realpathSync(dbPath) + '.owner-' + id;
  const lock = new Database(file);
  try {
    lock.exec('BEGIN IMMEDIATE');
  } catch (error) {
    lock.close();
    throw error;
  }
  return {
    id,
    close() {
      lock.close();
      removeOwnerFile(file);
    },
  };
}

function removeOwnerFile(file: string): void {
  try {
    fs.unlinkSync(file);
  } catch {
    /* A concurrent stale-owner check may already have removed it. */
  }
}

export function hasLiveOwner(db: DatabaseSync, owner: string | null): boolean {
  if (!owner) return false;
  if (!/^[0-9a-f-]{36}$/.test(owner)) {
    // Compatibility with trackers using the earlier PID-only marker.
    const pid = Number(owner);
    if (!Number.isSafeInteger(pid) || pid <= 0) return false;
    try {
      process.kill(pid, 0);
      return true;
    } catch (error) {
      return (error as NodeJS.ErrnoException).code !== 'ESRCH';
    }
  }
  const { file } = db.prepare('PRAGMA database_list').get() as { file: string };
  if (!file) return true;
  const path = fs.realpathSync(file) + '.owner-' + owner;
  if (!fs.existsSync(path)) return false;
  const lock = new Database(path);
  try {
    lock.exec('PRAGMA busy_timeout=0; BEGIN IMMEDIATE');
  } catch (error) {
    if (isDatabaseBusy(error)) return true;
    throw error;
  } finally {
    lock.close();
  }
  removeOwnerFile(path);
  return false;
}
