import Database = require('libsql');

export { Database };

export interface DatabaseRunResult {
  changes: number;
  lastInsertRowid: number | bigint;
}

export interface DatabaseStatement {
  run(...params: unknown[]): DatabaseRunResult;
  get(...params: unknown[]): unknown;
  all(...params: unknown[]): unknown[];
}

export interface DatabaseSync {
  prepare(source: string): DatabaseStatement;
  exec(source: string): DatabaseSync;
  close(): DatabaseSync;
}

export function isDatabaseBusy(error: unknown): boolean {
  return (
    error instanceof Error &&
    /SQLITE_(BUSY|LOCKED)|database (?:table |schema )?is (?:busy|locked)/i.test(error.message)
  );
}

export const TRACKER_BUSY_TIMEOUT = 'PRAGMA busy_timeout = 2500';

// Playback must never wait synchronously for a VACUUM or another writer.
// Once BEGIN IMMEDIATE succeeds, the video and session share the writer lock.
export function trySessionWrite(db: DatabaseSync): boolean {
  db.exec('PRAGMA busy_timeout = 0');
  try {
    db.exec('BEGIN IMMEDIATE');
    return true;
  } catch (error) {
    if (isDatabaseBusy(error)) return false;
    throw error;
  } finally {
    db.exec(TRACKER_BUSY_TIMEOUT);
  }
}
