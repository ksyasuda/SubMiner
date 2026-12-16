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

// Use exec for the probe. A failed prepared write can leave libsql with
// unfinished statements until the statement is garbage collected.
export function tryImmediateWrite(db: DatabaseSync, write?: () => void): boolean {
  try {
    db.exec('BEGIN IMMEDIATE');
  } catch (error) {
    if (isDatabaseBusy(error)) return false;
    throw error;
  }
  try {
    write?.();
    db.exec(write ? 'COMMIT' : 'ROLLBACK');
    return true;
  } catch (error) {
    try {
      db.exec('ROLLBACK');
    } catch {
      // Some SQLite errors roll back the transaction automatically.
    }
    if (isDatabaseBusy(error)) return false;
    throw error;
  }
}
