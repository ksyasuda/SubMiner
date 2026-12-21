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

// Start with exec before running any prepared write. A failed prepared
// statement can otherwise prevent later commits on the same connection.
export function immediateTransaction<T>(db: DatabaseSync, work: () => T): T {
  db.exec('BEGIN IMMEDIATE');
  try {
    const result = work();
    db.exec('COMMIT');
    return result;
  } catch (error) {
    try {
      db.exec('ROLLBACK');
    } catch {
      /* SQLite may have already rolled back. */
    }
    throw error;
  }
}

export function tryImmediateWrite(db: DatabaseSync, write: () => void = () => {}): boolean {
  try {
    immediateTransaction(db, write);
    return true;
  } catch (error) {
    if (isDatabaseBusy(error)) return false;
    throw error;
  }
}
