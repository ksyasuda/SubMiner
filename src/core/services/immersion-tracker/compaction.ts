import type { DatabaseSync } from './sqlite';
import { EVENT_LOOKUP, SESSION_STATUS_ACTIVE } from './types';

const BATCH_SIZE = 10_000;
const DAY = 86_400_000;
const MIN_SAVINGS = 50 * 1024 * 1024;
const LAST_VACUUM = 'last_vacuum_ms';
const LAST_CHECK = 'last_space_check_ms';
const CLEANUP_PENDING = 'v29_lookup_cleanup_pending';

function readState(db: Pick<DatabaseSync, 'prepare'>, key: string): number {
  const row = db
    .prepare('SELECT state_value FROM imm_rollup_state WHERE state_key = ?')
    .get(key) as { state_value: string } | undefined;
  return Number(row?.state_value ?? 0);
}

function writeState(db: DatabaseSync, key: string, value: number): void {
  db.prepare(
    `INSERT INTO imm_rollup_state(state_key,state_value) VALUES(?,?)
    ON CONFLICT(state_key) DO UPDATE SET state_value=excluded.state_value`,
  ).run(key, String(value));
}

export function hasLegacyLookupEvents(db: Pick<DatabaseSync, 'prepare'>): boolean {
  return Boolean(
    db.prepare('SELECT 1 FROM imm_session_events WHERE event_type=? LIMIT 1').get(EVENT_LOOKUP),
  );
}

export function cleanupPending(db: Pick<DatabaseSync, 'prepare'>): boolean {
  return readState(db, CLEANUP_PENDING) === 1 || hasLegacyLookupEvents(db);
}

// Only the first upgrade belongs to cold CLI startup. Later timezone
// changes run in the idle child without holding up playback.
export function legacyRollupsPending(db: Pick<DatabaseSync, 'prepare'>): boolean {
  return Boolean(
    db
      .prepare(
        "SELECT 1 FROM imm_rollup_state WHERE state_key='rollup_timezone' AND state_value='unknown'",
      )
      .get(),
  );
}

export function vacuumDue(db: DatabaseSync, intervalMs: number, now: number): boolean {
  return (
    Number.isFinite(intervalMs) &&
    intervalMs > 0 &&
    now - readState(db, LAST_VACUUM) >= intervalMs &&
    now - readState(db, LAST_CHECK) >= DAY
  );
}

function worthCompacting(db: DatabaseSync): boolean {
  const { bytes, free } = db
    .prepare(
      `SELECT page_count * page_size AS bytes,
    freelist_count * page_size AS free FROM pragma_page_count, pragma_page_size, pragma_freelist_count`,
    )
    .get() as { bytes: number; free: number };
  const threshold = Math.max(MIN_SAVINGS, bytes * 0.15);
  if (bytes < threshold) return false;
  if (free >= threshold) return true;
  // Freelist pages alone miss the gaps inside partially filled indexes.
  const { unused } = db
    .prepare('SELECT coalesce(sum(unused),0) AS unused FROM dbstat WHERE aggregate=1')
    .get() as { unused: number };
  return free + unused >= threshold;
}

interface CompactionOptions {
  intervalMs: number;
  interrupted?: () => boolean;
  report?: (message: string) => void;
}

// Each DELETE commits independently. The remaining indexed rows are the resume
// cursor. Keep the flag through VACUUM, including a crash after the last batch.
export function compactStats(db: DatabaseSync, options: CompactionOptions): boolean {
  const { report, interrupted } = options;
  const active = db.prepare('SELECT 1 FROM imm_sessions WHERE status=? LIMIT 1');
  const busy = () => interrupted?.() || Boolean(active.get(SESSION_STATUS_ACTIVE));
  if (busy()) return false;
  const migrate = cleanupPending(db);
  if (migrate) {
    writeState(db, CLEANUP_PENDING, 1);
    const total = report
      ? (
          db
            .prepare('SELECT count(*) AS n FROM imm_session_events WHERE event_type=?')
            .get(EVENT_LOOKUP) as { n: number }
        ).n
      : 0;
    const batch = db.prepare(`DELETE FROM imm_session_events WHERE event_id IN (
      SELECT event_id FROM imm_session_events WHERE event_type=? LIMIT ?
    )`);
    let removed = 0;
    let nextPercent = 5;
    while (true) {
      if (busy()) return false;
      const { changes } = batch.run(EVENT_LOOKUP, BATCH_SIZE);
      removed += changes;
      if (total) {
        const percent = Math.floor((100 * removed) / total);
        if (percent >= nextPercent || (percent === 100 && changes > 0)) {
          report?.(`Removing automatic known-word checks (${percent}%, ${removed}/${total})`);
          nextPercent = (Math.floor(percent / 5) + 1) * 5;
        }
      }
      if (changes < BATCH_SIZE) break;
    }
  } else {
    if (!vacuumDue(db, options.intervalMs, Date.now())) return true;
    const compact = worthCompacting(db);
    if (busy()) return false;
    if (!compact) {
      writeState(db, LAST_CHECK, Date.now());
      return true;
    }
  }

  if (busy()) return false;
  report?.('Compacting the Stats database...');
  db.exec('VACUUM');
  writeState(db, LAST_VACUUM, Date.now());
  if (migrate) writeState(db, CLEANUP_PENDING, 0);
  return true;
}
