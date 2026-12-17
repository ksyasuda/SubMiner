import { immediateTransaction, type DatabaseSync } from './sqlite';

export const SESSION_DAY_SQL = `CAST(julianday(CAST(s.started_at_ms AS REAL)/1000, 'unixepoch', 'localtime') - 2440587.5 AS INTEGER)`;

// Legacy rollups did not record a timezone. UTC-12, UTC and UTC+14 span
// every possible calendar date for a timestamp, including date-line moves.
// Only a shortfall in the saved local total can explain an adjacent surplus.
// Cap candidate counts at that shortfall. Monthly coverage also includes
// archived days, which already account for part of the saved month.
function shiftedSessions(period: 'day' | 'month'): string {
  const key = (zone: string) =>
    period === 'day'
      ? `CAST(julianday(s.started_at_ms/1000,'unixepoch',${zone})-2440587.5 AS INTEGER)`
      : `CAST(strftime('%Y%m',s.started_at_ms/1000,'unixepoch',${zone}) AS INTEGER)`;
  const table = period === 'day' ? 'imm_daily_rollups' : 'imm_monthly_rollups';
  // Consecutive sessions may all shift a day. A balanced date in the
  // middle can pass the shortfall on to its neighbour. UNION deduplicates
  // paths, including any cycle through the same dates.
  return `offsets(zone) AS (VALUES ('-12 hours'), ('+0 hours'), ('+14 hours')),
    balance AS (
      SELECT c.video_id,c.${period} AS local_period,c.sessions-COALESCE(r.total_sessions,0) AS missing
      FROM covered c LEFT JOIN ${table} r
        ON r.video_id=c.video_id AND r.rollup_${period}=c.${period}
    ), candidates AS (
      SELECT s.video_id,${key("'localtime'")} AS local_period,${key('zone')} AS bucket,
        COUNT(DISTINCT s.session_id) AS sessions
      FROM imm_sessions s CROSS JOIN offsets
      WHERE ${key('zone')}<>${key("'localtime'")}
      GROUP BY 1,2,3
    ), shortfalls(video_id,local_period,missing) AS (
      SELECT video_id,local_period,missing FROM balance WHERE missing>0
      UNION
      SELECT b.video_id,b.local_period,MIN(f.missing,x.sessions)
      FROM shortfalls f JOIN candidates x USING(video_id,local_period)
      JOIN balance b ON b.video_id=x.video_id AND b.local_period=x.bucket
      WHERE b.missing=0
    ), shifted AS (
      SELECT x.video_id,x.bucket,SUM(MIN(f.missing,x.sessions)) AS sessions
      FROM candidates x JOIN (
        SELECT video_id,local_period,MAX(missing) AS missing FROM shortfalls GROUP BY 1,2
      ) f USING(video_id,local_period)
      GROUP BY 1,2
    )`;
}

// The first upgrade and snapshots from older trackers have only combined
// daily totals. Subtract the surviving sessions on a partly expired day.
// A rebuilt or missing lifetime ledger cannot prove that an older daily
// row is empty. Use the retained date range as additional evidence.
export const LEGACY_ARCHIVE_SQL = `
  WITH RECURSIVE covered AS (
    SELECT s.video_id,${SESSION_DAY_SQL} AS day,COUNT(*) AS sessions,
      SUM(s.active_watched_ms)/60000.0 AS minutes,SUM(s.lines_seen) AS lines,
      SUM(s.tokens_seen) AS tokens,SUM(s.cards_mined) AS cards
    FROM imm_sessions s GROUP BY 1,2
  ), counts AS (
    SELECT video_id,SUM(sessions) AS sessions,MIN(day) AS first_day FROM covered GROUP BY video_id
  ), ${shiftedSessions('day')}
  SELECT d.rollup_day,d.video_id,d.total_sessions-COALESCE(r.sessions,0) AS total_sessions,
    MAX(0,d.total_active_min-COALESCE(r.minutes,0)) AS total_active_min,
    MAX(0,d.total_lines_seen-COALESCE(r.lines,0)) AS total_lines_seen,
    MAX(0,d.total_tokens_seen-COALESCE(r.tokens,0)) AS total_tokens_seen,
    MAX(0,d.total_cards-COALESCE(r.cards,0)) AS total_cards,NULL AS lookups,NULL AS hits
  FROM imm_daily_rollups d JOIN imm_videos v ON v.video_id=d.video_id
  LEFT JOIN imm_lifetime_media m ON m.video_id=d.video_id
  LEFT JOIN counts c ON c.video_id=d.video_id
  LEFT JOIN covered r ON r.video_id=d.video_id AND r.day=d.rollup_day
  LEFT JOIN shifted x ON x.video_id=d.video_id AND x.bucket=d.rollup_day
  WHERE d.total_sessions>COALESCE(r.sessions,0)+COALESCE(x.sessions,0)
    AND (c.sessions IS NULL OR m.total_sessions>c.sessions
         OR d.rollup_day<c.first_day OR r.sessions IS NOT NULL)`;

// A local epoch day already includes the timezone adjustment.
const MONTH_SQL = "CAST(strftime('%Y%m',rollup_day*86400,'unixepoch') AS INTEGER)";

// Recover just the part of an older month's totals that is no longer
// represented by either individual sessions or expired daily counters.
export const LEGACY_MONTHS_SQL = `
  WITH RECURSIVE detail AS (
    SELECT rollup_day,video_id,total_sessions,total_active_min,total_lines_seen,total_tokens_seen,total_cards
    FROM imm_archived_daily
    UNION ALL
    SELECT ${SESSION_DAY_SQL},s.video_id,1,s.active_watched_ms/60000.0,s.lines_seen,s.tokens_seen,s.cards_mined
    FROM imm_sessions s
  ), covered AS (
    SELECT ${MONTH_SQL} AS month,video_id,MIN(rollup_day) first_day,SUM(total_sessions) sessions,
      SUM(total_active_min) minutes,SUM(total_lines_seen) lines,SUM(total_tokens_seen) tokens,SUM(total_cards) cards
    FROM detail GROUP BY 1,2
  ), ${shiftedSessions('month')}
  SELECT m.rollup_month,m.video_id,COALESCE(c.first_day-1,
    CAST(julianday(printf('%04d-%02d-01',m.rollup_month/100,m.rollup_month%100),'+1 month')-2440587.5 AS INTEGER)-1) AS through_day,
    m.total_sessions-COALESCE(c.sessions,0) AS total_sessions,MAX(0,m.total_active_min-COALESCE(c.minutes,0)) AS total_active_min,
    MAX(0,m.total_lines_seen-COALESCE(c.lines,0)) AS total_lines_seen,MAX(0,m.total_tokens_seen-COALESCE(c.tokens,0)) AS total_tokens_seen,
    MAX(0,m.total_cards-COALESCE(c.cards,0)) AS total_cards
  FROM imm_monthly_rollups m JOIN imm_videos v USING(video_id)
  LEFT JOIN covered c ON c.video_id=m.video_id AND c.month=m.rollup_month
  LEFT JOIN shifted x ON x.video_id=m.video_id AND x.bucket=m.rollup_month
  WHERE m.total_sessions>COALESCE(c.sessions,0)+COALESCE(x.sessions,0)`;

// Fold only expired counters. Raw sessions, if retained longer than daily
// history, are still included directly in month queries.
export function archiveExpiredDays(db: DatabaseSync, cutoffDay: number): void {
  db.prepare(
    `INSERT INTO imm_archived_monthly
    SELECT ${MONTH_SQL},video_id,?-1,SUM(total_sessions),SUM(total_active_min),
      SUM(total_lines_seen),SUM(total_tokens_seen),SUM(total_cards)
    FROM imm_archived_daily WHERE rollup_day<? GROUP BY 1,2
    ON CONFLICT(rollup_month,video_id) DO UPDATE SET
      through_day=MAX(through_day,excluded.through_day),
      total_sessions=total_sessions+excluded.total_sessions,
      total_active_min=total_active_min+excluded.total_active_min,
      total_lines_seen=total_lines_seen+excluded.total_lines_seen,
      total_tokens_seen=total_tokens_seen+excluded.total_tokens_seen,
      total_cards=total_cards+excluded.total_cards`,
  ).run(cutoffDay, cutoffDay);
  db.prepare('DELETE FROM imm_archived_daily WHERE rollup_day < ?').run(cutoffDay);
}

function hasArchive(db: Pick<DatabaseSync, 'prepare'>): boolean {
  return Boolean(
    db
      .prepare(
        `SELECT COUNT(*) FROM sqlite_master WHERE type='table'
        AND name IN ('imm_archived_sessions','imm_archived_daily','imm_archived_monthly')
        HAVING COUNT(*)=3`,
      )
      .get(),
  );
}

export function ensureRollupArchive(db: DatabaseSync): void {
  if (!hasArchive(db)) immediateTransaction(db, () => initializeRollupArchive(db));
}

export function initializeRollupArchive(db: Pick<DatabaseSync, 'prepare'>): void {
  if (hasArchive(db)) return;
  db.prepare(
    `CREATE TABLE IF NOT EXISTS imm_archived_daily(
    rollup_day INTEGER NOT NULL, video_id INTEGER NOT NULL REFERENCES imm_videos(video_id) ON DELETE CASCADE,
    total_sessions INTEGER NOT NULL, total_active_min REAL NOT NULL, total_lines_seen INTEGER NOT NULL,
    total_tokens_seen INTEGER NOT NULL, total_cards INTEGER NOT NULL, lookups INTEGER, hits INTEGER,
    PRIMARY KEY(rollup_day,video_id)
  ) WITHOUT ROWID`,
  ).run();
  const hasDaily = db.prepare('SELECT 1 FROM imm_daily_rollups LIMIT 1').get();
  const hasMonthly = db.prepare('SELECT 1 FROM imm_monthly_rollups LIMIT 1').get();
  if (hasDaily) {
    db.prepare(`INSERT OR IGNORE INTO imm_archived_daily ${LEGACY_ARCHIVE_SQL}`).run();
  }
  // The lifetime ledger outlives both retention windows. Keep the identity,
  // without playback data, for as long as the video can be synced again.
  db.prepare(
    `CREATE TABLE IF NOT EXISTS imm_archived_sessions(
    session_uuid TEXT PRIMARY KEY, video_id INTEGER NOT NULL REFERENCES imm_videos(video_id) ON DELETE CASCADE,
    rollup_day INTEGER NOT NULL
  ) WITHOUT ROWID`,
  ).run();
  db.prepare(
    `CREATE TABLE IF NOT EXISTS imm_archived_monthly(
    rollup_month INTEGER NOT NULL, video_id INTEGER NOT NULL REFERENCES imm_videos(video_id) ON DELETE CASCADE,
    through_day INTEGER NOT NULL, total_sessions INTEGER NOT NULL,total_active_min REAL NOT NULL,
    total_lines_seen INTEGER NOT NULL,total_tokens_seen INTEGER NOT NULL,total_cards INTEGER NOT NULL,
    PRIMARY KEY(rollup_month,video_id)
  ) WITHOUT ROWID`,
  ).run();
  if (hasMonthly) {
    db.prepare(`INSERT OR IGNORE INTO imm_archived_monthly ${LEGACY_MONTHS_SQL}`).run();
  }
  if (hasDaily || hasMonthly) {
    // An incremental refresh cannot remove old dates, especially after
    // telemetry expires. Queue the normal background timezone rebuild.
    db.prepare(
      "INSERT OR IGNORE INTO imm_rollup_state(state_key,state_value) VALUES('rollup_timezone','unknown')",
    ).run();
  }
}

// Called under the retention writer lock, before deleting the same sessions.
// Final session counters survive the independent, shorter telemetry window.
export function archiveExpiredSessions(db: DatabaseSync, cutoff: string): void {
  db.prepare(
    `INSERT OR IGNORE INTO imm_archived_sessions(session_uuid,video_id,rollup_day)
    SELECT s.session_uuid,s.video_id,${SESSION_DAY_SQL}
    FROM imm_sessions s WHERE s.ended_at_ms IS NOT NULL AND s.ended_at_ms < ?`,
  ).run(cutoff);
  db.prepare(
    `INSERT INTO imm_archived_daily
    SELECT ${SESSION_DAY_SQL},s.video_id,COUNT(*),SUM(s.active_watched_ms)/60000.0,
      SUM(s.lines_seen),SUM(s.tokens_seen),SUM(s.cards_mined),SUM(s.lookup_count),SUM(s.lookup_hits)
    FROM imm_sessions s WHERE s.ended_at_ms IS NOT NULL AND s.ended_at_ms < ?
    GROUP BY 1,2
    ON CONFLICT(rollup_day,video_id) DO UPDATE SET
      total_sessions=total_sessions+excluded.total_sessions,
      total_active_min=total_active_min+excluded.total_active_min,
      total_lines_seen=total_lines_seen+excluded.total_lines_seen,
      total_tokens_seen=total_tokens_seen+excluded.total_tokens_seen,
      total_cards=total_cards+excluded.total_cards,
      lookups=COALESCE(lookups,0)+excluded.lookups,hits=COALESCE(hits,0)+excluded.hits`,
  ).run(cutoff);
}
