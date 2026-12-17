import { immediateTransaction, type DatabaseSync } from './sqlite';

export const SESSION_DAY_SQL = `CAST(julianday(CAST(s.started_at_ms AS REAL)/1000, 'unixepoch', 'localtime') - 2440587.5 AS INTEGER)`;

// The last processed sample includes sessions starting at that instant.
// Sync can refresh one day or month without advancing the global watermark.
// For playback still in progress at that cutoff, legacy totals used the
// highest counters sampled so far. Only those sessions need telemetry.
function rolledSessions(period: 'day' | 'month'): string {
  const table = period === 'day' ? 'imm_daily_rollups' : 'imm_monthly_rollups';
  const key =
    period === 'day'
      ? SESSION_DAY_SQL
      : "CAST(strftime('%Y%m',s.started_at_ms/1000,'unixepoch','localtime') AS INTEGER)";
  return `watermark AS (
    SELECT COALESCE(MAX(CAST(state_value AS INTEGER)),0) AS sample
    FROM imm_rollup_state WHERE state_key='last_rollup_sample_ms'
  ), session_cutoffs AS (
    SELECT s.session_id,s.video_id,s.started_at_ms,s.ended_at_ms,
      s.active_watched_ms,s.lines_seen,s.tokens_seen,s.cards_mined,w.sample,
      MAX(w.sample,COALESCE(CAST(r.LAST_UPDATE_DATE AS INTEGER),0)) AS cutoff
    FROM imm_sessions s CROSS JOIN watermark w
    LEFT JOIN ${table} r ON r.video_id=s.video_id AND r.rollup_${period}=${key}
  ), rolled AS (
    SELECT s.session_id,s.video_id,s.started_at_ms,
      COALESCE(MAX(t.active_watched_ms),s.active_watched_ms) AS active_watched_ms,
      COALESCE(MAX(t.lines_seen),s.lines_seen) AS lines_seen,
      COALESCE(MAX(t.tokens_seen),s.tokens_seen) AS tokens_seen,
      COALESCE(MAX(t.cards_mined),s.cards_mined) AS cards_mined
    FROM session_cutoffs s
    LEFT JOIN imm_session_telemetry t ON t.session_id=CASE
      WHEN s.cutoff>0 AND (s.ended_at_ms IS NULL OR CAST(s.ended_at_ms AS INTEGER)>s.cutoff)
      THEN s.session_id END
      AND CAST(t.sample_ms AS INTEGER)<=s.cutoff
    WHERE s.sample=0 OR CAST(s.started_at_ms AS INTEGER)<=s.cutoff
    GROUP BY s.session_id
  )`;
}

// Legacy rollups did not record a timezone. UTC-12, UTC and UTC+14 span
// every possible calendar date for a timestamp, including date-line moves.
// Only a shortfall in the saved local total can explain an adjacent surplus.
// Cap candidate counts at that shortfall. Monthly coverage also includes
// archived days, which already account for part of the saved month.
function shiftCandidates(period: 'day' | 'month'): string {
  const key = (zone: string) =>
    period === 'day'
      ? `CAST(julianday(s.started_at_ms/1000,'unixepoch',${zone})-2440587.5 AS INTEGER)`
      : `CAST(strftime('%Y%m',s.started_at_ms/1000,'unixepoch',${zone}) AS INTEGER)`;
  const table = period === 'day' ? 'imm_daily_rollups' : 'imm_monthly_rollups';
  return `offsets(zone) AS (VALUES ('-12 hours'), ('+0 hours'), ('+14 hours')),
    balance AS (
      SELECT c.video_id,c.${period} AS local_period,c.sessions-COALESCE(r.total_sessions,0) AS missing
      FROM covered c LEFT JOIN ${table} r
        ON r.video_id=c.video_id AND r.rollup_${period}=c.${period}
    ), possible AS (
      SELECT DISTINCT s.session_id,s.video_id,s.started_at_ms,${key("'localtime'")} AS local_period,${key('zone')} AS bucket,
        s.active_watched_ms,s.lines_seen,s.tokens_seen,s.cards_mined
      FROM rolled s CROSS JOIN offsets
      WHERE ${key('zone')}<>${key("'localtime'")}
    ), candidates AS (
      SELECT video_id,local_period,bucket,COUNT(*) AS sessions,
        SUM(active_watched_ms)/60000.0 AS minutes,SUM(lines_seen) AS lines,
        SUM(tokens_seen) AS tokens,SUM(cards_mined) AS cards
      FROM possible GROUP BY 1,2,3
    )`;
}

function shiftAllocations(period: 'day' | 'month'): string {
  const table = period === 'day' ? 'imm_daily_rollups' : 'imm_monthly_rollups';
  return `directions AS (
      -- Prefer an exact match, then the larger surplus. A date-line
      -- change can spread one local day across two saved dates.
      -- With a choice of dates, fill the surplus before displacing local
      -- sessions. A sole destination can pass the excess on to another date.
      SELECT x.*,CASE WHEN r.total_sessions>COALESCE(c.sessions,0)
          AND COUNT(*) OVER (PARTITION BY x.video_id,x.local_period)>1
        THEN r.total_sessions-COALESCE(c.sessions,0) ELSE r.total_sessions END AS capacity,
        ROW_NUMBER() OVER (PARTITION BY x.video_id,x.local_period ORDER BY
        (r.total_sessions=x.sessions AND r.total_cards=x.cards AND r.total_lines_seen=x.lines
         AND r.total_tokens_seen=x.tokens AND ABS(r.total_active_min-x.minutes)<0.000001) DESC,
        r.total_sessions-COALESCE(c.sessions,0) DESC,x.bucket DESC) AS preference
      FROM candidates x JOIN ${table} r ON r.video_id=x.video_id AND r.rollup_${period}=x.bucket
      LEFT JOIN covered c ON c.video_id=x.video_id AND c.${period}=x.bucket
      WHERE r.total_sessions>0
    ), ranked AS (
      -- Give each saved date only as many sessions as it can represent.
      SELECT p.*,x.preference,x.capacity,ROW_NUMBER() OVER (
        PARTITION BY p.video_id,p.local_period,p.bucket
        ORDER BY CASE WHEN p.bucket<p.local_period THEN CAST(p.started_at_ms AS INTEGER)
          ELSE -CAST(p.started_at_ms AS INTEGER) END,p.session_id) AS position
      FROM possible p JOIN directions x USING(video_id,local_period,bucket)
      WHERE p.video_id IN (SELECT video_id FROM balance WHERE missing>0)
    ), claimed AS (
      -- A timestamp has at most two nonlocal dates. Reserve the preferred
      -- date first, then fill the other from the remaining sessions.
      SELECT r.*,MAX(preference=1 AND position<=capacity) OVER (PARTITION BY session_id) AS reserved
      FROM ranked r
    ), choices AS (
      SELECT c.*,ROW_NUMBER() OVER (PARTITION BY video_id,local_period,bucket ORDER BY position) AS slot
      FROM claimed c WHERE (preference=1 AND reserved) OR (preference=2 AND NOT reserved)
    )
    SELECT video_id,local_period,bucket,CAST(session_id AS TEXT) AS session_id,missing
    FROM choices JOIN balance USING(video_id,local_period)
    WHERE slot<=capacity
    ORDER BY video_id,local_period,preference,slot`;
}

interface ShiftAllocation {
  video_id: number;
  local_period: number;
  bucket: number;
  session_id: string;
  missing: number;
}

// Each missing session starts one chain. When chains meet, consume the next
// distinct session at that date. A chain cannot displace itself around a cycle.
function allocateShifts(rows: ShiftAllocation[]): string {
  const periods = new Map<string, { choices: ShiftAllocation[]; missing: number; next: number }>();
  const shifted: Record<string, number> = {};
  for (const row of rows) {
    const key = `${row.video_id}:${row.local_period}`;
    let period = periods.get(key);
    if (!period) {
      // Positive balances reserve sessions for this date's own shortfall.
      // Negative ones absorb arrivals before displacing any local sessions.
      period = { choices: [], missing: Math.max(0, row.missing), next: row.missing };
      periods.set(key, period);
    }
    period.choices.push(row);
  }
  for (const { choices, missing } of periods.values()) {
    for (const seed of choices.slice(0, missing)) {
      const seen = new Set<number>();
      let row: ShiftAllocation | undefined = seed;
      while (row) {
        seen.add(row.local_period);
        shifted[row.session_id] = row.bucket;
        if (seen.has(row.bucket)) break;
        const target = periods.get(`${row.video_id}:${row.bucket}`);
        if (!target) break;
        const slot = target.next++;
        if (slot < 0) break;
        row = target.choices[slot];
      }
    }
  }
  return JSON.stringify(shifted);
}

function assignedPeriods(period: 'day' | 'month'): string {
  const table = period === 'day' ? 'imm_daily_rollups' : 'imm_monthly_rollups';
  return `shifted AS (
      SELECT s.video_id,j.value AS bucket,COUNT(*) AS sessions,SUM(s.active_watched_ms)/60000.0 AS minutes,
        SUM(s.lines_seen) AS lines,SUM(s.tokens_seen) AS tokens,SUM(s.cards_mined) AS cards
      FROM json_each(?) j CROSS JOIN rolled s ON s.session_id=CAST(j.key AS INTEGER)
      GROUP BY 1,2
    ), matches AS (
      -- A shift into a partly expired period can hide an outgoing shift.
      -- Move the local group only when an unused neighbouring total matches
      -- every metric, and neither side has another possible match.
      -- All-zero counters cannot distinguish one empty session from another.
      SELECT a.video_id,a.local_period,a.bucket,
        COUNT(*) OVER (PARTITION BY a.video_id,a.local_period) AS destinations,
        COUNT(*) OVER (PARTITION BY a.video_id,a.bucket) AS sources
      FROM candidates a
      JOIN shifted x ON x.video_id=a.video_id AND x.bucket=a.local_period
      JOIN balance b USING(video_id,local_period)
      JOIN ${table} r ON r.video_id=a.video_id AND r.rollup_${period}=a.bucket
      JOIN covered c ON c.video_id=a.video_id AND c.${period}=a.local_period
      WHERE b.missing=-x.sessions AND a.sessions=c.sessions
        AND (a.minutes>0 OR a.lines>0 OR a.tokens>0 OR a.cards>0)
        AND r.total_sessions=a.sessions AND r.total_cards=a.cards
        AND r.total_lines_seen=a.lines AND r.total_tokens_seen=a.tokens
        AND ABS(r.total_active_min-a.minutes)<0.000001
        AND NOT EXISTS (SELECT 1 FROM balance v WHERE v.video_id=a.video_id AND v.local_period=a.bucket)
        AND NOT EXISTS (SELECT 1 FROM shifted v WHERE v.video_id=a.video_id AND v.bucket=a.bucket)
    ), assigned AS (
      SELECT c.*,CAST(COALESCE(m.bucket,c.${period}) AS INTEGER) AS original_period
      FROM covered c LEFT JOIN matches m ON m.video_id=c.video_id AND m.local_period=c.${period}
        AND m.destinations=1 AND m.sources=1
    )`;
}

// Counts and metrics must use the same remainder for both daily and
// monthly history. When only part of a candidate group shifted, the old
// aggregate cannot tell us which sessions supplied its metrics.
function remainingTotals(saved: 'd' | 'm', covered: 'r' | 'c'): string {
  return `${saved}.total_sessions-COALESCE(${covered}.sessions,0)-COALESCE(x.sessions,0) AS total_sessions,
    MAX(0,${saved}.total_active_min-COALESCE(${covered}.minutes,0)-COALESCE(x.minutes,0)) AS total_active_min,
    MAX(0,${saved}.total_lines_seen-COALESCE(${covered}.lines,0)-COALESCE(x.lines,0)) AS total_lines_seen,
    MAX(0,${saved}.total_tokens_seen-COALESCE(${covered}.tokens,0)-COALESCE(x.tokens,0)) AS total_tokens_seen,
    MAX(0,${saved}.total_cards-COALESCE(${covered}.cards,0)-COALESCE(x.cards,0)) AS total_cards`;
}

// The first upgrade and snapshots from older trackers have only combined
// daily totals. Subtract the surviving sessions on a partly expired day.
// Retention expires by end time, so an expired day may lie between retained days.
const DAILY_COVERAGE = `${rolledSessions('day')}, covered AS (
    SELECT s.video_id,${SESSION_DAY_SQL} AS day,COUNT(*) AS sessions,
      SUM(s.active_watched_ms)/60000.0 AS minutes,SUM(s.lines_seen) AS lines,
      SUM(s.tokens_seen) AS tokens,SUM(s.cards_mined) AS cards
    FROM rolled s GROUP BY 1,2
  )`;
const DAILY_REMAINDER = `
  SELECT d.rollup_day,d.video_id,${remainingTotals('d', 'r')},NULL AS lookups,NULL AS hits,
    CASE WHEN r.sessions IS NULL AND x.sessions IS NULL THEN d.lookup_hit_rate END AS legacy_hit_rate
  FROM imm_daily_rollups d JOIN imm_videos v ON v.video_id=d.video_id
  LEFT JOIN assigned r ON r.video_id=d.video_id AND r.original_period=d.rollup_day
  LEFT JOIN shifted x ON x.video_id=d.video_id AND x.bucket=d.rollup_day
  WHERE d.total_sessions>COALESCE(r.sessions,0)+COALESCE(x.sessions,0)`;

// A local epoch day already includes the timezone adjustment.
const MONTH_SQL = "CAST(strftime('%Y%m',rollup_day*86400,'unixepoch') AS INTEGER)";

// Recover just the part of an older month's totals that is no longer
// represented by either individual sessions or expired daily counters.
const MONTHLY_COVERAGE = `${rolledSessions('month')}, detail AS (
    SELECT rollup_day,video_id,total_sessions,total_active_min,total_lines_seen,total_tokens_seen,total_cards
    FROM imm_archived_daily
    UNION ALL
    SELECT ${SESSION_DAY_SQL},s.video_id,1,s.active_watched_ms/60000.0,s.lines_seen,s.tokens_seen,s.cards_mined
    FROM rolled s
  ), covered AS (
    SELECT ${MONTH_SQL} AS month,video_id,MIN(rollup_day) first_day,SUM(total_sessions) sessions,
      SUM(total_active_min) minutes,SUM(total_lines_seen) lines,SUM(total_tokens_seen) tokens,SUM(total_cards) cards
    FROM detail GROUP BY 1,2
  )`;
const MONTHLY_REMAINDER = `
  SELECT m.rollup_month,m.video_id,COALESCE(c.first_day-1,
    CAST(julianday(printf('%04d-%02d-01',m.rollup_month/100,m.rollup_month%100),'+1 month')-2440587.5 AS INTEGER)-1) AS through_day,
    ${remainingTotals('m', 'c')}
  FROM imm_monthly_rollups m JOIN imm_videos v USING(video_id)
  LEFT JOIN assigned c ON c.video_id=m.video_id AND c.original_period=m.rollup_month
  LEFT JOIN shifted x ON x.video_id=m.video_id AND x.bucket=m.rollup_month
  WHERE m.total_sessions>COALESCE(c.sessions,0)+COALESCE(x.sessions,0)`;

interface ArchiveQuery {
  sql: string;
  params: string[];
}

// Read-only snapshots can lack both archive tables. In that case the daily
// remainders supply the expired part of the monthly coverage.
export function legacyArchiveQuery(
  db: Pick<DatabaseSync, 'prepare'>,
  period: 'day' | 'month',
  daily?: ArchiveQuery,
): ArchiveQuery {
  const coverage = period === 'day' ? DAILY_COVERAGE : MONTHLY_COVERAGE;
  const remainder = period === 'day' ? DAILY_REMAINDER : MONTHLY_REMAINDER;
  const archive = daily ? `imm_archived_daily AS (${daily.sql}),` : '';
  const prefix = `WITH ${archive} ${coverage}, ${shiftCandidates(period)}`;
  const params = daily?.params ?? [];
  const rows = db
    .prepare(`${prefix}, ${shiftAllocations(period)}`)
    .all(...params) as ShiftAllocation[];
  return {
    sql: `${prefix}, ${assignedPeriods(period)} ${remainder}`,
    params: [...params, allocateShifts(rows)],
  };
}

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
  db.prepare('UPDATE imm_archived_sessions SET folded=1 WHERE folded=0 AND rollup_day<?').run(
    cutoffDay,
  );
  db.prepare('DELETE FROM imm_archived_daily WHERE rollup_day < ?').run(cutoffDay);
}

function archiveLayout(db: Pick<DatabaseSync, 'prepare'>) {
  const columns = db.prepare('SELECT name FROM pragma_table_info(?)');
  const daily = columns.all('imm_archived_daily') as { name: string }[];
  const sessions = columns.all('imm_archived_sessions') as { name: string }[];
  // libsql can reuse the preceding .all() result when switching to .get().
  const hasMonthly = columns.all('imm_archived_monthly').length > 0;
  const hasRate = daily.some((column) => column.name === 'legacy_hit_rate');
  const hasFolded = sessions.some((column) => column.name === 'folded');
  const hasPending = sessions.some((column) => column.name === 'details_pending');
  return {
    ready: hasRate && hasFolded && hasPending && hasMonthly,
    hasDaily: daily.length > 0,
    hasSessions: sessions.length > 0,
    hasMonthly,
    hasRate,
    hasFolded,
    hasPending,
  };
}

export function ensureRollupArchive(db: DatabaseSync): void {
  if (!archiveLayout(db).ready) immediateTransaction(db, () => initializeRollupArchive(db));
}

export function initializeRollupArchive(db: Pick<DatabaseSync, 'prepare'>): void {
  const archive = archiveLayout(db);
  if (archive.ready) return;
  db.prepare(
    `CREATE TABLE IF NOT EXISTS imm_archived_daily(
    rollup_day INTEGER NOT NULL, video_id INTEGER NOT NULL REFERENCES imm_videos(video_id) ON DELETE CASCADE,
    total_sessions INTEGER NOT NULL, total_active_min REAL NOT NULL, total_lines_seen INTEGER NOT NULL,
    total_tokens_seen INTEGER NOT NULL, total_cards INTEGER NOT NULL, lookups INTEGER, hits INTEGER, legacy_hit_rate REAL,
    PRIMARY KEY(rollup_day,video_id)
  ) WITHOUT ROWID`,
  ).run();
  if (archive.hasDaily && !archive.hasRate) {
    db.prepare('ALTER TABLE imm_archived_daily ADD COLUMN legacy_hit_rate REAL').run();
  }
  // The first schema 29 build only archived days. Fill gaps in that
  // archive once, without inferring history again for later builds.
  const inferDaily =
    (!archive.hasDaily || (!archive.hasRate && !archive.hasMonthly)) &&
    db.prepare('SELECT 1 FROM imm_daily_rollups LIMIT 1').get();
  const inferMonthly =
    !archive.hasMonthly && db.prepare('SELECT 1 FROM imm_monthly_rollups LIMIT 1').get();
  if (inferDaily) {
    const query = legacyArchiveQuery(db, 'day');
    db.prepare(`INSERT OR IGNORE INTO imm_archived_daily ${query.sql}`).run(...query.params);
  }
  // The lifetime ledger outlives both retention windows. Keep the identity,
  // without playback data, for as long as the video can be synced again.
  db.prepare(
    `CREATE TABLE IF NOT EXISTS imm_archived_sessions(
    session_uuid TEXT PRIMARY KEY, video_id INTEGER NOT NULL REFERENCES imm_videos(video_id) ON DELETE CASCADE,
    rollup_day INTEGER NOT NULL, folded INTEGER NOT NULL DEFAULT 0, details_pending INTEGER NOT NULL DEFAULT 0
  ) WITHOUT ROWID`,
  ).run();
  if (archive.hasSessions && !archive.hasFolded) {
    db.prepare(
      'ALTER TABLE imm_archived_sessions ADD COLUMN folded INTEGER NOT NULL DEFAULT 0',
    ).run();
    db.prepare(
      `UPDATE imm_archived_sessions AS s SET folded=1 WHERE NOT EXISTS (
      SELECT 1 FROM imm_archived_daily d WHERE d.video_id=s.video_id AND d.rollup_day=s.rollup_day)`,
    ).run();
  }
  if (archive.hasSessions && !archive.hasPending) {
    db.prepare(
      'ALTER TABLE imm_archived_sessions ADD COLUMN details_pending INTEGER NOT NULL DEFAULT 0',
    ).run();
  }
  db.prepare(
    `CREATE TABLE IF NOT EXISTS imm_archived_monthly(
    rollup_month INTEGER NOT NULL, video_id INTEGER NOT NULL REFERENCES imm_videos(video_id) ON DELETE CASCADE,
    through_day INTEGER NOT NULL, total_sessions INTEGER NOT NULL,total_active_min REAL NOT NULL,
    total_lines_seen INTEGER NOT NULL,total_tokens_seen INTEGER NOT NULL,total_cards INTEGER NOT NULL,
    PRIMARY KEY(rollup_month,video_id)
  ) WITHOUT ROWID`,
  ).run();
  if (inferMonthly) {
    const query = legacyArchiveQuery(db, 'month');
    db.prepare(`INSERT OR IGNORE INTO imm_archived_monthly ${query.sql}`).run(...query.params);
  }
  if (inferDaily || inferMonthly) {
    // An incremental refresh cannot remove old dates, especially after
    // telemetry expires. Queue the normal background timezone rebuild.
    db.prepare(
      "INSERT OR REPLACE INTO imm_rollup_state(state_key,state_value) VALUES('rollup_timezone','unknown')",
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
      SUM(s.lines_seen),SUM(s.tokens_seen),SUM(s.cards_mined),SUM(s.lookup_count),SUM(s.lookup_hits),NULL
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
