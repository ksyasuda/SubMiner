import { immediateTransaction, type DatabaseSync } from './sqlite';
import { archiveExpiredDays, archiveExpiredSessions, SESSION_DAY_SQL } from './rollup-archive';
import { nowMs } from './time';
import {
  forEachIdChunk,
  makePlaceholders,
  subtractDbTimestamp,
  toDbTimestamp,
} from './query-shared';

const ROLLUP_STATE_KEY = 'last_rollup_sample_ms';
const DAILY_MS = 86_400_000;
const ZERO_ID = 0;

interface RollupStateRow {
  state_value: string;
}

interface RollupGroupRow {
  rollup_day: number;
  rollup_month: number;
  video_id: number;
}

interface RollupTelemetryResult {
  maxSampleMs: number | null;
}

export interface RollupGroup {
  rollupDay: number;
  rollupMonth: number;
  videoId: number;
}

interface RawRetentionResult {
  deletedSessionEvents: number;
  deletedTelemetryRows: number;
  deletedEndedSessions: number;
}

export function toMonthKey(timestampMs: number): number {
  const epochDay = Math.floor(timestampMs / DAILY_MS);
  const z = epochDay + 719468;
  const era = Math.floor(z / 146097);
  const doe = z - era * 146097;
  const yoe = Math.floor(
    (doe - Math.floor(doe / 1460) + Math.floor(doe / 36524) - Math.floor(doe / 146096)) / 365,
  );
  let year = yoe + era * 400;
  const doy = doe - (365 * yoe + Math.floor(yoe / 4) - Math.floor(yoe / 100));
  const mp = Math.floor((5 * doy + 2) / 153);
  const month = mp + (mp < 10 ? 3 : -9);
  if (month <= 2) {
    year += 1;
  }
  return year * 100 + month;
}

export function pruneRawRetention(
  db: DatabaseSync,
  currentMs: number,
  policy: {
    eventsRetentionMs: number;
    telemetryRetentionMs: number;
    sessionsRetentionMs: number;
    eventsRetentionDays?: number;
    telemetryRetentionDays?: number;
    sessionsRetentionDays?: number;
  },
): RawRetentionResult {
  const resolveCutoff = (retentionMs: number, retentionDays: number | undefined): string => {
    if (retentionDays !== undefined) {
      return subtractDbTimestamp(currentMs, BigInt(retentionDays) * 86_400_000n);
    }
    return subtractDbTimestamp(currentMs, retentionMs);
  };

  const deletedSessionEvents = Number.isFinite(policy.eventsRetentionMs)
    ? (
        db
          .prepare(`DELETE FROM imm_session_events WHERE CAST(ts_ms AS REAL) < CAST(? AS REAL)`)
          .run(resolveCutoff(policy.eventsRetentionMs, policy.eventsRetentionDays)) as {
          changes: number;
        }
      ).changes
    : 0;
  const deletedTelemetryRows = Number.isFinite(policy.telemetryRetentionMs)
    ? (
        db
          .prepare(`DELETE FROM imm_session_telemetry WHERE sample_ms < ?`)
          .run(resolveCutoff(policy.telemetryRetentionMs, policy.telemetryRetentionDays)) as {
          changes: number;
        }
      ).changes
    : 0;
  let deletedEndedSessions = 0;
  if (Number.isFinite(policy.sessionsRetentionMs)) {
    const cutoff = resolveCutoff(policy.sessionsRetentionMs, policy.sessionsRetentionDays);
    archiveExpiredSessions(db, cutoff);
    deletedEndedSessions = db
      .prepare('DELETE FROM imm_sessions WHERE ended_at_ms IS NOT NULL AND ended_at_ms < ?')
      .run(cutoff).changes;
  }

  return {
    deletedSessionEvents,
    deletedTelemetryRows,
    deletedEndedSessions,
  };
}

export interface RollupRetention {
  dailyRollupRetentionMs: number;
  monthlyRollupRetentionMs: number;
}

export function pruneRollupRetention(
  db: DatabaseSync,
  currentMs: number,
  policy: RollupRetention,
): { deletedDailyRows: number; deletedMonthlyRows: number } {
  if (Number.isFinite(policy.dailyRollupRetentionMs)) {
    archiveExpiredDays(db, Math.floor((currentMs - policy.dailyRollupRetentionMs) / DAILY_MS));
  }
  if (Number.isFinite(policy.monthlyRollupRetentionMs)) {
    const firstMonth = toMonthKey(currentMs - policy.monthlyRollupRetentionMs);
    // Retain UUIDs for deduplication, but end their membership before a
    // later sync can reuse this month. Expired details stay expired too.
    const firstDay = Date.UTC(Math.floor(firstMonth / 100), (firstMonth % 100) - 1, 1) / DAILY_MS;
    db.prepare(
      'UPDATE imm_archived_sessions SET folded=2, details_pending=0 WHERE folded=1 AND rollup_day < ?',
    ).run(firstDay);
    db.prepare('DELETE FROM imm_archived_monthly WHERE rollup_month < ?').run(firstMonth);
  }
  const deletedDailyRows = Number.isFinite(policy.dailyRollupRetentionMs)
    ? (
        db
          .prepare(`DELETE FROM imm_daily_rollups WHERE rollup_day < ?`)
          .run(Math.floor((currentMs - policy.dailyRollupRetentionMs) / DAILY_MS)) as {
          changes: number;
        }
      ).changes
    : 0;
  const deletedMonthlyRows = Number.isFinite(policy.monthlyRollupRetentionMs)
    ? (
        db
          .prepare(`DELETE FROM imm_monthly_rollups WHERE rollup_month < ?`)
          .run(toMonthKey(currentMs - policy.monthlyRollupRetentionMs)) as {
          changes: number;
        }
      ).changes
    : 0;

  return {
    deletedDailyRows,
    deletedMonthlyRows,
  };
}

function getLastRollupSampleMs(db: DatabaseSync): string {
  const row = db
    .prepare(`SELECT state_value FROM imm_rollup_state WHERE state_key = ? LIMIT 1`)
    .get(ROLLUP_STATE_KEY) as unknown as RollupStateRow | null;
  return row ? row.state_value : String(ZERO_ID);
}

function setLastRollupSampleMs(db: DatabaseSync, sampleMs: number | bigint | string): void {
  db.prepare(
    `INSERT INTO imm_rollup_state (state_key, state_value)
       VALUES (?, ?)
       ON CONFLICT(state_key) DO UPDATE SET state_value = excluded.state_value`,
  ).run(ROLLUP_STATE_KEY, sampleMs);
}

function saveRollupZone(db: DatabaseSync, zone: string): void {
  db.prepare(
    "INSERT OR REPLACE INTO imm_rollup_state(state_key,state_value) VALUES('rollup_timezone',?)",
  ).run(zone);
}

// Archived counters keep their original dates. Retained sessions use the
// current timezone. Only active sessions need a telemetry scan. Daily queries
// pass a null month to exclude counters that outlived their daily detail.
const ROLLUP_TOTALS_SQL = `
  WITH metrics(sessions,minutes,lines,tokens,cards,lookups,hits,legacy_rate) AS (
    SELECT total_sessions,total_active_min,total_lines_seen,total_tokens_seen,total_cards,lookups,hits,legacy_hit_rate
    FROM imm_archived_daily WHERE video_id=? AND rollup_day>=? AND rollup_day<?
    UNION ALL
    SELECT 1,COALESCE(MAX(t.active_watched_ms),s.active_watched_ms,0)/60000.0,
      COALESCE(MAX(t.lines_seen),s.lines_seen,0),COALESCE(MAX(t.tokens_seen),s.tokens_seen,0),
      COALESCE(MAX(t.cards_mined),s.cards_mined,0),COALESCE(MAX(t.lookup_count),s.lookup_count,0),
      COALESCE(MAX(t.lookup_hits),s.lookup_hits,0),NULL
    FROM imm_sessions s LEFT JOIN imm_session_telemetry t ON t.session_id=CASE WHEN s.ended_at_ms IS NULL THEN s.session_id END
    WHERE s.video_id=? AND ${SESSION_DAY_SQL}>=? AND ${SESSION_DAY_SQL}<?
    GROUP BY s.session_id
    UNION ALL
    SELECT total_sessions,total_active_min,total_lines_seen,total_tokens_seen,total_cards,NULL,NULL,NULL
    FROM imm_archived_monthly WHERE video_id=? AND rollup_month=?
  ), totals AS (
    SELECT SUM(sessions) sessions,SUM(minutes) minutes,SUM(lines) lines,SUM(tokens) tokens,
      SUM(cards) cards,SUM(lookups) lookups,SUM(hits) hits,MAX(legacy_rate) legacy_rate FROM metrics
  )`;

function upsertDailyRollupsForGroups(
  db: Pick<DatabaseSync, 'prepare'>,
  groups: Array<{ rollupDay: number; videoId: number }>,
  rollupNowMs: number | string,
): void {
  if (groups.length === 0) {
    return;
  }

  const upsertStmt = db.prepare(`
    ${ROLLUP_TOTALS_SQL}
    INSERT INTO imm_daily_rollups (
      rollup_day, video_id, total_sessions, total_active_min, total_lines_seen, total_tokens_seen,
      total_cards, cards_per_hour, tokens_per_min, lookup_hit_rate, CREATED_DATE, LAST_UPDATE_DATE
    )
    SELECT ?, ?, sessions, minutes, lines, tokens, cards,
      cards*60.0/NULLIF(minutes,0), tokens*1.0/NULLIF(minutes,0),
      CASE WHEN lookups > 0 THEN hits*1.0/lookups ELSE legacy_rate END, ?, ?
    FROM totals WHERE sessions > 0
    ON CONFLICT (rollup_day, video_id) DO UPDATE SET
      total_sessions = excluded.total_sessions,
      total_active_min = excluded.total_active_min,
      total_lines_seen = excluded.total_lines_seen,
      total_tokens_seen = excluded.total_tokens_seen,
      total_cards = excluded.total_cards,
      cards_per_hour = excluded.cards_per_hour,
      tokens_per_min = excluded.tokens_per_min,
      lookup_hit_rate = excluded.lookup_hit_rate,
      CREATED_DATE = COALESCE(imm_daily_rollups.CREATED_DATE, excluded.CREATED_DATE),
      LAST_UPDATE_DATE = excluded.LAST_UPDATE_DATE
  `);

  for (const { rollupDay, videoId } of groups) {
    upsertStmt.run(
      videoId,
      rollupDay,
      rollupDay + 1,
      videoId,
      rollupDay,
      rollupDay + 1,
      videoId,
      null,
      rollupDay,
      videoId,
      rollupNowMs,
      rollupNowMs,
    );
  }
}

function upsertMonthlyRollupsForGroups(
  db: Pick<DatabaseSync, 'prepare'>,
  groups: Array<{ rollupMonth: number; videoId: number }>,
  rollupNowMs: number | string,
): void {
  if (groups.length === 0) {
    return;
  }

  const upsertStmt = db.prepare(`
    ${ROLLUP_TOTALS_SQL}
    INSERT INTO imm_monthly_rollups (
      rollup_month, video_id, total_sessions, total_active_min, total_lines_seen,
      total_tokens_seen, total_cards, CREATED_DATE, LAST_UPDATE_DATE
    )
    SELECT ?, ?, sessions, minutes, lines, tokens, cards, ?, ?
    FROM totals WHERE sessions > 0
    ON CONFLICT (rollup_month, video_id) DO UPDATE SET
      total_sessions = excluded.total_sessions,
      total_active_min = excluded.total_active_min,
      total_lines_seen = excluded.total_lines_seen,
      total_tokens_seen = excluded.total_tokens_seen,
      total_cards = excluded.total_cards,
      CREATED_DATE = COALESCE(imm_monthly_rollups.CREATED_DATE, excluded.CREATED_DATE),
      LAST_UPDATE_DATE = excluded.LAST_UPDATE_DATE
  `);

  for (const { rollupMonth, videoId } of groups) {
    const year = Math.floor(rollupMonth / 100);
    const month = rollupMonth % 100;
    const firstDay = Date.UTC(year, month - 1, 1) / DAILY_MS;
    const nextMonth = Date.UTC(year, month, 1) / DAILY_MS;
    upsertStmt.run(
      videoId,
      firstDay,
      nextMonth,
      videoId,
      firstDay,
      nextMonth,
      videoId,
      rollupMonth,
      rollupMonth,
      videoId,
      rollupNowMs,
      rollupNowMs,
    );
  }
}

export function getRollupGroupsForSessions(
  db: Pick<DatabaseSync, 'prepare'>,
  sessionIds: number[],
): RollupGroup[] {
  if (sessionIds.length === 0) {
    return [];
  }

  const placeholders = makePlaceholders(sessionIds);
  const rows = db
    .prepare(
      `
        SELECT DISTINCT
          CAST(julianday(CAST(started_at_ms AS REAL) / 1000, 'unixepoch', 'localtime') - 2440587.5 AS INTEGER) AS rollup_day,
          CAST(strftime('%Y%m', CAST(started_at_ms AS REAL) / 1000, 'unixepoch', 'localtime') AS INTEGER) AS rollup_month,
          video_id
        FROM imm_sessions
        WHERE session_id IN (${placeholders})
      `,
    )
    .all(...sessionIds) as RollupGroupRow[];

  return rows.map((row) => ({
    rollupDay: row.rollup_day,
    rollupMonth: row.rollup_month,
    videoId: row.video_id,
  }));
}

// Call inside the same write transaction as finalization or sync.
export function refreshSessionRollups(
  db: Pick<DatabaseSync, 'prepare'>,
  sessionIds: number[],
): number {
  const groups: RollupGroup[] = [];
  forEachIdChunk(sessionIds, (chunk) => groups.push(...getRollupGroupsForSessions(db, chunk)));
  const unique = dedupeGroups(groups);
  refreshRollupsForGroupsInTransaction(db, unique);
  return unique.length;
}

export function refreshRollupsForGroupsInTransaction(
  db: Pick<DatabaseSync, 'prepare'>,
  groups: RollupGroup[],
  extraMonths: Array<{ rollupMonth: number; videoId: number }> = [],
): void {
  if (!groups.length && !extraMonths.length) {
    return;
  }

  const rollupNowMs = toDbTimestamp(nowMs());
  const dailyGroups = dedupeGroups(
    groups.map((group) => ({
      rollupDay: group.rollupDay,
      videoId: group.videoId,
    })),
  );
  const monthlyGroups = dedupeGroups([
    ...extraMonths,
    ...groups.map(({ rollupMonth, videoId }) => ({ rollupMonth, videoId })),
  ]);
  const deleteDailyStmt = db.prepare(
    'DELETE FROM imm_daily_rollups WHERE rollup_day = ? AND video_id = ?',
  );
  const deleteMonthlyStmt = db.prepare(
    'DELETE FROM imm_monthly_rollups WHERE rollup_month = ? AND video_id = ?',
  );

  for (const { rollupDay, videoId } of dailyGroups) {
    deleteDailyStmt.run(rollupDay, videoId);
  }
  for (const { rollupMonth, videoId } of monthlyGroups) {
    deleteMonthlyStmt.run(rollupMonth, videoId);
  }

  upsertDailyRollupsForGroups(db, dailyGroups, rollupNowMs);
  upsertMonthlyRollupsForGroups(db, monthlyGroups, rollupNowMs);
}

function getAffectedRollupGroups(
  db: DatabaseSync,
  lastRollupSampleMs: number | string,
): Array<{ rollupDay: number; rollupMonth: number; videoId: number }> {
  return (
    db
      .prepare(
        `
          SELECT DISTINCT
            CAST(julianday(s.started_at_ms / 1000, 'unixepoch', 'localtime') - 2440587.5 AS INTEGER) AS rollup_day,
            CAST(strftime('%Y%m', s.started_at_ms / 1000, 'unixepoch', 'localtime') AS INTEGER) AS rollup_month,
            s.video_id AS video_id
          FROM imm_sessions s
          WHERE s.session_id IN (
            SELECT t.session_id FROM imm_session_telemetry t WHERE t.sample_ms >= ?
          )
        `,
      )
      .all(lastRollupSampleMs) as unknown as RollupGroupRow[]
  ).map((row) => ({
    rollupDay: row.rollup_day,
    rollupMonth: row.rollup_month,
    videoId: row.video_id,
  }));
}

function dedupeGroups<T extends { rollupDay?: number; rollupMonth?: number; videoId: number }>(
  groups: Array<T>,
): Array<T> {
  const seen = new Set<string>();
  const result: Array<T> = [];
  for (const group of groups) {
    const key = `${group.rollupDay ?? group.rollupMonth}-${group.videoId}`;
    if (seen.has(key)) {
      continue;
    }
    seen.add(key);
    result.push(group);
  }
  return result;
}

function savedRollupZone(db: DatabaseSync): string | undefined {
  const previous = db
    .prepare("SELECT state_value FROM imm_rollup_state WHERE state_key='rollup_timezone'")
    .get() as RollupStateRow | undefined;
  return previous?.state_value;
}

export function rollupZoneChanged(db: DatabaseSync): boolean {
  const previous = savedRollupZone(db);
  return previous !== undefined && previous !== Intl.DateTimeFormat().resolvedOptions().timeZone;
}

export function runRollupMaintenance(
  db: DatabaseSync,
  forceRebuild = false,
  retention?: RollupRetention,
): void {
  const zone = Intl.DateTimeFormat().resolvedOptions().timeZone;
  const previous = savedRollupZone(db);
  if (forceRebuild || (previous && previous !== zone)) {
    // Only a change of timezone can move existing sessions between calendar
    // buckets. Revisit the old dates too, including the previous month.
    immediateTransaction(db, () => {
      rebuildRollupsInTransaction(db);
      if (retention) pruneRollupRetention(db, nowMs(), retention);
      saveRollupZone(db, zone);
    });
    return;
  }
  if (!previous) immediateTransaction(db, () => saveRollupZone(db, zone));

  const rollupNowMs = toDbTimestamp(nowMs());
  const lastRollupSampleMs = getLastRollupSampleMs(db);

  const maxSampleRow = db
    .prepare('SELECT MAX(sample_ms) AS maxSampleMs FROM imm_session_telemetry')
    .get() as unknown as RollupTelemetryResult | null;
  if (!maxSampleRow?.maxSampleMs) return;

  const affectedGroups = getAffectedRollupGroups(db, lastRollupSampleMs);
  if (!affectedGroups.length) return;
  const dailyGroups = dedupeGroups(
    affectedGroups.map((group) => ({
      rollupDay: group.rollupDay,
      videoId: group.videoId,
    })),
  );
  const monthlyGroups = dedupeGroups(
    affectedGroups.map((group) => ({
      rollupMonth: group.rollupMonth,
      videoId: group.videoId,
    })),
  );

  db.exec('BEGIN IMMEDIATE');
  try {
    upsertDailyRollupsForGroups(db, dailyGroups, rollupNowMs);
    upsertMonthlyRollupsForGroups(db, monthlyGroups, rollupNowMs);
    setLastRollupSampleMs(db, toDbTimestamp(maxSampleRow.maxSampleMs ?? ZERO_ID));
    db.exec('COMMIT');
  } catch (error) {
    db.exec('ROLLBACK');
    throw error;
  }
}

export function rebuildRollupsInTransaction(db: DatabaseSync): void {
  // A legacy timezone shift can leave an old month with no daily rows.
  // Recompute it too, including any monthly-only history in the archive.
  const months = db
    .prepare(
      'SELECT rollup_month AS rollupMonth,video_id AS videoId FROM imm_monthly_rollups WHERE video_id IS NOT NULL',
    )
    .all() as Array<{ rollupMonth: number; videoId: number }>;
  const groups = db
    .prepare(
      `SELECT rollup_day,video_id FROM imm_daily_rollups WHERE video_id IS NOT NULL
    UNION SELECT rollup_day,video_id FROM imm_archived_daily
    UNION SELECT ${SESSION_DAY_SQL},s.video_id FROM imm_sessions s`,
    )
    .all() as Array<{ rollup_day: number; video_id: number }>;
  refreshRollupsForGroupsInTransaction(
    db,
    groups.map(({ rollup_day, video_id }) => ({
      rollupDay: rollup_day,
      rollupMonth: toMonthKey(rollup_day * DAILY_MS),
      videoId: video_id,
    })),
    months,
  );
  const row = db
    .prepare('SELECT MAX(sample_ms) AS maxSampleMs FROM imm_session_telemetry')
    .get() as RollupTelemetryResult;
  setLastRollupSampleMs(db, row.maxSampleMs ?? ZERO_ID);
}

export function runOptimizeMaintenance(db: DatabaseSync): void {
  db.exec('PRAGMA optimize');
}
