import { selectAll, type SyncDb } from './libsql-driver';
import { refreshSessionRollups } from '../immersion-tracker/maintenance';
import { tableExists, type SyncMergeSummary } from './shared';

const LOCAL_DAY_EXPR = `CAST(julianday(CAST(started_at_ms AS REAL) / 1000, 'unixepoch', 'localtime') - 2440587.5 AS INTEGER)`;
const LOCAL_MONTH_EXPR = `CAST(strftime('%Y%m', CAST(started_at_ms AS REAL) / 1000, 'unixepoch', 'localtime') AS INTEGER)`;

/**
 * Recompute daily/monthly rollup groups touched by the newly merged sessions
 * from the (now merged) local session + telemetry data. The maintenance
 * watermark is left alone: telemetry newer than it gets recomputed again by
 * the app later, which is idempotent.
 */
export function refreshRollupsForNewSessions(
  local: SyncDb,
  newSessionIds: number[],
  summary: SyncMergeSummary,
): void {
  summary.rollupGroupsRecomputed += refreshSessionRollups(
    { prepare: (sql) => local.query(sql) },
    newSessionIds,
  );
}

/**
 * Sessions are pruned after a retention window, but rollups are kept much
 * longer — the remote's older rollup history can't be reconstructed from
 * merged sessions. Copy remote rollup rows for groups where the local DB has
 * neither a rollup row nor any sessions (i.e. history only the remote knows).
 * Groups both machines have data for are never summed, to avoid
 * double-counting sessions that earlier syncs already shared.
 */
export function copyRemoteOnlyRollups(
  local: SyncDb,
  remote: SyncDb,
  videoIdMap: Map<number, number>,
  summary: SyncMergeSummary,
): void {
  if (!tableExists(remote, 'imm_daily_rollups') || !tableExists(local, 'imm_daily_rollups')) return;

  const localDailyExists = local.query(
    'SELECT 1 FROM imm_daily_rollups WHERE rollup_day = ? AND video_id = ? LIMIT 1',
  );
  const localDaySessions = local.query(
    `SELECT 1 FROM imm_sessions WHERE video_id = ? AND ${LOCAL_DAY_EXPR} = ? LIMIT 1`,
  );
  const localMonthSessions = local.query(
    `SELECT 1 FROM imm_sessions WHERE video_id = ? AND ${LOCAL_MONTH_EXPR} = ? LIMIT 1`,
  );
  // rollup_day is a *local* epoch day, so anchor it at local noon (+43200)
  // before reading its month back: plain UTC midnight lands in the previous
  // civil month for the 1st of a month at any negative UTC offset.
  const localMonthSessionsForDay = local.query(
    `SELECT 1 FROM imm_sessions
     WHERE video_id = ?
       AND ${LOCAL_MONTH_EXPR} = CAST(strftime('%Y%m', CAST(? AS INTEGER) * 86400 + 43200, 'unixepoch', 'localtime') AS INTEGER)
     LIMIT 1`,
  );
  const insertDaily = local.query(
    `INSERT INTO imm_daily_rollups (
       rollup_day, video_id, total_sessions, total_active_min, total_lines_seen,
       total_tokens_seen, total_cards, cards_per_hour, tokens_per_min, lookup_hit_rate,
       CREATED_DATE, LAST_UPDATE_DATE
     ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)`,
  );
  for (const row of selectAll(remote, 'SELECT * FROM imm_daily_rollups')) {
    if (row.video_id === null) continue;
    const localVideoId = videoIdMap.get(Number(row.video_id));
    if (localVideoId === undefined) continue;
    if (localDailyExists.get(row.rollup_day, localVideoId)) continue;
    if (localDaySessions.get(localVideoId, row.rollup_day)) continue;
    if (localMonthSessionsForDay.get(localVideoId, row.rollup_day)) continue;
    insertDaily.run(
      row.rollup_day,
      localVideoId,
      row.total_sessions,
      row.total_active_min,
      row.total_lines_seen,
      row.total_tokens_seen,
      row.total_cards,
      row.cards_per_hour,
      row.tokens_per_min,
      row.lookup_hit_rate,
      row.CREATED_DATE,
      row.LAST_UPDATE_DATE,
    );
    summary.dailyRollupsCopied += 1;
  }

  const localMonthlyExists = local.query(
    'SELECT 1 FROM imm_monthly_rollups WHERE rollup_month = ? AND video_id = ? LIMIT 1',
  );
  const insertMonthly = local.query(
    `INSERT INTO imm_monthly_rollups (
       rollup_month, video_id, total_sessions, total_active_min, total_lines_seen,
       total_tokens_seen, total_cards, CREATED_DATE, LAST_UPDATE_DATE
     ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?)`,
  );
  for (const row of selectAll(remote, 'SELECT * FROM imm_monthly_rollups')) {
    if (row.video_id === null) continue;
    const localVideoId = videoIdMap.get(Number(row.video_id));
    if (localVideoId === undefined) continue;
    if (localMonthlyExists.get(row.rollup_month, localVideoId)) continue;
    if (localMonthSessions.get(localVideoId, row.rollup_month)) continue;
    insertMonthly.run(
      row.rollup_month,
      localVideoId,
      row.total_sessions,
      row.total_active_min,
      row.total_lines_seen,
      row.total_tokens_seen,
      row.total_cards,
      row.CREATED_DATE,
      row.LAST_UPDATE_DATE,
    );
    summary.monthlyRollupsCopied += 1;
  }
}
