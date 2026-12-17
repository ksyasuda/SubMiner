import { LEGACY_ARCHIVE_SQL } from '../immersion-tracker/rollup-archive';
import { selectAll, type SyncDb } from './libsql-driver';
import {
  refreshRollupsForGroupsInTransaction,
  refreshSessionRollups,
  toMonthKey,
  type RollupGroup,
} from '../immersion-tracker/maintenance';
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

// Copy a peer's expired history before importing its retained sessions.
// Overlapping daily totals have no session IDs to deduplicate, so the local
// copy wins when both machines have history for the same video and day.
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
  const rows = selectAll(
    remote,
    tableExists(remote, 'imm_archived_daily')
      ? 'SELECT * FROM imm_archived_daily'
      : LEGACY_ARCHIVE_SQL,
  );
  const insertArchive = local.query(`INSERT OR IGNORE INTO imm_archived_daily
    (rollup_day,video_id,total_sessions,total_active_min,total_lines_seen,total_tokens_seen,total_cards,lookups,hits)
    VALUES(?,?,?,?,?,?,?,?,?)`);
  const copied: RollupGroup[] = [];
  const activeDays = new Set(
    rows.length
      ? selectAll(
          local,
          `SELECT DISTINCT ${LOCAL_DAY_EXPR} AS day FROM imm_sessions WHERE ended_at_ms IS NOT NULL
    UNION SELECT rollup_day FROM imm_archived_daily`,
        ).map((row) => Number(row.day))
      : [],
  );
  const initialDays = activeDays.size;
  for (const row of rows) {
    const videoId = videoIdMap.get(Number(row.video_id));
    if (
      videoId === undefined ||
      localDailyExists.get(row.rollup_day, videoId) ||
      localDaySessions.get(videoId, row.rollup_day)
    )
      continue;
    if (
      !insertArchive.run(
        row.rollup_day,
        videoId,
        row.total_sessions,
        row.total_active_min,
        row.total_lines_seen,
        row.total_tokens_seen,
        row.total_cards,
        row.lookups ?? null,
        row.hits ?? null,
      ).changes
    )
      continue;
    const rollupDay = Number(row.rollup_day);
    activeDays.add(rollupDay);
    copied.push({ videoId, rollupDay, rollupMonth: toMonthKey(rollupDay * 86400000) });
    summary.dailyRollupsCopied++;
  }
  if (activeDays.size > initialDays) {
    local
      .query('UPDATE imm_lifetime_global SET active_days=active_days+? WHERE global_id=1')
      .run(activeDays.size - initialDays);
  }
  refreshRollupsForGroupsInTransaction({ prepare: (sql) => local.query(sql) }, copied);

  const localMonthlyExists = local.query(
    'SELECT 1 FROM imm_monthly_rollups WHERE rollup_month = ? AND video_id = ? LIMIT 1',
  );
  const insertMonthly = local.query(
    `INSERT INTO imm_monthly_rollups (
       rollup_month, video_id, total_sessions, total_active_min, total_lines_seen,
       total_tokens_seen, total_cards, CREATED_DATE, LAST_UPDATE_DATE
     ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?)`,
  );
  // When every session is available its month will be calculated locally.
  // A peer across a timezone boundary may have stored a different month.
  const historicalMonths = selectAll(
    remote,
    `WITH retained AS (
    SELECT video_id,COUNT(*) AS sessions FROM imm_sessions WHERE ended_at_ms IS NOT NULL GROUP BY video_id
  )
  SELECT r.* FROM imm_monthly_rollups r
  LEFT JOIN retained c USING(video_id)
  LEFT JOIN imm_lifetime_media m USING(video_id)
  WHERE c.sessions IS NULL OR m.total_sessions>c.sessions`,
  );
  for (const row of historicalMonths) {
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
