import { legacyArchiveQuery } from '../immersion-tracker/rollup-archive';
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

export function readActiveDays(local: SyncDb): Set<number> {
  const rows = selectAll(
    local,
    `SELECT ${LOCAL_DAY_EXPR} AS day FROM imm_sessions WHERE ended_at_ms IS NOT NULL
    UNION SELECT rollup_day FROM imm_archived_daily
    UNION SELECT rollup_day FROM imm_archived_sessions`,
  );
  return new Set(rows.map((row) => Number(row.day)));
}

// Copy a peer's expired history before importing its retained sessions.
// Only disjoint groups can be combined. Older archives have no identities,
// and even a known overlap cannot be subtracted from a combined total.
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
  const hasDaily = tableExists(remote, 'imm_archived_daily');
  const hasMonthly = tableExists(remote, 'imm_archived_monthly');
  const source = { prepare: (sql: string) => remote.query(sql) };
  const daily = hasDaily ? undefined : legacyArchiveQuery(source, 'day');
  const rows = daily
    ? selectAll(remote, daily.sql, daily.params)
    : selectAll(remote, 'SELECT * FROM imm_archived_daily');
  const dailyKeys = new Set(rows.map((row) => `${row.video_id}:${row.rollup_day}`));
  // Expired IDs (folded=2) only prevent local replay. Older snapshots can
  // lack the folded column, so filter after reading the rows.
  const identities = tableExists(remote, 'imm_archived_sessions')
    ? selectAll(remote, 'SELECT * FROM imm_archived_sessions').filter((row) => row.folded !== 2)
    : [];
  const known = local.query(`SELECT 1 FROM imm_sessions WHERE session_uuid=?
    UNION ALL SELECT 1 FROM imm_archived_sessions WHERE session_uuid=? LIMIT 1`);
  const overlappingDays = new Set<string>();
  const dailyMembers = new Map<string, number>();
  // A late session can expire into a daily row below an existing monthly
  // cutoff. Preserve its actual membership, even when another session from
  // the same date was folded into the month earlier.
  const isDaily = (row: (typeof identities)[number]) =>
    Number(row.folded ?? 0) === 0 && dailyKeys.has(`${row.video_id}:${row.rollup_day}`);
  const firstOverlap = new Map<string, number>();
  const copiedDays = new Set<string>();
  const copiedMonths = new Map<string, number>();
  for (const identity of identities) {
    const { session_uuid, video_id, rollup_day } = identity;
    const present = known.get(session_uuid, session_uuid);
    if (isDaily(identity)) {
      const key = `${video_id}:${rollup_day}`;
      if (present) overlappingDays.add(key);
      else dailyMembers.set(key, (dailyMembers.get(key) ?? 0) + 1);
    } else if (present) {
      const key = `${video_id}:${toMonthKey(Number(rollup_day) * 86400000)}`;
      firstOverlap.set(key, Math.min(firstOverlap.get(key) ?? Infinity, Number(rollup_day)));
    }
  }

  // Copy a monthly remainder only into an empty local month. It will be
  // included again when later imports cause this month to be recalculated.
  const localMonth =
    local.query(`SELECT 1 FROM imm_monthly_rollups WHERE video_id=? AND rollup_month=?
    UNION ALL SELECT 1 FROM imm_sessions WHERE video_id=? AND ${LOCAL_MONTH_EXPR}=? LIMIT 1`);
  const insertMonth = local.query(`INSERT OR IGNORE INTO imm_archived_monthly
    (rollup_month,video_id,through_day,total_sessions,total_active_min,total_lines_seen,total_tokens_seen,total_cards)
    VALUES(?,?,?,?,?,?,?,?)`);
  const monthly = hasMonthly ? undefined : legacyArchiveQuery(source, 'month', daily);
  const months = monthly
    ? selectAll(remote, monthly.sql, monthly.params)
    : selectAll(remote, 'SELECT * FROM imm_archived_monthly');
  const monthGroups: Array<{ rollupMonth: number; videoId: number }> = [];
  for (const row of months) {
    const videoId = videoIdMap.get(Number(row.video_id));
    const key = `${row.video_id}:${row.rollup_month}`;
    if (
      videoId === undefined ||
      (firstOverlap.get(key) ?? Infinity) <= Number(row.through_day) ||
      localMonth.get(videoId, row.rollup_month, videoId, row.rollup_month)
    )
      continue;
    if (
      !insertMonth.run(
        row.rollup_month,
        videoId,
        row.through_day,
        row.total_sessions,
        row.total_active_min,
        row.total_lines_seen,
        row.total_tokens_seen,
        row.total_cards,
      ).changes
    )
      continue;
    copiedMonths.set(key, Number(row.through_day));
    monthGroups.push({ videoId, rollupMonth: Number(row.rollup_month) });
    summary.monthlyRollupsCopied++;
  }
  // A peer may archive another session below a cutoff we copied earlier.
  // Only bypass that cutoff when both totals have a complete UUID ledger.
  const coveredMonths = new Map<string, { through: number; identified: boolean }>();
  if (rows.length) {
    for (const month of selectAll(
      local,
      `WITH members AS (
      SELECT video_id, CAST(strftime('%Y%m',rollup_day*86400,'unixepoch') AS INTEGER) rollup_month,
        COUNT(*) n FROM imm_archived_sessions WHERE folded=1 GROUP BY 1,2
    ) SELECT video_id,rollup_month,through_day,total_sessions,n FROM imm_archived_monthly
      LEFT JOIN members USING(video_id,rollup_month)`,
    )) {
      coveredMonths.set(`${month.video_id}:${month.rollup_month}`, {
        through: Number(month.through_day),
        identified: month.n === month.total_sessions,
      });
    }
  }
  const insertArchive = local.query(`INSERT OR IGNORE INTO imm_archived_daily
    (rollup_day,video_id,total_sessions,total_active_min,total_lines_seen,total_tokens_seen,total_cards,lookups,hits,legacy_hit_rate)
    VALUES(?,?,?,?,?,?,?,?,?,?)`);
  const copied: RollupGroup[] = [];
  const activeDays = rows.length || copiedMonths.size ? readActiveDays(local) : new Set<number>();
  const initialDays = activeDays.size;
  for (const row of rows) {
    const videoId = videoIdMap.get(Number(row.video_id));
    if (videoId === undefined) continue;
    const dayKey = `${row.video_id}:${row.rollup_day}`;
    const rollupDay = Number(row.rollup_day);
    const rollupMonth = toMonthKey(rollupDay * 86400000);
    const month = coveredMonths.get(`${videoId}:${rollupMonth}`);
    if (
      overlappingDays.has(dayKey) ||
      (month &&
        month.through >= rollupDay &&
        !copiedMonths.has(`${row.video_id}:${rollupMonth}`) &&
        (!month.identified || dailyMembers.get(dayKey) !== Number(row.total_sessions))) ||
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
        row.legacy_hit_rate ?? null,
      ).changes
    )
      continue;
    copiedDays.add(dayKey);
    activeDays.add(rollupDay);
    copied.push({ videoId, rollupDay, rollupMonth });
    summary.dailyRollupsCopied++;
  }
  const remember = local.query(
    'INSERT OR IGNORE INTO imm_archived_sessions(session_uuid,video_id,rollup_day,folded,details_pending) VALUES(?,?,?,?,1)',
  );
  for (const identity of identities) {
    const { session_uuid, video_id, rollup_day } = identity;
    const through = copiedMonths.get(`${video_id}:${toMonthKey(Number(rollup_day) * 86400000)}`);
    if (
      isDaily(identity)
        ? copiedDays.has(`${video_id}:${rollup_day}`)
        : through !== undefined && Number(rollup_day) <= through
    ) {
      activeDays.add(Number(rollup_day));
      remember.run(
        session_uuid,
        videoIdMap.get(Number(video_id)),
        rollup_day,
        isDaily(identity) ? 0 : 1,
      );
    }
  }
  if (activeDays.size > initialDays) {
    local
      .query('UPDATE imm_lifetime_global SET active_days=active_days+? WHERE global_id=1')
      .run(activeDays.size - initialDays);
  }
  refreshRollupsForGroupsInTransaction({ prepare: (sql) => local.query(sql) }, copied, monthGroups);
}
