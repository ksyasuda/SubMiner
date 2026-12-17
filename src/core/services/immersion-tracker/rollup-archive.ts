import { immediateTransaction, type DatabaseSync } from './sqlite';

export const SESSION_DAY_SQL = `CAST(julianday(CAST(s.started_at_ms AS REAL)/1000, 'unixepoch', 'localtime') - 2440587.5 AS INTEGER)`;

// The first upgrade and snapshots from older trackers have only combined
// daily totals. Subtract the surviving sessions on a partly expired day.
// A video whose ledger is complete cannot have expired days, even if its
// retained sessions now fall on different dates in the local timezone.
export const LEGACY_ARCHIVE_SQL = `
  WITH retained AS (
    SELECT s.video_id,${SESSION_DAY_SQL} AS day,COUNT(*) AS sessions,
      SUM(s.active_watched_ms)/60000.0 AS minutes,SUM(s.lines_seen) AS lines,
      SUM(s.tokens_seen) AS tokens,SUM(s.cards_mined) AS cards
    FROM imm_sessions s GROUP BY 1,2
  ), counts AS (
    SELECT video_id,SUM(sessions) AS sessions FROM retained GROUP BY video_id
  )
  SELECT d.rollup_day,d.video_id,d.total_sessions-COALESCE(r.sessions,0) AS total_sessions,
    MAX(0,d.total_active_min-COALESCE(r.minutes,0)) AS total_active_min,
    MAX(0,d.total_lines_seen-COALESCE(r.lines,0)) AS total_lines_seen,
    MAX(0,d.total_tokens_seen-COALESCE(r.tokens,0)) AS total_tokens_seen,
    MAX(0,d.total_cards-COALESCE(r.cards,0)) AS total_cards,NULL AS lookups,NULL AS hits
  FROM imm_daily_rollups d JOIN imm_videos v ON v.video_id=d.video_id
  LEFT JOIN imm_lifetime_media m ON m.video_id=d.video_id
  LEFT JOIN counts c ON c.video_id=d.video_id
  LEFT JOIN retained r ON r.video_id=d.video_id AND r.day=d.rollup_day
  WHERE d.total_sessions>COALESCE(r.sessions,0)
    AND (c.sessions IS NULL OR m.total_sessions>c.sessions)`;

function hasArchive(db: Pick<DatabaseSync, 'prepare'>): boolean {
  return Boolean(
    db
      .prepare("SELECT 1 FROM sqlite_master WHERE type='table' AND name='imm_archived_daily'")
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
  if (db.prepare('SELECT 1 FROM imm_daily_rollups LIMIT 1').get()) {
    db.prepare(`INSERT INTO imm_archived_daily ${LEGACY_ARCHIVE_SQL}`).run();
  }
}

// Called under the retention writer lock, before deleting the same sessions.
// Final session counters survive the independent, shorter telemetry window.
export function archiveExpiredSessions(db: DatabaseSync, cutoff: string): void {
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
      lookups=lookups+excluded.lookups,hits=hits+excluded.hits`,
  ).run(cutoff);
}
