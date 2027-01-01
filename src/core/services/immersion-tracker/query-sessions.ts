import type { StatsDayRange } from '../../../types/stats-http-contract';
import {
  countableWordSql,
  DICTIONARY_WORD_KEY_SQL,
  endedSessionsWordsSeenSql,
  KNOWN_WORD_TOKEN_SQL,
  sessionWordsSeenSql,
  type CountableWord,
} from './countable-words';
import type { DatabaseSync } from './sqlite';
import type {
  ImmersionSessionRollupRow,
  SessionSummaryQueryRow,
  SessionTimelineRow,
} from './types';
import {
  ACTIVE_SESSION_METRICS_CTE,
  currentDbTimestamp,
  fromDbTimestamp,
  getLocalEpochDay,
  getShiftedLocalDaySec,
} from './query-shared';

export function getSessionSummaries(
  db: DatabaseSync,
  limit = 50,
  dayRange?: StatsDayRange,
): SessionSummaryQueryRow[] {
  const dayFilter = dayRange ? `WHERE ${sessionRollupDaySql('s')} BETWEEN ? AND ?` : '';
  const prepared = db.prepare(`
    ${ACTIVE_SESSION_METRICS_CTE}
    SELECT
      s.session_id AS sessionId,
      s.video_id AS videoId,
      v.canonical_title AS canonicalTitle,
      v.anime_id AS animeId,
      a.canonical_title AS animeTitle,
      s.started_at_ms AS startedAtMs,
      s.ended_at_ms AS endedAtMs,
      COALESCE(asm.totalWatchedMs, s.total_watched_ms, 0) AS totalWatchedMs,
      COALESCE(asm.activeWatchedMs, s.active_watched_ms, 0) AS activeWatchedMs,
      COALESCE(asm.linesSeen, s.lines_seen, 0) AS linesSeen,
      COALESCE(asm.tokensSeen, s.tokens_seen, 0) AS tokensSeen,
      ${sessionWordsSeenSql(db, 's', 'COALESCE(asm.tokensSeen, s.tokens_seen)')} AS wordsSeen,
      COALESCE(asm.cardsMined, s.cards_mined, 0) AS cardsMined,
      COALESCE(asm.lookupCount, s.lookup_count, 0) AS lookupCount,
      COALESCE(asm.lookupHits, s.lookup_hits, 0) AS lookupHits,
      COALESCE(asm.yomitanLookupCount, s.yomitan_lookup_count, 0) AS yomitanLookupCount
    FROM imm_sessions s
    LEFT JOIN active_session_metrics asm ON asm.sessionId = s.session_id
    LEFT JOIN imm_videos v ON v.video_id = s.video_id
    LEFT JOIN imm_anime a ON a.anime_id = v.anime_id
    ${dayFilter}
    ORDER BY s.started_at_ms DESC
    LIMIT ?
  `);
  const params = dayRange ? [dayRange.startDay, dayRange.endDay, limit] : [limit];
  const rows = prepared.all(...params) as Array<
    SessionSummaryQueryRow & {
      startedAtMs: number | string;
      endedAtMs: number | string | null;
    }
  >;
  return rows.map((row) => ({
    ...row,
    startedAtMs: fromDbTimestamp(row.startedAtMs) ?? 0,
    endedAtMs: fromDbTimestamp(row.endedAtMs),
  }));
}

export function getSessionTimeline(
  db: DatabaseSync,
  sessionId: number,
  limit?: number,
): SessionTimelineRow[] {
  const select = `
    SELECT
      sample_ms AS sampleMs,
      total_watched_ms AS totalWatchedMs,
      active_watched_ms AS activeWatchedMs,
      lines_seen AS linesSeen,
      tokens_seen AS tokensSeen,
      cards_mined AS cardsMined
    FROM imm_session_telemetry
    WHERE session_id = ?
    ORDER BY sample_ms DESC, telemetry_id DESC
  `;

  if (limit === undefined) {
    const rows = db.prepare(select).all(sessionId) as Array<
      SessionTimelineRow & {
        sampleMs: number | string;
      }
    >;
    return rows.map((row) => ({
      ...row,
      sampleMs: fromDbTimestamp(row.sampleMs) ?? 0,
    }));
  }
  const rows = db.prepare(`${select}\n    LIMIT ?`).all(sessionId, limit) as Array<
    SessionTimelineRow & {
      sampleMs: number | string;
    }
  >;
  return rows.map((row) => ({
    ...row,
    sampleMs: fromDbTimestamp(row.sampleMs) ?? 0,
  }));
}

export type WordScope = { animeId: number } | { videoId: number };

/** Every countable word form seen in one title or video, for its known-word totals. */
export function getCountableWords(db: DatabaseSync, scope: WordScope): CountableWord[] {
  const [column, id] =
    'animeId' in scope ? ['anime_id', scope.animeId] : ['video_id', scope.videoId];
  return db
    .prepare(
      `
      SELECT ${KNOWN_WORD_TOKEN_SQL}, SUM(o.occurrence_count) AS seen
      FROM imm_subtitle_lines sl
      JOIN imm_word_line_occurrences o ON o.line_id = sl.line_id
      JOIN imm_words ON imm_words.id = o.word_id
      WHERE sl.${column} = ? AND ${countableWordSql(db)}
      GROUP BY imm_words.id
    `,
    )
    .all(id) as unknown as CountableWord[];
}

/**
 * Countable words seen on each recorded line of a session. Used for the session's
 * known-word rate and its cumulative timeline chart.
 */
export function getSessionWordsByLine(
  db: DatabaseSync,
  sessionId: number,
): Array<CountableWord & { lineIndex: number }> {
  return db
    .prepare(
      `
      SELECT sl.line_index AS lineIndex, ${KNOWN_WORD_TOKEN_SQL}, o.occurrence_count AS seen
      FROM imm_subtitle_lines sl
      JOIN imm_word_line_occurrences o ON o.line_id = sl.line_id
      JOIN imm_words ON imm_words.id = o.word_id
      WHERE sl.session_id = ? AND ${countableWordSql(db)}
      ORDER BY sl.line_index ASC
    `,
    )
    .all(sessionId) as unknown as Array<CountableWord & { lineIndex: number }>;
}

function getNewWordCounts(db: DatabaseSync): { newWordsToday: number; newWordsThisWeek: number } {
  const currentTimestamp = currentDbTimestamp();
  const todayStartSec = getShiftedLocalDaySec(db, currentTimestamp, 0);
  const weekAgoSec = getShiftedLocalDaySec(db, currentTimestamp, -7);

  const words = db
    .prepare(
      `
      SELECT MIN(CAST(first_seen AS REAL)) AS firstSeen
      FROM imm_words
      WHERE first_seen IS NOT NULL AND ${countableWordSql(db)}
      GROUP BY ${DICTIONARY_WORD_KEY_SQL}
    `,
    )
    .all() as Array<{ firstSeen: number }>;

  let today = 0;
  let week = 0;
  for (const { firstSeen } of words) {
    if (firstSeen >= todayStartSec) {
      today += 1;
    }
    if (firstSeen >= weekAgoSec) {
      week += 1;
    }
  }

  return {
    newWordsToday: today,
    newWordsThisWeek: week,
  };
}

export function getQueryHints(db: DatabaseSync): {
  totalSessions: number;
  activeSessions: number;
  episodesToday: number;
  activeAnimeCount: number;
  totalEpisodesWatched: number;
  totalAnimeCompleted: number;
  totalActiveMin: number;
  totalCards: number;
  activeDays: number;
  totalWordsSeen: number;
  totalLookupCount: number;
  totalLookupHits: number;
  totalYomitanLookupCount: number;
  wordsToday: number;
  newWordsToday: number;
  newWordsThisWeek: number;
} {
  const active = db.prepare('SELECT COUNT(*) AS total FROM imm_sessions WHERE ended_at_ms IS NULL');
  const activeSessions = Number((active.get() as { total?: number } | null)?.total ?? 0);
  const lifetime = db
    .prepare(
      `
    SELECT
      total_sessions AS totalSessions,
      total_active_ms AS totalActiveMs,
      total_cards AS totalCards,
      active_days AS activeDays,
      episodes_completed AS episodesCompleted,
      anime_completed AS animeCompleted
    FROM imm_lifetime_global
    WHERE global_id = 1
  `,
    )
    .get() as {
    totalSessions: number;
    totalActiveMs: number;
    totalCards: number;
    activeDays: number;
    episodesCompleted: number;
    animeCompleted: number;
  } | null;

  const currentTimestamp = currentDbTimestamp();
  const todayLocal = getLocalEpochDay(db, currentTimestamp);

  const episodesToday =
    (
      db
        .prepare(
          `
    SELECT COUNT(DISTINCT s.video_id) AS count
    FROM imm_sessions s
    WHERE CAST(
      julianday(CAST(s.started_at_ms AS REAL) / 1000, 'unixepoch', 'localtime') - 2440587.5
      AS INTEGER
    ) = ?
  `,
        )
        .get(todayLocal) as { count: number }
    )?.count ?? 0;

  const thirtyDaysAgoMs = getShiftedLocalDaySec(db, currentTimestamp, -30).toString() + '000';
  const activeAnimeCount =
    (
      db
        .prepare(
          `
    SELECT COUNT(DISTINCT v.anime_id) AS count
    FROM imm_sessions s
    JOIN imm_videos v ON v.video_id = s.video_id
    WHERE v.anime_id IS NOT NULL
    AND s.started_at_ms >= ?
  `,
        )
        .get(thirtyDaysAgoMs) as { count: number }
    )?.count ?? 0;

  const totalEpisodesWatched = Number(lifetime?.episodesCompleted ?? 0);
  const totalAnimeCompleted = Number(lifetime?.animeCompleted ?? 0);
  const totalSessions = Number(lifetime?.totalSessions ?? 0);
  const totalActiveMin = Math.floor(Math.max(0, lifetime?.totalActiveMs ?? 0) / 60000);
  const totalCards = Number(lifetime?.totalCards ?? 0);
  const activeDays = Number(lifetime?.activeDays ?? 0);

  // Ended sessions are finalized from their last telemetry sample, so their
  // own counters already hold the telemetry maxima.
  const lookupTotals = db
    .prepare(
      `
    SELECT
      ${endedSessionsWordsSeenSql(db)} AS totalWordsSeen,
      COALESCE(SUM(COALESCE(s.lookup_count, 0)), 0) AS totalLookupCount,
      COALESCE(SUM(COALESCE(s.lookup_hits, 0)), 0) AS totalLookupHits,
      COALESCE(SUM(COALESCE(s.yomitan_lookup_count, 0)), 0) AS totalYomitanLookupCount
    FROM imm_sessions s
    WHERE s.ended_at_ms IS NOT NULL
  `,
    )
    .get() as {
    totalWordsSeen: number;
    totalLookupCount: number;
    totalLookupHits: number;
    totalYomitanLookupCount: number;
  } | null;

  const { wordsToday } = db
    .prepare(
      `
    ${ACTIVE_SESSION_METRICS_CTE}
    SELECT COALESCE(SUM(COALESCE(asm.tokensSeen, s.tokens_seen, 0)), 0) AS wordsToday
    FROM imm_sessions s
    LEFT JOIN active_session_metrics asm ON asm.sessionId = s.session_id
    WHERE ${sessionRollupDaySql('s')} = ?
  `,
    )
    .get(todayLocal) as { wordsToday: number };

  return {
    totalSessions,
    activeSessions,
    episodesToday,
    activeAnimeCount,
    totalEpisodesWatched,
    totalAnimeCompleted,
    totalActiveMin,
    totalCards,
    activeDays,
    totalWordsSeen: Number(lookupTotals?.totalWordsSeen ?? 0),
    totalLookupCount: Number(lookupTotals?.totalLookupCount ?? 0),
    totalLookupHits: Number(lookupTotals?.totalLookupHits ?? 0),
    totalYomitanLookupCount: Number(lookupTotals?.totalYomitanLookupCount ?? 0),
    wordsToday,
    ...getNewWordCounts(db),
  };
}

/** Local calendar day (epoch days) a session row `alias` started on, matching `imm_daily_rollups.rollup_day`. */
export function sessionRollupDaySql(alias: string): string {
  return `CAST(julianday(CAST(${alias}.started_at_ms AS REAL) / 1000, 'unixepoch', 'localtime') - 2440587.5 AS INTEGER)`;
}

export type RollupTotalsRow = Omit<ImmersionSessionRollupRow, 'tokensPerMin'>;

function withTokensPerMin(rows: RollupTotalsRow[]): ImmersionSessionRollupRow[] {
  return rows.map((row) => ({
    ...row,
    tokensPerMin: row.totalActiveMin > 0 ? row.totalTokensSeen / row.totalActiveMin : null,
  }));
}

/** Rollup rows for the `limit` most recent days. */
function selectDailyRollupRows(db: DatabaseSync, limit: number): RollupTotalsRow[] {
  return db
    .prepare(
      `
    SELECT
      r.rollup_day AS rollupDayOrMonth,
      r.video_id AS videoId,
      r.total_sessions AS totalSessions,
      r.total_active_min AS totalActiveMin,
      r.total_lines_seen AS totalLinesSeen,
      r.total_tokens_seen AS totalTokensSeen,
      r.total_cards AS totalCards,
      r.cards_per_hour AS cardsPerHour,
      r.lookup_hit_rate AS lookupHitRate
    FROM imm_daily_rollups r
    WHERE r.rollup_day IN (
      SELECT DISTINCT rollup_day FROM imm_daily_rollups ORDER BY rollup_day DESC LIMIT ?
    )
    ORDER BY r.rollup_day DESC, r.video_id DESC
  `,
    )
    .all(limit) as unknown as RollupTotalsRow[];
}

/** Daily rollup rows for an inclusive day span; a null start means no lower bound. */
export function selectDailyRollupRowsBetween(
  db: DatabaseSync,
  startDay: number | null,
  endDay: number,
): RollupTotalsRow[] {
  return db
    .prepare(
      `
    SELECT
      r.rollup_day AS rollupDayOrMonth,
      r.video_id AS videoId,
      r.total_sessions AS totalSessions,
      r.total_active_min AS totalActiveMin,
      r.total_lines_seen AS totalLinesSeen,
      r.total_tokens_seen AS totalTokensSeen,
      r.total_cards AS totalCards,
      r.cards_per_hour AS cardsPerHour,
      r.lookup_hit_rate AS lookupHitRate
    FROM imm_daily_rollups r
    WHERE r.rollup_day BETWEEN ? AND ?
    ORDER BY r.rollup_day DESC, r.video_id DESC
  `,
    )
    .all(startDay ?? Number.MIN_SAFE_INTEGER, endDay) as unknown as RollupTotalsRow[];
}

/** Monthly rollup rows for an inclusive `YYYYMM` span; a null start means no lower bound. */
export function selectMonthlyRollupRowsBetween(
  db: DatabaseSync,
  startMonth: number | null,
  endMonth: number,
): RollupTotalsRow[] {
  return db
    .prepare(
      `
    SELECT
      r.rollup_month AS rollupDayOrMonth,
      r.video_id AS videoId,
      r.total_sessions AS totalSessions,
      r.total_active_min AS totalActiveMin,
      r.total_lines_seen AS totalLinesSeen,
      r.total_tokens_seen AS totalTokensSeen,
      r.total_cards AS totalCards,
      CASE
        WHEN r.total_active_min > 0 THEN (r.total_cards * 60.0) / r.total_active_min
        ELSE NULL
      END AS cardsPerHour,
      NULL AS lookupHitRate
    FROM imm_monthly_rollups r
    WHERE r.rollup_month BETWEEN ? AND ?
    ORDER BY r.rollup_month DESC, r.video_id DESC
  `,
    )
    .all(startMonth ?? Number.MIN_SAFE_INTEGER, endMonth) as unknown as RollupTotalsRow[];
}

/** Monthly counterpart of `selectDailyRollupRows`. */
function selectMonthlyRollupRows(db: DatabaseSync, limit: number): RollupTotalsRow[] {
  return db
    .prepare(
      `
    SELECT
      r.rollup_month AS rollupDayOrMonth,
      r.video_id AS videoId,
      r.total_sessions AS totalSessions,
      r.total_active_min AS totalActiveMin,
      r.total_lines_seen AS totalLinesSeen,
      r.total_tokens_seen AS totalTokensSeen,
      r.total_cards AS totalCards,
      CASE
        WHEN r.total_active_min > 0 THEN (r.total_cards * 60.0) / r.total_active_min
        ELSE NULL
      END AS cardsPerHour,
      NULL AS lookupHitRate
    FROM imm_monthly_rollups r
    WHERE r.rollup_month IN (
      SELECT DISTINCT rollup_month FROM imm_monthly_rollups ORDER BY rollup_month DESC LIMIT ?
    )
    ORDER BY r.rollup_month DESC, r.video_id DESC
  `,
    )
    .all(limit) as unknown as RollupTotalsRow[];
}

/** Rollups of one title or video for its `limit` most recent days. */
export function getScopedDailyRollups(
  db: DatabaseSync,
  scope: WordScope,
  limit: number,
): ImmersionSessionRollupRow[] {
  const [scopeSql, id] =
    'videoId' in scope
      ? ['r.video_id = ?', scope.videoId]
      : ['r.video_id IN (SELECT video_id FROM imm_videos WHERE anime_id = ?)', scope.animeId];
  const rows = db
    .prepare(
      `
    SELECT
      r.rollup_day AS rollupDayOrMonth,
      r.video_id AS videoId,
      r.total_sessions AS totalSessions,
      r.total_active_min AS totalActiveMin,
      r.total_lines_seen AS totalLinesSeen,
      r.total_tokens_seen AS totalTokensSeen,
      r.total_cards AS totalCards,
      r.cards_per_hour AS cardsPerHour,
      r.lookup_hit_rate AS lookupHitRate
    FROM imm_daily_rollups r
    WHERE ${scopeSql}
      AND r.rollup_day IN (
        SELECT DISTINCT r.rollup_day FROM imm_daily_rollups r
        WHERE ${scopeSql} ORDER BY r.rollup_day DESC LIMIT ?
      )
    ORDER BY r.rollup_day DESC, r.video_id DESC
  `,
    )
    .all(id, id, limit) as unknown as RollupTotalsRow[];
  return withTokensPerMin(rows);
}

export function getDailyRollups(db: DatabaseSync, limit = 60): ImmersionSessionRollupRow[] {
  return withTokensPerMin(selectDailyRollupRows(db, limit));
}

export function getMonthlyRollups(db: DatabaseSync, limit = 24): ImmersionSessionRollupRow[] {
  return withTokensPerMin(selectMonthlyRollupRows(db, limit));
}
