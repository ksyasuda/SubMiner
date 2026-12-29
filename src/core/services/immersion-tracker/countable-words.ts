import type { KnownWordToken } from '../tokenizer/known-word-match';
import { databaseWriteVersion } from './query-shared';
import type { DatabaseSync } from './sqlite';
import type { StatsExcludedWordRow } from './types';

/**
 * Which stored words the stats show and count. Every page uses these two rules:
 *
 * - listed: vocabulary (not grammar or noise) that the user hasn't hidden.
 * - countable: listed and not a name. Known-word percentages, word totals and
 *   coverage count these.
 */

const EXCLUSION_ALIAS_BATCH_SIZE = 300;

/** The dictionary word an `imm_words` row belongs to. Legacy rows can lack a headword or form. */
export const DICTIONARY_WORD_KEY_SQL = `COALESCE(NULLIF(TRIM(headword), ''), NULLIF(TRIM(word), ''), TRIM(reading))`;

/** Selects an `imm_words` row as the token a KnownWordMatcher takes. */
export const KNOWN_WORD_TOKEN_SQL = `
  ${DICTIONARY_WORD_KEY_SQL} AS headword,
  COALESCE(NULLIF(TRIM(word), ''), ${DICTIONARY_WORD_KEY_SQL}) AS surface,
  COALESCE(reading, '') AS reading,
  headword_reading AS headwordReading`;

export interface CountableWord extends KnownWordToken {
  /** Times seen in the queried scope. */
  seen: number;
}

/**
 * True for MeCab's proper noun tag. Merged tokens join tags, as in 固有名詞|一般.
 * Every write to `imm_words` sets `is_name` for these and for character-dictionary
 * matches, so readers only check `is_name`.
 */
export function isProperNoun(pos2: string | null | undefined): boolean {
  return pos2?.includes('固有名詞') ?? false;
}

export function listedWordSql(db: DatabaseSync, alias = 'imm_words'): string {
  const excludedIds = getExcludedWordIds(db);
  const notHidden =
    excludedIds.length > 0 ? ` AND ${alias}.id NOT IN (${excludedIds.join(', ')})` : '';
  return `(${alias}.vocabulary_visible = 1${notHidden})`;
}

export function countableWordSql(db: DatabaseSync, alias = 'imm_words'): string {
  return `(${listedWordSql(db, alias)} AND ${alias}.is_name = 0)`;
}

// Far fewer words are left out than counted, so SQLite builds this list once per statement
// and checks occurrences against it.
function uncountedWordIdsSql(db: DatabaseSync): string {
  return `SELECT uncounted.id FROM imm_words uncounted WHERE NOT ${countableWordSql(db, 'uncounted')}`;
}

/**
 * Words seen in the session row `alias`: the countable words in its stored lines, or the raw
 * token counter `rawTokensExpr` when it has no stored lines.
 *
 * The subqueries are correlated on `session_id`, so a query only reads the lines of the
 * sessions it returns. A CTE over every line would scan the whole occurrence table instead.
 */
export function sessionWordsSeenSql(
  db: DatabaseSync,
  alias: string,
  rawTokensExpr = `${alias}.tokens_seen`,
): string {
  return `CASE
    WHEN EXISTS (
      SELECT 1 FROM imm_subtitle_lines counted_line
      WHERE counted_line.session_id = ${alias}.session_id
    ) THEN (
      SELECT COALESCE(SUM(counted.occurrence_count), 0)
      FROM imm_subtitle_lines counted_line
      JOIN imm_word_line_occurrences counted ON counted.line_id = counted_line.line_id
      WHERE counted_line.session_id = ${alias}.session_id
        AND counted.word_id NOT IN (${uncountedWordIdsSql(db)})
    )
    ELSE COALESCE(${rawTokensExpr}, 0)
  END`;
}

/**
 * Saved totals (lifetime rows and rollups) add up raw tokens and outlive their sessions. This
 * swaps in the countable words of every session that is still stored. Expired sessions have no
 * lines left to count, so they keep their raw tokens.
 */
export function recountSavedTokens(
  savedTokens: number,
  stored: { rawTokens: number; words: number },
): number {
  return Math.max(0, savedTokens - stored.rawTokens) + stored.words;
}

/** `recountSavedTokens` as an aggregate over the joined session rows `alias`. */
export function recountedWordsSql(db: DatabaseSync, savedExpr: string, alias: string): string {
  const sumEnded = (expr: string) =>
    `COALESCE(SUM(CASE WHEN ${alias}.ended_at_ms IS NOT NULL THEN ${expr} END), 0)`;
  return `(MAX(0, COALESCE(${savedExpr}, 0) - ${sumEnded(`COALESCE(${alias}.tokens_seen, 0)`)})
    + ${sumEnded(sessionWordsSeenSql(db, alias))})`;
}

/**
 * `SUM(sessionWordsSeenSql(s))` over every ended session, as one scalar expression that
 * avoids walking each session's lines: all countable occurrences, minus those on lines
 * outside ended sessions, plus the raw tokens of ended sessions without stored lines.
 * Occurrences are deleted with their line, so each one belongs to an existing line.
 */
export function endedSessionsWordsSeenSql(db: DatabaseSync): string {
  const uncountedIds = uncountedWordIdsSql(db);
  return `(
  (SELECT COALESCE(SUM(occurrence_count), 0) FROM imm_word_line_occurrences)
  - (
    SELECT COALESCE(SUM(uncounted_occurrence.occurrence_count), 0)
    FROM imm_word_line_occurrences uncounted_occurrence
    WHERE uncounted_occurrence.word_id IN (${uncountedIds})
  )
  - (
    SELECT COALESCE(SUM(open_occurrence.occurrence_count), 0)
    FROM imm_subtitle_lines open_line
    JOIN imm_word_line_occurrences open_occurrence ON open_occurrence.line_id = open_line.line_id
    WHERE (
        open_line.session_id IS NULL
        OR open_line.session_id NOT IN (
          SELECT ended.session_id FROM imm_sessions ended WHERE ended.ended_at_ms IS NOT NULL
        )
      )
      AND open_occurrence.word_id NOT IN (${uncountedIds})
  )
  + (
    SELECT COALESCE(SUM(COALESCE(lineless.tokens_seen, 0)), 0)
    FROM imm_sessions lineless
    WHERE lineless.ended_at_ms IS NOT NULL
      AND NOT EXISTS (
        SELECT 1 FROM imm_subtitle_lines lineless_line
        WHERE lineless_line.session_id = lineless.session_id
      )
  )
)`;
}

export function getStatsExcludedWords(db: DatabaseSync): StatsExcludedWordRow[] {
  return db
    .prepare(
      `
        SELECT headword, word, reading
        FROM imm_stats_excluded_words
        ORDER BY headword COLLATE NOCASE, word COLLATE NOCASE, reading COLLATE NOCASE
      `,
    )
    .all() as StatsExcludedWordRow[];
}

/** The texts that hide a word when any of them matches a word the user excluded. */
export function excludedVocabularyAliases(word: StatsExcludedWordRow): string[] {
  const aliases = [word.headword?.trim() ?? '', word.word?.trim() ?? ''].filter(Boolean);
  if (aliases.length === 0) aliases.push(word.reading?.trim() ?? '');
  return [...new Set(aliases)];
}

// Finding these scans every word (about 25ms on 74k rows), and listing sessions needs them
// once per session.
const excludedIdsCache = new WeakMap<DatabaseSync, { version: string; ids: number[] }>();

function getExcludedWordIds(db: DatabaseSync): number[] {
  const version = databaseWriteVersion(db);
  const cached = excludedIdsCache.get(db);
  if (cached?.version === version) return cached.ids;

  const excludedAliases = new Set(getStatsExcludedWords(db).flatMap(excludedVocabularyAliases));
  const aliases = [...excludedAliases];
  const ids = new Set<number>();
  for (let offset = 0; offset < aliases.length; offset += EXCLUSION_ALIAS_BATCH_SIZE) {
    const batch = aliases.slice(offset, offset + EXCLUSION_ALIAS_BATCH_SIZE);
    const placeholders = batch.map(() => '?').join(', ');
    const rows = db
      .prepare(
        `
          SELECT id AS wordId, headword, word, reading
          FROM imm_words
          WHERE vocabulary_visible = 1
            AND (headword IN (${placeholders}) OR word IN (${placeholders}) OR reading IN (${placeholders}))
        `,
      )
      .all(...batch, ...batch, ...batch) as Array<StatsExcludedWordRow & { wordId: number }>;
    for (const row of rows) {
      if (excludedVocabularyAliases(row).some((alias) => excludedAliases.has(alias))) {
        ids.add(row.wordId);
      }
    }
  }
  const excludedIds = [...ids];
  excludedIdsCache.set(db, { version, ids: excludedIds });
  return excludedIds;
}
