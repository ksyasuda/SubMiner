import type { KnownWordToken } from '../tokenizer/known-word-match';
import { databaseWriteVersion } from './query-shared';
import type { DatabaseSync } from './sqlite';
import type { StatsExcludedWordRow } from './types';

/**
 * Which stored words the stats show and count. Every page uses these two rules:
 *
 * - listed: vocabulary (not grammar or noise) that the user hasn't hidden.
 * - countable: listed and not a name. Known-word percentages, unique-word totals
 *   and coverage count these.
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
