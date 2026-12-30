import type { DatabaseSync } from './sqlite';
import { isVocabularyStatsRowVisible, type VocabularyVisibilityRow } from './vocabulary-visibility';

export interface LexicalDailyRollup {
  epochDay: number;
  wordCount: number;
  wordCountWithoutNames: number;
  kanjiCount: number;
}

const LOCAL_EPOCH_DAY_SQL = `
  CAST(julianday(
    CASE
      WHEN ABS(CAST(%VALUE% AS REAL)) >= 10000000000 THEN CAST(%VALUE% AS REAL) / 1000
      ELSE CAST(%VALUE% AS REAL)
    END,
    'unixepoch', 'localtime'
  ) - 2440587.5 AS INTEGER)
`;

// v3 re-derives visibility for rows a re-seen word forced visible and repairs
// last_seen values left behind by session deletes. v4 re-derives visibility for
// rows vocabulary cleanup repaired without updating it. v5 converts seen
// dates that an old aggregate refresh stored in milliseconds. v6 re-derives
// visibility with character names and dictionary-form readings available.
const LEXICAL_DAILY_ROLLUP_VERSION = '6';
const LEXICAL_DAILY_ROLLUP_VERSION_KEY = 'lexical_daily_rollups_version';
const VOCABULARY_VISIBILITY_SCAN_BATCH_SIZE = 5_000;

export function localEpochDaySql(value: string): string {
  return LOCAL_EPOCH_DAY_SQL.replaceAll('%VALUE%', value);
}

// Session deletes once rounded removed timestamps to whole seconds, missing
// fractional last_seen extremes that pointed at deleted history. New seen_ms
// values match observation time; legacy values were stamped later at flush.
// Retention prunes the oldest sessions first, so healthy rows never exceed
// their newest surviving occurrence. Rows with undated occurrences are skipped.
//
// first_seen is deliberately not repaired: a stale bound is indistinguishable
// from real history whose occurrences retention pruned, and frequency does not
// reliably tell them apart.
function repairStaleLastSeen(db: DatabaseSync): void {
  for (const [table, occurrenceTable, col] of [
    ['imm_words', 'imm_word_line_occurrences', 'word_id'],
    ['imm_kanji', 'imm_kanji_line_occurrences', 'kanji_id'],
  ] as const) {
    const newestSeen = `(SELECT MAX(o.seen_ms) FROM ${occurrenceTable} o WHERE o.${col} = ${table}.id) / 1000.0`;
    db.exec(`
      UPDATE ${table}
      SET last_seen = ${newestSeen}
      WHERE last_seen > ${newestSeen}
        AND NOT EXISTS (
          SELECT 1 FROM ${occurrenceTable} o WHERE o.${col} = ${table}.id AND o.seen_ms IS NULL
        )
    `);
  }
}

// A millisecond value reads as a date far in the future, so the word would count
// as new every day, lose every MIN() and win every MAX() against a real observation.
// Sync also calls this, since it can merge before the background rebuild has run.
export function repairMillisecondSeenDates(db: DatabaseSync): void {
  for (const table of ['imm_words', 'imm_kanji']) {
    for (const column of ['first_seen', 'last_seen']) {
      db.exec(`UPDATE ${table} SET ${column} = ${column} / 1000.0 WHERE ${column} >= 10000000000`);
    }
  }
}

function createWordRollupTriggers(db: DatabaseSync): void {
  const dayForNew = localEpochDaySql('NEW.first_seen');
  const dayForOld = localEpochDaySql('OLD.first_seen');

  db.exec(`
    DROP TRIGGER IF EXISTS imm_words_lexical_rollup_insert;
    DROP TRIGGER IF EXISTS imm_words_lexical_rollup_delete;
    DROP TRIGGER IF EXISTS imm_words_lexical_rollup_first_seen_update;

    CREATE TRIGGER imm_words_lexical_rollup_insert
    AFTER INSERT ON imm_words
    WHEN NEW.first_seen IS NOT NULL AND NEW.vocabulary_visible = 1
    BEGIN
      INSERT INTO imm_lexical_daily_rollups(epoch_day, word_count, word_count_without_names, kanji_count)
      VALUES (${dayForNew}, 1, 1 - NEW.is_name, 0)
      ON CONFLICT(epoch_day) DO UPDATE SET
        word_count = word_count + 1,
        word_count_without_names = word_count_without_names + excluded.word_count_without_names;
    END;

    CREATE TRIGGER imm_words_lexical_rollup_delete
    AFTER DELETE ON imm_words
    WHEN OLD.first_seen IS NOT NULL AND OLD.vocabulary_visible = 1
    BEGIN
      INSERT INTO imm_lexical_daily_rollups(epoch_day, word_count, word_count_without_names, kanji_count)
      VALUES (${dayForOld}, -1, OLD.is_name - 1, 0)
      ON CONFLICT(epoch_day) DO UPDATE SET
        word_count = word_count - 1,
        word_count_without_names = word_count_without_names + excluded.word_count_without_names;
      DELETE FROM imm_lexical_daily_rollups
      WHERE epoch_day = ${dayForOld} AND word_count = 0 AND kanji_count = 0;
    END;

    CREATE TRIGGER imm_words_lexical_rollup_first_seen_update
    AFTER UPDATE OF first_seen, is_name, vocabulary_visible ON imm_words
    WHEN OLD.first_seen IS NOT NEW.first_seen
      OR OLD.is_name IS NOT NEW.is_name
      OR OLD.vocabulary_visible IS NOT NEW.vocabulary_visible
    BEGIN
      INSERT INTO imm_lexical_daily_rollups(epoch_day, word_count, word_count_without_names, kanji_count)
      SELECT ${dayForOld}, -1, OLD.is_name - 1, 0
      WHERE OLD.first_seen IS NOT NULL AND OLD.vocabulary_visible = 1
      ON CONFLICT(epoch_day) DO UPDATE SET
        word_count = word_count - 1,
        word_count_without_names = word_count_without_names + excluded.word_count_without_names;
      INSERT INTO imm_lexical_daily_rollups(epoch_day, word_count, word_count_without_names, kanji_count)
      SELECT ${dayForNew}, 1, 1 - NEW.is_name, 0
      WHERE NEW.first_seen IS NOT NULL AND NEW.vocabulary_visible = 1
      ON CONFLICT(epoch_day) DO UPDATE SET
        word_count = word_count + 1,
        word_count_without_names = word_count_without_names + excluded.word_count_without_names;
      DELETE FROM imm_lexical_daily_rollups
      WHERE word_count = 0 AND kanji_count = 0;
    END;
  `);
}

function createKanjiRollupTriggers(db: DatabaseSync): void {
  const dayForNew = localEpochDaySql('NEW.first_seen');
  const dayForOld = localEpochDaySql('OLD.first_seen');
  db.exec(`
    DROP TRIGGER IF EXISTS imm_kanji_lexical_rollup_insert;
    DROP TRIGGER IF EXISTS imm_kanji_lexical_rollup_delete;
    DROP TRIGGER IF EXISTS imm_kanji_lexical_rollup_first_seen_update;

    CREATE TRIGGER imm_kanji_lexical_rollup_insert
    AFTER INSERT ON imm_kanji WHEN NEW.first_seen IS NOT NULL
    BEGIN
      INSERT INTO imm_lexical_daily_rollups(epoch_day, word_count, word_count_without_names, kanji_count)
      VALUES (${dayForNew}, 0, 0, 1)
      ON CONFLICT(epoch_day) DO UPDATE SET kanji_count = kanji_count + 1;
    END;
    CREATE TRIGGER imm_kanji_lexical_rollup_delete
    AFTER DELETE ON imm_kanji WHEN OLD.first_seen IS NOT NULL
    BEGIN
      INSERT INTO imm_lexical_daily_rollups(epoch_day, word_count, word_count_without_names, kanji_count)
      VALUES (${dayForOld}, 0, 0, -1)
      ON CONFLICT(epoch_day) DO UPDATE SET kanji_count = kanji_count - 1;
      DELETE FROM imm_lexical_daily_rollups
      WHERE epoch_day = ${dayForOld} AND word_count = 0 AND kanji_count = 0;
    END;
    CREATE TRIGGER imm_kanji_lexical_rollup_first_seen_update
    AFTER UPDATE OF first_seen ON imm_kanji WHEN OLD.first_seen IS NOT NEW.first_seen
    BEGIN
      INSERT INTO imm_lexical_daily_rollups(epoch_day, word_count, word_count_without_names, kanji_count)
      SELECT ${dayForOld}, 0, 0, -1 WHERE OLD.first_seen IS NOT NULL
      ON CONFLICT(epoch_day) DO UPDATE SET kanji_count = kanji_count - 1;
      INSERT INTO imm_lexical_daily_rollups(epoch_day, word_count, word_count_without_names, kanji_count)
      SELECT ${dayForNew}, 0, 0, 1 WHERE NEW.first_seen IS NOT NULL
      ON CONFLICT(epoch_day) DO UPDATE SET kanji_count = kanji_count + 1;
      DELETE FROM imm_lexical_daily_rollups WHERE word_count = 0 AND kanji_count = 0;
    END;
  `);
}

export function ensureLexicalDailyRollupTables(db: DatabaseSync): void {
  // The schema transaction keeps trigger replacement atomic across processes.
  db.exec(`
    CREATE TABLE IF NOT EXISTS imm_lexical_daily_rollups(
      epoch_day INTEGER PRIMARY KEY,
      word_count INTEGER NOT NULL DEFAULT 0,
      word_count_without_names INTEGER NOT NULL DEFAULT 0,
      kanji_count INTEGER NOT NULL DEFAULT 0
    );
    INSERT INTO imm_rollup_state(state_key, state_value)
    VALUES ('${LEXICAL_DAILY_ROLLUP_VERSION_KEY}', '0')
    ON CONFLICT(state_key) DO NOTHING;
  `);
  if (areLexicalDailyRollupsReady(db)) {
    const installed = db
      .prepare(
        `SELECT COUNT(*) AS n FROM sqlite_master
      WHERE type='trigger' AND name IN (
        'imm_words_lexical_rollup_insert','imm_words_lexical_rollup_delete',
        'imm_words_lexical_rollup_first_seen_update','imm_kanji_lexical_rollup_insert',
        'imm_kanji_lexical_rollup_delete','imm_kanji_lexical_rollup_first_seen_update'
      )`,
      )
      .get() as { n: number };
    if (installed.n === 6) return;
    // An interrupted older startup may already have missed writes.
    db.prepare("UPDATE imm_rollup_state SET state_value='0' WHERE state_key=?").run(
      LEXICAL_DAILY_ROLLUP_VERSION_KEY,
    );
  }
  createWordRollupTriggers(db);
  createKanjiRollupTriggers(db);
}

export function areLexicalDailyRollupsReady(db: DatabaseSync): boolean {
  const row = db
    .prepare(`SELECT state_value AS value FROM imm_rollup_state WHERE state_key = ?`)
    .get(LEXICAL_DAILY_ROLLUP_VERSION_KEY) as { value: string | number } | undefined;
  // Older databases created this column with INTEGER affinity, while current
  // databases use TEXT. SQLite returns the same persisted version with a
  // different JS type depending on that legacy schema.
  return row !== undefined && String(row.value) === LEXICAL_DAILY_ROLLUP_VERSION;
}

export function markLexicalDailyRollupsReady(db: DatabaseSync): void {
  db.prepare(
    `INSERT INTO imm_rollup_state(state_key, state_value)
     VALUES (?, ?)
     ON CONFLICT(state_key) DO UPDATE SET state_value = excluded.state_value`,
  ).run(LEXICAL_DAILY_ROLLUP_VERSION_KEY, LEXICAL_DAILY_ROLLUP_VERSION);
}

/** Rebuild from the first-seen source of truth; run off the UI/main DB thread. */
export function rebuildLexicalDailyRollups(db: DatabaseSync): void {
  let transactionStarted = false;
  try {
    db.exec('BEGIN IMMEDIATE');
    transactionStarted = true;
    const scanVocabulary = db.prepare(
      `SELECT id, word, headword, reading, headword_reading AS headwordReading,
         is_name AS isName, part_of_speech AS partOfSpeech,
         pos1, pos2, pos3, frequency_rank AS frequencyRank
       FROM imm_words
       WHERE id > ?
       ORDER BY id
       LIMIT ?`,
    );
    const updateVisibility = db.prepare(
      `UPDATE imm_words SET vocabulary_visible = ? WHERE id = ? AND vocabulary_visible IS NOT ?`,
    );
    let lastId = Number.MIN_SAFE_INTEGER;
    for (;;) {
      const vocabularyRows = scanVocabulary.all(
        lastId,
        VOCABULARY_VISIBILITY_SCAN_BATCH_SIZE,
      ) as Array<VocabularyVisibilityRow & { id: number }>;
      if (vocabularyRows.length === 0) break;
      for (const row of vocabularyRows) {
        const visible = isVocabularyStatsRowVisible(row) ? 1 : 0;
        updateVisibility.run(visible, row.id, visible);
      }
      lastId = vocabularyRows[vocabularyRows.length - 1]!.id;
      if (vocabularyRows.length < VOCABULARY_VISIBILITY_SCAN_BATCH_SIZE) break;
    }
    repairStaleLastSeen(db);
    repairMillisecondSeenDates(db);
    db.exec('DELETE FROM imm_lexical_daily_rollups');
    db.exec(`
      INSERT INTO imm_lexical_daily_rollups(epoch_day, word_count, word_count_without_names, kanji_count)
      SELECT ${localEpochDaySql('first_seen')}, COUNT(*),
        SUM(1 - is_name), 0
      FROM imm_words
      WHERE first_seen IS NOT NULL AND vocabulary_visible = 1
      GROUP BY ${localEpochDaySql('first_seen')};
      INSERT INTO imm_lexical_daily_rollups(epoch_day, word_count, word_count_without_names, kanji_count)
      SELECT ${localEpochDaySql('first_seen')}, 0, 0, COUNT(*)
      FROM imm_kanji
      WHERE first_seen IS NOT NULL
      GROUP BY ${localEpochDaySql('first_seen')}
      ON CONFLICT(epoch_day) DO UPDATE SET kanji_count = kanji_count + excluded.kanji_count;
    `);
    markLexicalDailyRollupsReady(db);
    db.exec('COMMIT');
  } catch (error) {
    if (transactionStarted) {
      try {
        db.exec('ROLLBACK');
      } catch {
        // Preserve the rebuild failure; it is the actionable cause.
      }
    }
    throw error;
  }
}

export function getLexicalDailyRollups(db: DatabaseSync): LexicalDailyRollup[] {
  return db
    .prepare(
      `
        SELECT epoch_day AS epochDay, word_count AS wordCount,
          word_count_without_names AS wordCountWithoutNames, kanji_count AS kanjiCount
        FROM imm_lexical_daily_rollups
        ORDER BY epoch_day ASC
      `,
    )
    .all() as LexicalDailyRollup[];
}
