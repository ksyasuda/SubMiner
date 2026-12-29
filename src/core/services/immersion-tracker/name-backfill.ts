import { isKanaOnlyText, normalizeKana } from '../tokenizer/token-classification';
import {
  applyLexicalRemovals,
  collectLexicalRemovals,
  forEachIdChunk,
  makePlaceholders,
} from './query-shared';
import type { DatabaseSync } from './sqlite';
import { isVocabularyStatsRowVisible, type VocabularyVisibilityRow } from './vocabulary-visibility';

export interface CharacterName {
  term: string;
  reading: string;
}

interface StoredWordRow extends VocabularyVisibilityRow {
  id: number;
  word: string;
  reading: string;
}

/** Spelling and reading together, or null for a kanji word whose reading is missing. */
function nameKey(term: string, reading: string | null): string | null {
  const normalized =
    normalizeKana(reading ?? '') || (isKanaOnlyText(term) ? normalizeKana(term) : '');
  return normalized ? `${term}\u0000${normalized}` : null;
}

/**
 * Turns a show's stored words into names when they match one of its characters, for
 * sessions recorded before matches were stored or before the show's dictionary was
 * ready. Only sightings in this show move: 唯 stays a word elsewhere. The reading has
 * to match too, because dictionaries list characters such as 子 without one.
 *
 * Safe to run again: moved words are names, so later runs only see what is new.
 * Returns how many sightings moved. Call it inside a transaction.
 */
export function moveCharacterNames(
  db: DatabaseSync,
  anilistId: number,
  names: readonly CharacterName[],
): number {
  const keys = new Set(names.map(({ term, reading }) => nameKey(term.trim(), reading)));
  const inShow = `sl.anime_id IN (
    SELECT anime_id FROM imm_anime WHERE anilist_id = ? AND media_kind = 'anime')`;
  const words = (
    db
      .prepare(
        `SELECT id, word, reading, part_of_speech AS partOfSpeech, pos1, pos2, pos3
         FROM imm_words
         WHERE is_name = 0 AND id IN (
           SELECT o.word_id FROM imm_subtitle_lines sl
           JOIN imm_word_line_occurrences o ON o.line_id = sl.line_id
           WHERE ${inShow})`,
      )
      .all(anilistId) as unknown as StoredWordRow[]
  ).filter((row) => {
    const key = nameKey(row.word, row.reading);
    return key !== null && keys.has(key);
  });

  // A name match stores the matched text as its own dictionary form. A hidden name row
  // takes a listed word's tags, as when recording a sighting, so the word stays listed.
  const adoptTags = '(imm_words.vocabulary_visible = 0 AND excluded.vocabulary_visible = 1)';
  const addName = db.prepare(`
    INSERT INTO imm_words(
      headword, word, reading, headword_reading, is_name, part_of_speech, pos1, pos2, pos3,
      first_seen, last_seen, frequency, vocabulary_visible
    ) VALUES (?, ?, ?, ?, 1, ?, ?, ?, ?, ?, ?, ?, ?)
    ON CONFLICT(headword, word, reading, is_name) DO UPDATE SET
      frequency = COALESCE(frequency, 0) + excluded.frequency,
      first_seen = MIN(COALESCE(first_seen, excluded.first_seen), excluded.first_seen),
      last_seen = MAX(COALESCE(last_seen, excluded.last_seen), excluded.last_seen),
      ${['part_of_speech', 'pos1', 'pos2', 'pos3']
        .map((tag) => `${tag} = CASE WHEN ${adoptTags} THEN excluded.${tag} ELSE ${tag} END,`)
        .join('\n      ')}
      vocabulary_visible = MAX(vocabulary_visible, excluded.vocabulary_visible)
    RETURNING id
  `);
  const scope = `word_id = ? AND line_id IN (SELECT sl.line_id FROM imm_subtitle_lines sl WHERE ${inShow})`;
  const copyOccurrences = db.prepare(`
    INSERT INTO imm_word_line_occurrences(line_id, word_id, occurrence_count, seen_ms)
    SELECT line_id, ?, occurrence_count, seen_ms FROM imm_word_line_occurrences WHERE ${scope}
    ON CONFLICT(line_id, word_id) DO UPDATE SET
      occurrence_count = imm_word_line_occurrences.occurrence_count + excluded.occurrence_count
  `);
  const removeOccurrences = db.prepare(`DELETE FROM imm_word_line_occurrences WHERE ${scope}`);

  let moved = 0;
  const wordsById = new Map(words.map((word) => [word.id, word]));
  forEachIdChunk([...wordsById.keys()], (ids) => {
    const removals = collectLexicalRemovals(
      db,
      'word',
      `${inShow} AND o.word_id IN (${makePlaceholders(ids)})`,
      [anilistId, ...ids],
    );
    for (const removal of removals) {
      const word = wordsById.get(removal.id)!;
      const seconds = (ms: number | null) => (ms === null ? null : ms / 1000);
      const name = addName.get(
        word.word,
        word.word,
        word.reading,
        word.reading,
        word.partOfSpeech ?? null,
        word.pos1 ?? null,
        word.pos2 ?? null,
        word.pos3 ?? null,
        seconds(removal.removedFirstSeenMs),
        seconds(removal.removedLastSeenMs),
        removal.removedFrequency,
        isVocabularyStatsRowVisible({ ...word, headword: word.word, isName: 1 }) ? 1 : 0,
      ) as { id: number };
      copyOccurrences.run(name.id, removal.id, anilistId);
      removeOccurrences.run(removal.id, anilistId);
      moved += removal.removedFrequency;
    }
    applyLexicalRemovals(db, { words: removals, kanji: [] });
  });
  return moved;
}
