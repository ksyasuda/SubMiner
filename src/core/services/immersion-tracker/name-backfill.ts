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
  firstSeen: number | null;
  lastSeen: number | null;
}

/** Spelling and reading together, or null for a kanji word whose reading is missing. */
function nameKey(term: string, reading: string | null): string | null {
  // Playback matches names in either kana, so ゆい is found by an entry for ユイ.
  const spelling = isKanaOnlyText(term) ? normalizeKana(term) : term;
  const normalized = normalizeKana(reading ?? '') || (isKanaOnlyText(term) ? spelling : '');
  return normalized ? `${spelling}\u0000${normalized}` : null;
}

/**
 * The season's episodes: those filed under its AniList id, going by the episode's own id
 * before its title's because one title can hold several seasons. An id can also be borrowed
 * from another season, so a different season number in the playing title rules an episode out.
 * In any other title, seasons sharing the id are all left alone, since it could mean any of them.
 * A missing season number rules nothing out: file names often leave it off within one season.
 * Stats can also file a season under another id than the dictionary uses, so `playingVideoId`,
 * the episode the dictionary was picked for, brings in the episodes filed exactly like it.
 */
function findSeasonVideoIds(
  db: DatabaseSync,
  anilistId: number,
  playingVideoId: number | null,
): number[] {
  const rows = db
    .prepare(
      `WITH filed AS (
         SELECT v.video_id, v.anime_id, v.parsed_season AS season,
           COALESCE(art.anilist_id, a.anilist_id) AS anilist_id
         FROM imm_videos v
         JOIN imm_anime a ON a.anime_id = v.anime_id
         LEFT JOIN imm_media_art art ON art.video_id = v.video_id
         WHERE a.media_kind = 'anime'
       )
       SELECT filed.video_id AS videoId FROM filed
       LEFT JOIN filed playing ON playing.video_id = ?
       WHERE (
         filed.anilist_id = ?
         AND NOT CASE
           WHEN filed.anime_id IS playing.anime_id
             THEN COALESCE(filed.season <> playing.season, 0)
           ELSE EXISTS (
             SELECT 1 FROM filed other
             WHERE other.anime_id = filed.anime_id
               AND other.anilist_id = filed.anilist_id
               AND other.season <> filed.season
           )
         END
       ) OR (
         filed.anime_id = playing.anime_id
         AND filed.season IS playing.season
         AND filed.anilist_id IS playing.anilist_id
       )`,
    )
    .all(playingVideoId, anilistId) as Array<{ videoId: number }>;
  return rows.map((row) => row.videoId);
}

/**
 * Turns a season's stored words into names when they match one of its characters, for
 * sessions recorded before matches were stored or before the season's dictionary was
 * ready. Only sightings in this season move: 唯 stays a word elsewhere. The reading has
 * to match too, because dictionaries list characters such as 子 without one.
 *
 * Safe to run again: moved words are names, so later runs only see what is new.
 * Returns how many sightings moved. Call it inside a transaction.
 */
export function moveCharacterNames(
  db: DatabaseSync,
  anilistId: number,
  names: readonly CharacterName[],
  playingVideoId: number | null = null,
): number {
  const videoIds = findSeasonVideoIds(db, anilistId, playingVideoId);
  if (videoIds.length === 0) return 0;
  const keys = new Set(names.map(({ term, reading }) => nameKey(term.trim(), reading)));
  const inSeason = `sl.video_id IN (${videoIds.join(', ')})`;
  const words = (
    db
      .prepare(
        `SELECT id, word, reading, part_of_speech AS partOfSpeech, pos1, pos2, pos3,
           first_seen AS firstSeen, last_seen AS lastSeen
         FROM imm_words
         WHERE is_name = 0 AND id IN (
           SELECT o.word_id FROM imm_subtitle_lines sl
           JOIN imm_word_line_occurrences o ON o.line_id = sl.line_id
           WHERE ${inSeason})`,
      )
      .all() as unknown as StoredWordRow[]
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
      first_seen = MIN(COALESCE(first_seen, excluded.first_seen), COALESCE(excluded.first_seen, first_seen)),
      last_seen = MAX(COALESCE(last_seen, excluded.last_seen), COALESCE(excluded.last_seen, last_seen)),
      ${['part_of_speech', 'pos1', 'pos2', 'pos3']
        .map((tag) => `${tag} = CASE WHEN ${adoptTags} THEN excluded.${tag} ELSE ${tag} END,`)
        .join('\n      ')}
      vocabulary_visible = MAX(vocabulary_visible, excluded.vocabulary_visible)
    RETURNING id
  `);
  const scope = `word_id = ? AND line_id IN (SELECT sl.line_id FROM imm_subtitle_lines sl WHERE ${inSeason})`;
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
      `${inSeason} AND o.word_id IN (${makePlaceholders(ids)})`,
      ids,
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
        seconds(removal.removedFirstSeenMs) ?? word.firstSeen,
        seconds(removal.removedLastSeenMs) ?? word.lastSeen,
        removal.removedFrequency,
        isVocabularyStatsRowVisible({ ...word, headword: word.word, isName: 1 }) ? 1 : 0,
      ) as { id: number };
      copyOccurrences.run(name.id, removal.id);
      removeOccurrences.run(removal.id);
      moved += removal.removedFrequency;
    }
    applyLexicalRemovals(db, { words: removals, kanji: [] });
  });
  return moved;
}
