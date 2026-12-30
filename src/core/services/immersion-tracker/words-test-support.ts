import { createKnownWordMatcher, type KnownWordSource } from './known-word-matcher';
import { executeQueuedWrite, type TrackerPreparedStatements } from './storage';

/** A known-word cache holding `words`, each known in any reading. */
export function knownWordSource(...words: string[]): KnownWordSource {
  return {
    state: { version: 1, refreshedAtMs: 1, scope: 'deck:test', words },
    matchMode: 'headword',
  };
}

export const knownWordMatcher = (...words: string[]) =>
  createKnownWordMatcher(knownWordSource(...words));

/** Records one sighting of a word through the live write path. */
export function recordWord(
  stmts: TrackerPreparedStatements,
  [headword, word, reading, partOfSpeech, pos1, pos2, pos3, firstSeen, lastSeen]: [
    headword: string,
    word: string,
    reading: string,
    partOfSpeech: string,
    pos1: string,
    pos2: string,
    pos3: string,
    firstSeen: number,
    lastSeen: number,
  ],
  extra: { headwordReading?: string; isName?: boolean; frequencyRank?: number } = {},
): void {
  executeQueuedWrite(
    {
      kind: 'word',
      headword,
      word,
      reading,
      headwordReading: extra.headwordReading ?? '',
      isName: extra.isName ?? false,
      partOfSpeech,
      pos1,
      pos2,
      pos3,
      firstSeen,
      lastSeen,
      frequencyRank: extra.frequencyRank ?? null,
    },
    stmts,
  );
}
