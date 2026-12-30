import { createKnownWordMatcher, type KnownWordSource } from './known-word-matcher';
import { getVocabularySummary } from './query-lexical';
import { Database } from './sqlite';
import { applyPragmas } from './storage';
import type { VocabularyStatsSummary } from './types';

export function executeVocabularySummaryTask(
  dbPath: string,
  knownWords: KnownWordSource | null,
): VocabularyStatsSummary {
  const db = new Database(dbPath);
  try {
    applyPragmas(db);
    return getVocabularySummary(db, knownWords && createKnownWordMatcher(knownWords));
  } finally {
    db.close();
  }
}
