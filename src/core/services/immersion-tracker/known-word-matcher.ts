import type { KnownWordCacheState } from '../../../anki-integration/known-word-cache-format';
import { KnownWordIndex } from '../../../anki-integration/known-word-index';
import type { NPlusOneMatchMode } from '../../../types';
import { getKnownWordLookups, type KnownWordToken } from '../tokenizer/known-word-match';

/** The user's known words and how to match them. Plain data, so it can be sent to a worker. */
export interface KnownWordSource {
  state: KnownWordCacheState;
  matchMode: NPlusOneMatchMode;
}

export type KnownWordMatcher = (word: KnownWordToken) => boolean;

/** Decides whether a stored word is known, by the same rules the subtitle overlay uses. */
export function createKnownWordMatcher({ state, matchMode }: KnownWordSource): KnownWordMatcher {
  const index = KnownWordIndex.fromState(state);
  return (word) =>
    getKnownWordLookups(word, matchMode).some(({ text, reading, options }) =>
      index.has(text, reading, options),
    );
}
