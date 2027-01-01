import { formatPercent } from './formatters';

/** Explains the word total, which also counts what the known-word and lookup rates leave out. */
export const WORDS_SEEN_TOOLTIP =
  'Every word in the subtitles, including grammar, names and repeats. Known-word and lookup rates count only vocabulary.';

type KnownWordsLike = {
  wordsSeen: number;
  knownWordsSeen: number;
  knownWordRate: number | null;
};

/**
 * Share of vocabulary words seen that are known, across sessions. A dash when any session with
 * words can't be compared.
 */
export function formatKnownWordRate(...sessions: KnownWordsLike[]): string {
  const counted = sessions.filter((session) => session.knownWordRate !== null);
  const incomplete = sessions.some(
    (session) => session.knownWordRate === null && session.wordsSeen > 0,
  );
  const wordsSeen = counted.reduce((sum, session) => sum + session.wordsSeen, 0);
  if (incomplete || wordsSeen === 0) return '—';
  return formatPercent(
    counted.reduce((sum, session) => sum + session.knownWordsSeen, 0) / wordsSeen,
  );
}
