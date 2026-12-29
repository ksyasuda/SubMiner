import { formatNumber } from './formatters';

type KnownWordsLike = {
  wordsSeen: number;
  knownWordsSeen: number;
  knownWordRate: number | null;
};

/** Known words across sessions, or a dash when any session with words can't be compared. */
export function formatKnownWordsSeen(...sessions: KnownWordsLike[]): string {
  const counted = sessions.filter((session) => session.knownWordRate !== null);
  const incomplete = sessions.some(
    (session) => session.knownWordRate === null && session.wordsSeen > 0,
  );
  if (counted.length === 0 || incomplete) return '—';
  return formatNumber(counted.reduce((sum, session) => sum + session.knownWordsSeen, 0));
}
