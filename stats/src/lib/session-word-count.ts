import { formatNumber } from './formatters';

type SessionWordCountLike = {
  tokensSeen: number;
};

export function getSessionDisplayWordCount(value: SessionWordCountLike): number {
  return value.tokensSeen;
}

type KnownWordsLike = { knownWordsSeen: number; knownWordRate: number | null };

/** Known words across sessions, or a dash when none of them has Anki data to compare with. */
export function formatKnownWordsSeen(...sessions: KnownWordsLike[]): string {
  const counted = sessions.filter((session) => session.knownWordRate !== null);
  if (counted.length === 0) return '—';
  return formatNumber(counted.reduce((sum, session) => sum + session.knownWordsSeen, 0));
}
