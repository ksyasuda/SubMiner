import type { SessionEvent } from '../types/stats';
import { EventType } from '../types/stats';

export interface LookupRateDisplay {
  shortValue: string;
  longValue: string;
}

/** Lookups per 100 vocabulary words, since grammar and names are rarely looked up. */
export function buildLookupRateDisplay(
  yomitanLookupCount: number,
  wordsSeen: number,
): LookupRateDisplay | null {
  if (!Number.isFinite(yomitanLookupCount) || !Number.isFinite(wordsSeen) || wordsSeen <= 0) {
    return null;
  }
  const per100 = ((Math.max(0, yomitanLookupCount) / wordsSeen) * 100).toFixed(1);
  return {
    shortValue: `${per100} / 100 vocab`,
    longValue: `${per100} lookups per 100 vocabulary words`,
  };
}

export function getYomitanLookupEvents(events: SessionEvent[]): SessionEvent[] {
  return events.filter((event) => event.eventType === EventType.YOMITAN_LOOKUP);
}
