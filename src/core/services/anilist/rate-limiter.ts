import { setTimeout as delay } from 'node:timers/promises';

const DEFAULT_MAX_PER_MINUTE = 20;
const WINDOW_MS = 60_000;
const SAFETY_REMAINING_THRESHOLD = 5;

export interface AnilistRateLimiter {
  acquire(signal?: AbortSignal): Promise<void>;
  recordResponse(headers: Headers, status?: number): void;
}

export function createAnilistRateLimiter(
  maxPerMinute = DEFAULT_MAX_PER_MINUTE,
): AnilistRateLimiter {
  const timestamps: number[] = [];
  let pauseUntilMs = 0;

  function pruneOld(now: number): void {
    const cutoff = now - WINDOW_MS;
    while (timestamps.length > 0 && timestamps[0]! < cutoff) {
      timestamps.shift();
    }
  }

  return {
    async acquire(signal?: AbortSignal): Promise<void> {
      // Other callers may have used a slot or extended a cooldown while we slept.
      for (;;) {
        signal?.throwIfAborted();
        const now = Date.now();
        pruneOld(now);
        const nextSlot = timestamps.length >= maxPerMinute ? timestamps[0]! + WINDOW_MS + 100 : 0;
        const waitMs = Math.max(nextSlot, pauseUntilMs) - now;
        if (waitMs <= 0) {
          timestamps.push(now);
          return;
        }
        if (signal) await delay(waitMs, undefined, { signal });
        else await new Promise((resolve) => setTimeout(resolve, waitMs));
      }
    },

    recordResponse(headers: Headers, status?: number): void {
      const remaining = headers.get('x-ratelimit-remaining');
      if (remaining !== null) {
        const n = parseInt(remaining, 10);
        if (Number.isFinite(n) && n < SAFETY_REMAINING_THRESHOLD) {
          const reset = headers.get('x-ratelimit-reset');
          if (reset) {
            const resetMs = parseInt(reset, 10) * 1000;
            if (Number.isFinite(resetMs)) {
              pauseUntilMs = Math.max(pauseUntilMs, resetMs);
            }
          } else {
            pauseUntilMs = Math.max(pauseUntilMs, Date.now() + WINDOW_MS);
          }
        }
      }

      const retryAfter = headers.get('retry-after');
      const now = Date.now();
      const until =
        retryAfter && !/^\d+$/.test(retryAfter)
          ? Date.parse(retryAfter)
          : now + Number(retryAfter) * 1000;
      if (Number.isFinite(until) && until > now) pauseUntilMs = Math.max(pauseUntilMs, until);
      else if (status === 429) pauseUntilMs = Math.max(pauseUntilMs, now + WINDOW_MS);
    },
  };
}
