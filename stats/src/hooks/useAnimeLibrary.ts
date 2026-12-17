import { useCallback, useMemo, useState, useEffect, useRef } from 'react';
import { BASE_URL } from '../lib/api-client';
import { getStatsClient } from './useStatsApi';
import type { AnimeLibraryGroup, StatsAnimeMergeRecommendation } from '../types/stats';

const BACKGROUND_REFRESH_MS = 30_000;

/**
 * The library as franchise cards (`groups`) plus every entry on its own
 * (`anime`), which merging and duplicate review work on.
 */
export function useAnimeLibrary() {
  const [groups, setGroups] = useState<AnimeLibraryGroup[]>([]);
  const anime = useMemo(() => groups.flatMap((group) => group.parts), [groups]);
  const [loading, setLoading] = useState(true);
  const [error, setError] = useState<string | null>(null);
  const [recommendations, setRecommendations] = useState<StatsAnimeMergeRecommendation[]>([]);
  const [dismissingRecommendationId, setDismissingRecommendationId] = useState<number | null>(null);
  const [recommendationActionError, setRecommendationActionError] = useState<string | null>(null);
  // Establish the polling baseline before fetching the first library snapshot.
  const [ready, setReady] = useState(!BASE_URL.startsWith('http'));
  const [reloadToken, setReloadToken] = useState(0);
  // Once the library has rendered, a failed background poll must not replace
  // it with the error screen (and unmount any open dialog with it).
  const hasLoadedRef = useRef(false);
  // Ids dismissed or merged away locally. A recommendations response that was
  // already in flight when the user acted would otherwise resurrect them.
  // Dismissed and merged rows never return to pending server-side, so the set
  // only ever suppresses genuinely stale data.
  const removedRecommendationIdsRef = useRef<Set<number>>(new Set());

  const reload = useCallback(() => {
    setReloadToken((token) => token + 1);
  }, []);

  useEffect(() => {
    if (!ready) return;
    let cancelled = false;
    const client = getStatsClient();
    client
      .getAnimeLibraryGroups()
      .then((data) => {
        if (!cancelled) {
          hasLoadedRef.current = true;
          setGroups(data);
          setError(null);
        }
      })
      .catch((err: Error) => {
        if (!cancelled && !hasLoadedRef.current) setError(err.message);
      })
      .finally(() => {
        if (!cancelled) setLoading(false);
      });

    // Recommendation support is deliberately non-blocking. An older backend
    // should still be able to display its library even when this endpoint is
    // unavailable.
    client
      .getAnimeMergeRecommendations()
      .then((data) => {
        if (!cancelled) {
          setRecommendations(
            data.recommendations.filter(
              (item) => !removedRecommendationIdsRef.current.has(item.recommendationId),
            ),
          );
          setRecommendationActionError(null);
        }
      })
      .catch(() => {
        // Preserve the last confirmed set. A transient polling failure should
        // not make a pending review silently disappear.
      });
    return () => {
      cancelled = true;
    };
  }, [ready, reloadToken]);

  useEffect(() => {
    let stopped = false;
    let previous: number | undefined;
    let first = true;
    let timer: number;
    async function check() {
      try {
        const response = await fetch(BASE_URL + '/api/stats/library-version', {
          cache: 'no-store',
          signal: AbortSignal.timeout(1500),
        });
        if (!response.ok) return;
        const version: unknown = await response.json();
        if (stopped || typeof version !== 'number') return;
        if (!first && version !== previous) reload();
        previous = version;
      } catch {
        // The normal background refresh still works with older Stats servers.
      } finally {
        if (!stopped) {
          if (first) setReady(true);
          first = false;
          timer = window.setTimeout(check, 1500);
        }
      }
    }
    if (BASE_URL.startsWith('http')) void check();
    const refreshOnFocus = () => reload();
    const interval = window.setInterval(reload, BACKGROUND_REFRESH_MS);
    window.addEventListener('focus', refreshOnFocus);
    return () => {
      stopped = true;
      window.clearTimeout(timer);
      window.clearInterval(interval);
      window.removeEventListener('focus', refreshOnFocus);
    };
  }, [reload]);

  const dismissRecommendation = useCallback(async (recommendationId: number) => {
    setDismissingRecommendationId(recommendationId);
    setRecommendationActionError(null);
    try {
      await getStatsClient().dismissAnimeMergeRecommendation(recommendationId);
      removedRecommendationIdsRef.current.add(recommendationId);
      setRecommendations((current) =>
        current.filter((item) => item.recommendationId !== recommendationId),
      );
    } catch {
      setRecommendationActionError('Could not dismiss this suggestion. Try again.');
    } finally {
      setDismissingRecommendationId(null);
    }
  }, []);

  const clearRecommendation = useCallback((recommendationId: number) => {
    removedRecommendationIdsRef.current.add(recommendationId);
    setRecommendations((current) =>
      current.filter((item) => item.recommendationId !== recommendationId),
    );
    setRecommendationActionError(null);
  }, []);

  return {
    groups,
    catalogVersion: reloadToken,
    ready,
    anime,
    loading,
    error,
    reload,
    recommendations,
    dismissRecommendation,
    dismissingRecommendationId,
    recommendationActionError,
    clearRecommendation,
  };
}
