import { useState, useEffect, useCallback } from 'react';
import { getStatsClient } from './useStatsApi';
import type { AnimeDetailData } from '../types/stats';

export function useAnimeDetail(animeId: number | null, catalogVersion = 0) {
  const [data, setData] = useState<AnimeDetailData | null>(null);
  const [loading, setLoading] = useState(false);
  const [error, setError] = useState<string | null>(null);
  const [reloadKey, setReloadKey] = useState(0);

  useEffect(() => {
    let cancelled = false;
    if (animeId === null) {
      setData(null);
      setLoading(false);
      setError(null);
      return () => {
        cancelled = true;
      };
    }
    setLoading(true);
    setError(null);
    getStatsClient()
      .getAnimeDetail(animeId)
      .then((next) => {
        if (cancelled) return;
        setData(next);
      })
      .catch((err: Error) => {
        if (cancelled) return;
        if (/^Stats API error: 404\b/.test(err.message)) setData(null);
        setError(err.message);
      })
      .finally(() => {
        if (cancelled) return;
        setLoading(false);
      });
    return () => {
      cancelled = true;
    };
  }, [animeId, reloadKey, catalogVersion]);

  const reload = useCallback(() => setReloadKey((k) => k + 1), []);

  // Keep open pickers mounted when refreshing the same entry in the background.
  const current = data?.detail?.animeId === animeId ? data : null;
  return { data: current, loading: loading && !current, error: current ? null : error, reload };
}
