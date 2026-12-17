import { useEffect, useRef, useState } from 'react';
import { normalizeAnilistSearchQuery } from '../../lib/anilist-search-query';

export function useProviderSearch<T>(
  animeId: number,
  initialQuery: string,
  search: (query: string, signal?: AbortSignal) => Promise<T[]>,
  describeError?: (error: unknown) => string,
) {
  const inputRef = useRef<HTMLInputElement>(null);
  const [draft, setDraft] = useState<{ animeId: number; value: string } | null>(null);
  const [results, setResults] = useState<T[]>([]);
  const [loading, setLoading] = useState(false);
  const [error, setError] = useState<string | null>(null);
  const [linking, setLinking] = useState<number | null>(null);
  // Follow title corrections until the user starts typing.
  const editing = draft?.animeId === animeId;
  const query = editing ? draft.value : normalizeAnilistSearchQuery(initialQuery);
  useEffect(() => {
    inputRef.current?.focus();
    setLinking(null);
    setDraft(null);
  }, [animeId]);

  useEffect(() => {
    const term = normalizeAnilistSearchQuery(query);
    setResults([]);
    setError(null);
    setLoading(Boolean(term));
    if (!term) return;
    const controller = new AbortController();
    const { signal } = controller;
    async function run() {
      try {
        const hits = await search(term, signal);
        if (!signal.aborted) setResults(hits);
      } catch (err) {
        if (!signal.aborted && describeError) setError(describeError(err));
      } finally {
        if (!signal.aborted) setLoading(false);
      }
    }
    const timer = editing ? setTimeout(run, 400) : undefined;
    if (!editing) void run();
    return () => {
      clearTimeout(timer);
      controller.abort();
    };
  }, [animeId, query, editing, search, describeError]);

  const handleInput = (value: string) => setDraft({ animeId, value });
  return { inputRef, query, handleInput, loading, results, linking, setLinking, error, setError };
}
