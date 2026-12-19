import { useProviderSearch } from './useProviderSearch';
import { apiClient } from '../../lib/api-client';
import type { StatsTmdbSearchResult } from '../../types/stats';

interface TmdbSelectorProps {
  animeId: number;
  initialQuery: string;
  onClose: () => void;
  onLinked: () => void;
}

const MISSING_KEY_MESSAGE =
  'TMDB API key not configured. Set tmdb.apiKey or tmdb.apiKeyCommand in your config.';

function statusOf(err: unknown): number | null {
  const match = err instanceof Error ? /^Stats API error: (\d{3})\b/.exec(err.message) : null;
  return match ? Number(match[1]) : null;
}

// The stats API answers a missing key with 503 and the message from config.
function describeSearchError(err: unknown): string {
  if (statusOf(err) === 503) return MISSING_KEY_MESSAGE;
  return 'TMDB search failed. Check your connection and API key.';
}

// The link route answers 404 when TMDB has no details for the picked id or
// when the library entry itself is gone.
function describeLinkError(err: unknown): string {
  switch (statusOf(err)) {
    case 503:
      return MISSING_KEY_MESSAGE;
    case 404:
      return 'TMDB has no details for this title. Pick another result or refresh the Library.';
    default:
      return 'Linking to TMDB failed. Check your connection and try again.';
  }
}

export function TmdbSelector({ animeId, initialQuery, onClose, onLinked }: TmdbSelectorProps) {
  const { inputRef, query, handleInput, results, loading, linking, setLinking, error, setError } =
    useProviderSearch(animeId, initialQuery, apiClient.searchTmdb, describeSearchError);

  const handleSelect = async (media: StatsTmdbSearchResult) => {
    setLinking(media.tmdbId);
    setError(null);
    try {
      await apiClient.reassignAnimeTmdb(animeId, {
        tmdbId: media.tmdbId,
        tmdbType: media.tmdbType,
      });
      onLinked();
    } catch (err) {
      setError(describeLinkError(err));
      setLinking(null);
    }
  };

  // Dismissing mid-link would leave the caller unaware of a relink that is
  // still going to land, so the backdrop and close button wait for it.
  const handleDismiss = () => {
    if (linking === null) onClose();
  };

  return (
    <div
      className="fixed inset-0 z-50 flex items-start justify-center pt-[10vh]"
      onClick={handleDismiss}
    >
      <div className="absolute inset-0 bg-ctp-crust/70 backdrop-blur-[2px]" />
      <div
        className="relative bg-ctp-base border border-ctp-surface1 rounded-xl shadow-2xl w-full max-w-lg max-h-[70vh] flex flex-col animate-fade-in"
        onClick={(e) => e.stopPropagation()}
      >
        <div className="p-4 border-b border-ctp-surface1">
          <div className="flex items-center justify-between mb-3">
            <h3 className="text-sm font-semibold text-ctp-text">Select TMDB Title</h3>
            <button
              type="button"
              onClick={handleDismiss}
              disabled={linking !== null}
              className="text-ctp-overlay2 hover:text-ctp-text text-lg leading-none disabled:opacity-50"
            >
              {'✕'}
            </button>
          </div>
          <input
            ref={inputRef}
            disabled={linking !== null}
            type="text"
            value={query}
            onChange={(e) => handleInput(e.target.value)}
            placeholder="Title or TMDB ID (tv/123 or movie/123)"
            className="w-full bg-ctp-surface0 border border-ctp-surface1 rounded-lg px-3 py-2 text-sm text-ctp-text placeholder:text-ctp-overlay2 focus:outline-none focus:border-ctp-blue"
          />
        </div>

        <div className="flex-1 overflow-y-auto p-2">
          {loading && <div className="text-xs text-ctp-overlay2 p-3">Searching...</div>}
          {error && <div className="text-xs text-ctp-red p-3">{error}</div>}
          {!loading && !error && results.length === 0 && query.trim() && (
            <div className="text-xs text-ctp-overlay2 p-3">No results</div>
          )}
          {results.map((media) => (
            <button
              key={`${media.tmdbType}-${media.tmdbId}`}
              type="button"
              disabled={linking !== null}
              onClick={() => void handleSelect(media)}
              className="w-full flex items-center gap-3 p-2.5 rounded-lg hover:bg-ctp-surface0 transition-colors text-left disabled:opacity-50"
            >
              {media.posterUrl ? (
                <img
                  src={media.posterUrl}
                  alt=""
                  className="w-10 h-14 rounded object-cover shrink-0 bg-ctp-surface1"
                />
              ) : (
                <div className="w-10 h-14 rounded bg-ctp-surface1 shrink-0" />
              )}
              <div className="min-w-0 flex-1">
                <div className="text-sm text-ctp-text truncate">{media.title}</div>
                {media.originalTitle !== media.title && (
                  <div className="text-xs text-ctp-subtext0 truncate">{media.originalTitle}</div>
                )}
                <div className="text-xs text-ctp-overlay2 mt-0.5">
                  {media.tmdbType === 'movie' ? 'Movie' : 'TV'}
                  {media.year ? ` · ${media.year}` : ''}
                  {media.isAnimation ? ' · Animation' : ''}
                </div>
              </div>
              {linking === media.tmdbId ? (
                <span className="text-xs text-ctp-blue shrink-0">Linking...</span>
              ) : (
                <span className="text-xs text-ctp-overlay2 shrink-0">Select</span>
              )}
            </button>
          ))}
        </div>
      </div>
    </div>
  );
}
