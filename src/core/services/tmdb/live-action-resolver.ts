import { lookupTitle } from '../../../shared/library-media';
import { normalizeTitleIdentity } from '../../utils/title-normalization';
import type { TmdbMediaType } from '../../../shared/media-kind';
import { TmdbApiKeyMissingError, type TmdbClient, type TmdbTitleDetails } from './tmdb-client';

const MAX_DETAIL_LOOKUPS = 3;

/**
 * Resolves live-action titles for the automatic cover-art path. Anime is
 * AniList's job, so only non-animated Japanese-language results qualify, and
 * a candidate must match the parsed title exactly under one of the names TMDB
 * knows for it. Fuzzy search hits are never trusted on their own: a stray
 * filename would otherwise pin the wrong show to a library entry.
 */
export interface LiveActionMetadataResolver {
  resolveByTitle(
    title: string,
    format?: 'movie' | 'series',
    signal?: AbortSignal,
  ): Promise<TmdbTitleDetails | null>;
  resolveById(tmdbType: TmdbMediaType, tmdbId: number): Promise<TmdbTitleDetails | null>;
}

interface Logger {
  info(msg: string, ...args: unknown[]): void;
  warn(msg: string, ...args: unknown[]): void;
}

export function titlesMatch(candidate: string, knownTitles: Iterable<string>): boolean {
  const key = normalizeTitleIdentity(candidate);
  if (!key) return false;
  for (const known of knownTitles) {
    if (normalizeTitleIdentity(lookupTitle(known).title) === key) return true;
  }
  return false;
}

export function createLiveActionMetadataResolver(
  client: TmdbClient,
  logger: Logger,
): LiveActionMetadataResolver {
  let warnedMissingKey = false;

  const guard = async <T>(work: () => Promise<T>, signal?: AbortSignal): Promise<T | null> => {
    try {
      return await work();
    } catch (err) {
      signal?.throwIfAborted();
      if (err instanceof TmdbApiKeyMissingError) {
        if (!warnedMissingKey) {
          warnedMissingKey = true;
          logger.info('tmdb: no API key configured, skipping live-action metadata lookups');
        }
        return null;
      }
      logger.warn('tmdb: lookup failed: %s', err instanceof Error ? err.message : String(err));
      return null;
    }
  };

  return {
    resolveByTitle(title, format, signal) {
      return guard(async () => {
        const lookup = lookupTitle(title);
        const results = await client.search(lookup.title, signal);
        const candidates = results
          .filter(
            (result) =>
              result.originalLanguage === 'ja' &&
              !result.isAnimation &&
              (!lookup.year || !result.year || lookup.year === result.year) &&
              (!format || result.tmdbType === (format === 'movie' ? 'movie' : 'tv')),
          )
          .slice(0, MAX_DETAIL_LOOKUPS);
        let matched: TmdbTitleDetails | null = null;
        for (const candidate of candidates) {
          signal?.throwIfAborted();
          const details = await client.getDetails(candidate.tmdbType, candidate.tmdbId, signal);
          if (
            details &&
            !details.isAnimation &&
            titlesMatch(lookup.title, details.allTitles) &&
            (!lookup.year || !details.year || details.year === lookup.year)
          ) {
            if (matched) return null;
            matched = details;
          }
        }
        return matched;
      }, signal);
    },
    resolveById(tmdbType, tmdbId) {
      return guard(() => client.getDetails(tmdbType, tmdbId));
    },
  };
}
