import { searchAnime, searchTmdb } from '../../core/services/library-search';
import { setTimeout as delay } from 'node:timers/promises';
import { executeAnilistQuery } from '../../core/services/anilist/anilist-graphql';
import type { AnilistRateLimiter } from '../../core/services/anilist/rate-limiter';
import {
  anilistById,
  resolveAnilistSeasonMedia,
  type AnilistSeasonMedia,
  type AnilistQueryExecutor,
} from '../../core/services/anilist/season-resolver';
import type { LiveActionMetadataResolver } from '../../core/services/tmdb/live-action-resolver';
import type { TmdbSeasonClient } from '../../core/services/tmdb/tmdb-client';
import type { Details, Identity, Provider } from '../../home/types';

function anime(media: AnilistSeasonMedia, fallback: string): Details {
  return {
    providerId: media.id,
    episodesTotal: media.episodes ?? null,
    year: media.seasonYear,
    name: media.title?.english || media.title?.romaji || media.title?.native || fallback,
    format: media.format ?? null,
    kind: 'anime',
    description: media.description ?? null,
    poster: media.coverImage?.large ?? media.coverImage?.medium ?? null,
  };
}

export function createHomeLookup(
  limiter: AnilistRateLimiter,
  liveAction: LiveActionMetadataResolver,
  tmdb: TmdbSeasonClient,
) {
  let nextRequest = 0;
  function backgroundQuery(signal: AbortSignal): AnilistQueryExecutor {
    return async (query, variables) => {
      if (nextRequest > Date.now()) await delay(nextRequest - Date.now(), undefined, { signal });
      signal.throwIfAborted();
      try {
        return await executeAnilistQuery(limiter, query, variables, signal);
      } finally {
        nextRequest = Date.now() + 8000;
      }
    };
  }
  async function descriptions(ids: number[], signal: AbortSignal) {
    const data = await backgroundQuery(signal)<{
      Page: {
        media: {
          id: number;
          description: string | null;
          episodes: number | null;
          format: string | null;
        }[];
      };
    }>(
      `query ($ids: [Int]) {
      Page(page: 1, perPage: 50) {
        media(id_in: $ids, type: ANIME) { id episodes format description(asHtml: false) }
      }
    }`,
      { ids },
    );
    return data.Page.media;
  }
  async function lookup(
    { title, season, format, anilistId }: Identity,
    signal: AbortSignal,
  ): Promise<Details | null> {
    const execute = backgroundQuery(signal);
    if (anilistId) {
      const media = await anilistById(anilistId, execute);
      return media ? anime(media, title) : null;
    }
    let ambiguous = false;
    const match = await resolveAnilistSeasonMedia(
      { title, season },
      {
        includeDescription: true,
        execute,
        library: {
          format,
          onAmbiguous: () => {
            ambiguous = true;
          },
        },
      },
    );
    signal.throwIfAborted();
    if (match) return match.seasonResolved ? anime(match.media, match.title) : null;
    if (ambiguous) return null;
    const drama = await liveAction.resolveByTitle(title, format, signal);
    return (
      drama && {
        providerId: drama.tmdbId,
        episodesTotal: drama.episodesTotal,
        year: drama.year,
        name: drama.titleEnglish || drama.titleNative || title,
        format: drama.tmdbType.toUpperCase(),
        kind: 'live_action',
        description: drama.description,
        poster: drama.posterUrl,
      }
    );
  }
  async function search(
    provider: Provider,
    query: string,
    signal: AbortSignal,
  ): Promise<Details[]> {
    if (provider === 'tmdb') {
      return (await searchTmdb(query, tmdb, signal)).map((item) => ({
        providerId: item.tmdbId,
        year: item.year,
        name: item.title,
        format: item.tmdbType.toUpperCase(),
        kind: 'live_action',
        description: item.overview,
        poster: item.posterUrl,
      }));
    }
    const execute: AnilistQueryExecutor = (query, vars) =>
      executeAnilistQuery(limiter, query, vars, signal);
    return (await searchAnime(query, execute)).map((item) => anime(item, query));
  }
  return { lookup, search, descriptions, tmdb };
}
