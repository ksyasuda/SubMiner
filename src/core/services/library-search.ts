import type {
  StatsAnilistSearchResult,
  StatsTmdbSearchResult,
} from '../../types/stats-http-contract';
import { AnilistNotFoundError } from './anilist/anilist-graphql';
import type { AnilistQueryExecutor } from './anilist/season-resolver';
import type { TmdbClient } from './tmdb/tmdb-client';

const fields =
  'id format episodes season seasonYear description(asHtml: false) coverImage { large medium } title { romaji english native }';
type Result = StatsAnilistSearchResult & { format: string | null };

// Prefix IDs so numeric titles such as "86" remain searchable.
export async function searchAnime(query: string, execute: AnilistQueryExecutor) {
  if (/^#\d+$/.test(query)) {
    const id = Number(query.slice(1));
    if (!id || id > 2147483647) return [];
    const data = await execute<{ Media: Result | null }>(
      `query ($id:Int!) { Media(id:$id,type:ANIME){${fields}} }`,
      { id },
    ).catch((error: unknown) => {
      if (error instanceof AnilistNotFoundError) return null;
      throw error;
    });
    return data?.Media?.id === id ? [data.Media] : [];
  }
  const data = await execute<{ Page: { media: Result[] } }>(
    `query ($search:String!) {
    Page(perPage:10){ media(search:$search,type:ANIME){${fields}}}
  }`,
    { search: query },
  );
  return data.Page.media;
}

export async function searchTmdb(
  query: string,
  client: TmdbClient,
  signal?: AbortSignal,
): Promise<StatsTmdbSearchResult[]> {
  const id = /^(tv|movie)\/(\d+)$/i.exec(query);
  if (!id) return client.search(query, signal);
  const value = Number(id[2]);
  if (!Number.isSafeInteger(value) || value <= 0) return [];
  const item = await client.getDetails(
    id[1]!.toLowerCase() === 'tv' ? 'tv' : 'movie',
    value,
    signal,
  );
  if (!item) return [];
  const title = item.titleEnglish || item.titleNative || query;
  return [
    {
      tmdbId: item.tmdbId,
      tmdbType: item.tmdbType,
      title,
      originalTitle: item.titleNative || title,
      originalLanguage: item.originalLanguage,
      overview: item.description,
      posterUrl: item.posterUrl,
      year: item.year,
      isAnimation: item.isAnimation,
    },
  ];
}
