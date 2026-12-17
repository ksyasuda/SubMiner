import type { AnilistRateLimiter } from './rate-limiter';
import { AnilistRateLimitedError, executeAnilistQuery } from './anilist-graphql';
import { immediateTransaction, type DatabaseSync } from '../immersion-tracker/sqlite';
import { getAnimeCoverArt, getCoverArt, upsertCoverArt } from '../immersion-tracker/query';
import {
  guessAnilistMediaInfo,
  runGuessit,
  type GuessAnilistMediaInfoDeps,
} from './anilist-updater';
import {
  resolveAnilistSeasonMedia,
  type AnilistQueryExecutor,
  type AnilistSeasonResolution,
} from './season-resolver';
import { updateAnimeAnilistInfoInTransaction } from '../immersion-tracker/query-maintenance';
import {
  getVideoTmdbLink,
  linkAnimeToTmdbTitleInTransaction,
} from '../immersion-tracker/live-action-link';
import type { LiveActionMetadataResolver } from '../tmdb/live-action-resolver';
import type { TmdbTitleDetails } from '../tmdb/tmdb-client';

const NO_MATCH_RETRY_MS = 5 * 60 * 1000;

type WriteCover = <T>(work: () => T) => Promise<T>;

export interface CoverArtFetcher {
  fetchIfMissing(
    db: DatabaseSync,
    videoId: number,
    canonicalTitle: string,
    write?: WriteCover,
  ): Promise<boolean>;
}

interface Logger {
  info(msg: string, ...args: unknown[]): void;
  warn(msg: string, ...args: unknown[]): void;
  error(msg: string, ...args: unknown[]): void;
}

interface CoverArtCandidate {
  title: string;
  source: 'guessit' | 'fallback';
  season: number | null;
  episode: number | null;
}

interface CoverArtFetcherOptions {
  runGuessit?: GuessAnilistMediaInfoDeps['runGuessit'];
  /** Live-action fallback consulted when AniList has no match for a title. */
  liveAction?: LiveActionMetadataResolver;
}

export function stripFilenameTags(raw: string): string {
  let title = raw.replace(/\.[A-Za-z0-9]{2,4}$/, '');

  title = title.replace(/^(?:\s*\[[^\]]*\]\s*)+/, '');
  title = title.replace(/[._]+/g, ' ');

  // Remove everything from " - S##E##" or " - ###" onward (season/episode markers)
  title = title.replace(/\s+-\s+S\d+E\d+.*$/i, '');
  title = title.replace(/\s+-\s+\d{2,}(\s+-\s+\d+)?(\s+-.+)?$/, '');
  title = title.replace(/\s+S\d+E\d+.*$/i, '');
  title = title.replace(/\s+S\d+\s*[- ]\s*\d+[: -].*$/i, '');
  title = title.replace(/\s+E\d+[: -].*$/i, '');
  title = title.replace(/^S\d+E\d+\s*[- ]\s*/i, '');

  // Remove bracketed/parenthesized tags: [WEBDL-1080p], (2022), etc.
  title = title.replace(/\s*\[[^\]]*\]\s*/g, ' ');
  title = title.replace(/\s*\([^)]*\d{4}[^)]*\)\s*/g, ' ');

  // Remove common codec/source tags that may appear without brackets
  title = title.replace(
    /\b(WEBDL|WEBRip|BluRay|BDRip|HDTV|DVDRip|x264|x265|H\.?264|H\.?265|AV1|AAC|FLAC|Opus|10bit|8bit|1080p|720p|480p|2160p|4K)\b[-.\w]*/gi,
    '',
  );

  // Remove trailing dashes and group tags like "-Retr0"
  title = title.replace(/\s*-\s*[\w]+$/, '');

  return title.trim().replace(/\s{2,}/g, ' ');
}

async function downloadImage(url: string): Promise<Buffer | null> {
  try {
    const res = await fetch(url);
    if (!res.ok) return null;
    const arrayBuf = await res.arrayBuffer();
    return Buffer.from(arrayBuf);
  } catch {
    return null;
  }
}

export function createCoverArtFetcher(
  rateLimiter: AnilistRateLimiter,
  logger: Logger,
  options: CoverArtFetcherOptions = {},
): CoverArtFetcher {
  const sharedCover = (db: DatabaseSync, videoId: number) => {
    const row = db
      .prepare('SELECT anime_id AS animeId FROM imm_videos WHERE video_id = ?')
      .get(videoId) as { animeId: number | null } | undefined;
    return row?.animeId ? getAnimeCoverArt(db, row.animeId) : null;
  };
  const reuseAnimeCoverArt = (db: DatabaseSync, videoId: number): boolean => {
    const shared = sharedCover(db, videoId);
    if (!shared?.coverBlob) {
      return false;
    }

    upsertCoverArt(db, videoId, {
      anilistId: shared.anilistId,
      coverUrl: shared.coverUrl,
      coverBlob: shared.coverBlob,
      titleRomaji: shared.titleRomaji,
      titleEnglish: shared.titleEnglish,
      episodesTotal: shared.episodesTotal,
    });
    return true;
  };

  const cacheNoMatch = (db: DatabaseSync, videoId: number): void => {
    upsertCoverArt(db, videoId, {
      anilistId: null,
      coverUrl: null,
      coverBlob: null,
      titleRomaji: null,
      titleEnglish: null,
      episodesTotal: null,
    });
  };

  // Links the video's library entry to the TMDB title and stores its poster.
  const storeLiveActionArt = async (
    db: DatabaseSync,
    videoId: number,
    details: TmdbTitleDetails,
    write: (work: () => boolean) => Promise<boolean>,
  ): Promise<boolean> => {
    const coverBlob = details.posterUrl ? await downloadImage(details.posterUrl) : null;
    return write(() => {
      const row = db
        .prepare(
          `SELECT v.anime_id AS animeId, a.anilist_id AS anilistId
                FROM imm_videos v LEFT JOIN imm_anime a ON a.anime_id = v.anime_id
                WHERE v.video_id = ?`,
        )
        .get(videoId) as { animeId: number | null; anilistId: number | null } | undefined;
      if (row?.anilistId != null) return false;
      if (row?.animeId) {
        const link = linkAnimeToTmdbTitleInTransaction(db, row.animeId, details, { mode: 'auto' });
        if (link.mergedAnimeIds.length > 0) {
          logger.info(
            'cover-art: folded library entries %s into %d (same TMDB title)',
            link.mergedAnimeIds.join(','),
            link.animeId,
          );
        }
      }
      upsertCoverArt(db, videoId, {
        anilistId: null,
        coverUrl: details.posterUrl,
        coverBlob,
        titleRomaji: null,
        titleEnglish: details.titleEnglish,
        episodesTotal: details.episodesTotal,
      });
      logger.info(
        'cover-art: linked videoId=%d to TMDB %s/%d "%s"',
        videoId,
        details.tmdbType,
        details.tmdbId,
        details.titleEnglish ?? details.titleNative ?? '',
      );
      return coverBlob !== null;
    });
  };

  const resolveCanonicalTitle = (
    db: DatabaseSync,
    videoId: number,
    fallbackTitle: string,
  ): string => {
    const row = db
      .prepare(
        `
          SELECT canonical_title AS canonicalTitle
          FROM imm_videos
          WHERE video_id = ?
          LIMIT 1
        `,
      )
      .get(videoId) as { canonicalTitle: string | null } | undefined;
    return row?.canonicalTitle?.trim() || fallbackTitle;
  };

  const resolveMediaInfo = async (
    db: DatabaseSync,
    videoId: number,
    canonicalTitle: string,
  ): Promise<CoverArtCandidate | null> => {
    const effectiveTitle = resolveCanonicalTitle(db, videoId, canonicalTitle);
    const parsed = await guessAnilistMediaInfo(null, effectiveTitle, {
      runGuessit: options.runGuessit ?? runGuessit,
    });
    if (!parsed) {
      return null;
    }
    return {
      title: parsed.title,
      season: parsed.season,
      episode: parsed.episode,
      source: parsed.source,
    };
  };

  return {
    async fetchIfMissing(
      db,
      videoId,
      canonicalTitle,
      commit = async (work) => immediateTransaction(db, work),
    ): Promise<boolean> {
      // Guard every asynchronous result, including negative cache writes.
      const readAssignment = db.prepare(`
        SELECT json_array(v.canonical_title,v.anime_id,v.anime_assignment_locked,a.media_kind,a.anilist_id,
          a.tmdb_type,a.tmdb_id,m.anilist_id,m.cover_url,m.cover_blob_hash,m.fetched_at_ms) AS identity,
          a.media_kind AS kind
        FROM imm_videos v LEFT JOIN imm_anime a ON a.anime_id=v.anime_id
        LEFT JOIN imm_media_art m ON m.video_id=v.video_id WHERE v.video_id=?`);
      const assignment = () =>
        readAssignment.get(videoId) as { identity: string; kind: string | null } | undefined;
      const initial = assignment();
      if (!initial || initial.kind === 'youtube') return false;
      const write = (work: () => boolean | void) =>
        commit(() => {
          if (assignment()?.identity !== initial.identity) return false;
          return work() ?? true;
        });
      const existing = getCoverArt(db, videoId);
      if (existing?.coverBlob) {
        return true;
      }

      if (existing?.coverUrl) {
        const coverBlob = await downloadImage(existing.coverUrl);
        if (coverBlob) {
          return write(() =>
            upsertCoverArt(db, videoId, {
              anilistId: existing.anilistId,
              coverUrl: existing.coverUrl,
              coverBlob,
              titleRomaji: existing.titleRomaji,
              titleEnglish: existing.titleEnglish,
              episodesTotal: existing.episodesTotal,
            }),
          );
        }
      }

      if (
        sharedCover(db, videoId)?.coverBlob &&
        (await write(() => reuseAnimeCoverArt(db, videoId)))
      ) {
        return true;
      }

      if (
        existing &&
        existing.coverUrl === null &&
        existing.anilistId === null &&
        Date.now() - existing.fetchedAtMs < NO_MATCH_RETRY_MS
      ) {
        return false;
      }

      // A live-action entry already knows its TMDB title; AniList has nothing
      // to add and would only produce a spurious anime match.
      const hasAnilistLink = Boolean(
        db
          .prepare(
            `SELECT 1 FROM imm_videos v JOIN imm_anime a ON a.anime_id = v.anime_id
         WHERE v.video_id = ? AND a.anilist_id IS NOT NULL`,
          )
          .get(videoId),
      );
      const tmdbLink = getVideoTmdbLink(db, videoId);
      if (tmdbLink && !hasAnilistLink) {
        const details = await options.liveAction?.resolveById(tmdbLink.tmdbType, tmdbLink.tmdbId);
        if (details) {
          return storeLiveActionArt(db, videoId, details, write);
        }
        await write(() => cacheNoMatch(db, videoId));
        return false;
      }

      const effectiveTitle = resolveCanonicalTitle(db, videoId, canonicalTitle);
      const cleaned = stripFilenameTags(effectiveTitle);
      if (!cleaned) {
        logger.warn('cover-art: empty title after stripping tags for videoId=%d', videoId);
        await write(() => cacheNoMatch(db, videoId));
        return false;
      }

      const parsedInfo = await resolveMediaInfo(db, videoId, canonicalTitle);
      const searchBase = parsedInfo?.title ?? cleaned;
      const searchTitles = searchBase === cleaned ? [searchBase] : ([searchBase, cleaned] as const);

      const execute: AnilistQueryExecutor = (query, variables) =>
        executeAnilistQuery(rateLimiter, query, variables);

      let resolution: AnilistSeasonResolution | null = null;
      try {
        for (const searchTitle of searchTitles) {
          logger.info('cover-art: searching Anilist for "%s" (videoId=%d)', searchTitle, videoId);
          resolution = await resolveAnilistSeasonMedia(
            {
              title: searchTitle,
              season: parsedInfo?.season ?? null,
              episode: parsedInfo?.episode ?? null,
            },
            { execute, logInfo: (message) => logger.info('%s', message) },
          );
          if (resolution) break;
        }
      } catch (err) {
        if (err instanceof AnilistRateLimitedError) {
          logger.warn('cover-art: rate-limited by Anilist, skipping videoId=%d', videoId);
          return false;
        }
        logger.error('cover-art: Anilist search error for "%s": %s', searchBase, err);
        return false;
      }

      if (resolution && !resolution.seasonResolved) {
        // Only the season 1 entry was found. Storing its artwork would leave a cover with
        // no AniList id, which the `existing.coverBlob` early return above serves forever,
        // so the season could never re-resolve once AniList publishes the relation.
        // Caching a plain no-match instead reuses the NO_MATCH_RETRY_MS retry window.
        logger.warn(
          'cover-art: could not find season %d of "%s" (only matched "%s"), caching no-match',
          resolution.requestedSeason,
          searchBase,
          resolution.title,
        );
        await write(() => cacheNoMatch(db, videoId));
        return false;
      }

      const selected = resolution?.media ?? null;
      if (!selected) {
        if (options.liveAction && !hasAnilistLink) {
          for (const searchTitle of searchTitles) {
            const details = await options.liveAction.resolveByTitle(searchTitle);
            if (details) {
              return storeLiveActionArt(db, videoId, details, write);
            }
          }
        }
        logger.info('cover-art: no Anilist or TMDB results for "%s", caching no-match', searchBase);
        await write(() => cacheNoMatch(db, videoId));
        return false;
      }

      const coverUrl = selected.coverImage?.large ?? selected.coverImage?.medium ?? null;
      let coverBlob: Buffer | null = null;
      if (coverUrl) {
        coverBlob = await downloadImage(coverUrl);
      }

      const saved = await write(() => {
        upsertCoverArt(db, videoId, {
          anilistId: selected.id,
          coverUrl,
          coverBlob,
          titleRomaji: selected.title?.romaji ?? null,
          titleEnglish: selected.title?.english ?? null,
          episodesTotal: selected.episodes ?? null,
        });

        updateAnimeAnilistInfoInTransaction(db, videoId, {
          anilistId: selected.id,
          titleRomaji: selected.title?.romaji ?? null,
          titleEnglish: selected.title?.english ?? null,
          titleNative: selected.title?.native ?? null,
          episodesTotal: selected.episodes ?? null,
          exactTitleMatch: resolution?.exactTitleMatch ?? false,
        });
      });

      if (!saved) return false;
      logger.info(
        'cover-art: cached art for videoId=%d anilistId=%d title="%s"',
        videoId,
        selected.id,
        selected.title?.romaji ?? searchBase,
      );

      return true;
    },
  };
}
