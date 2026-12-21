import {
  hasResolvedCover,
  hasSharedMatch,
  publishStats,
} from '../immersion-tracker/library-catalog';
import path from 'node:path';
import {
  libraryCategory,
  cleanReleaseTitle,
  seasonNumber,
  numberedRelease,
  lookupTitle,
} from '../../../shared/library-media';
import { readNfo } from '../library-nfo';
import { libraryFileMatch } from '../immersion-tracker/library-schema';
import { fetchCover } from '../cover-thumbnail';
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
  anilistById,
  namedSeasons,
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

async function localMetadata(file: string) {
  const { dir, name } = path.parse(file);
  const sidecar = await readNfo(path.join(dir, name + '.nfo'));
  if (sidecar.details.format)
    return { ...sidecar.details, episodeSeason: sidecar.season, directory: dir };
  const season = await readNfo(path.join(dir, 'season.nfo'));
  const episodeSeason = sidecar.season ?? season.season;
  const seasonFolder = season.season != null || seasonNumber(path.basename(dir)) !== null;
  for (const source of [
    path.join(dir, 'movie.nfo'),
    path.join(dir, 'tvshow.nfo'),
    ...(seasonFolder ? [path.join(path.dirname(dir), 'tvshow.nfo')] : []),
  ]) {
    const entry = await readNfo(source);
    if (entry.details.format)
      return { ...entry.details, episodeSeason, directory: path.dirname(source) };
  }
  return episodeSeason == null ? null : { episodeSeason, directory: dir };
}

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

export async function downloadCoverImage(
  url: string,
  signal?: AbortSignal,
): Promise<Buffer | null> {
  try {
    return await fetchCover(url, signal);
  } catch {
    return null;
  }
}

export function createCoverArtFetcher(
  rateLimiter: AnilistRateLimiter,
  logger: Logger,
  options: CoverArtFetcherOptions = {},
): CoverArtFetcher {
  function publishMatch(
    db: DatabaseSync,
    videoId: number,
    format?: string | null,
    poster?: string | null,
  ) {
    const row = db.prepare('SELECT anime_id FROM imm_videos WHERE video_id=?').get(videoId) as
      | { anime_id: number | null }
      | undefined;
    if (row?.anime_id) publishStats(db, row.anime_id, false, format, poster);
  }

  const reuseAnimeCoverArt = (
    db: DatabaseSync,
    videoId: number,
    existing: ReturnType<typeof getCoverArt>,
  ): boolean => {
    const row = db
      .prepare('SELECT anime_id AS animeId FROM imm_videos WHERE video_id = ?')
      .get(videoId) as { animeId: number | null } | undefined;
    if (!row?.animeId) {
      return false;
    }

    const shared = getAnimeCoverArt(db, row.animeId);
    if (
      !shared ||
      !hasResolvedCover(db, shared) ||
      (existing?.coverUrl &&
        (existing.coverUrl !== shared.coverUrl || existing.anilistId !== shared.anilistId))
    ) {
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

  // A local poster's fetch timestamp records the scan, not a provider lookup.
  type LocalMiss = { until: number; fetchedAt: number };
  const localMisses = new WeakMap<DatabaseSync, Map<number, LocalMiss>>();
  const cacheNoMatch = (
    db: DatabaseSync,
    videoId: number,
    local: ReturnType<typeof getCoverArt>,
  ): void => {
    if (local) {
      let misses = localMisses.get(db);
      if (!misses) {
        misses = new Map<number, LocalMiss>();
        localMisses.set(db, misses);
      }
      const now = Date.now();
      for (const [id, miss] of misses) {
        if (miss.until > now) break;
        misses.delete(id);
      }
      misses.set(videoId, { until: now + NO_MATCH_RETRY_MS, fetchedAt: local.fetchedAtMs });
      return;
    }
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
    local: ReturnType<typeof getCoverArt>,
    write: (work: () => boolean) => Promise<boolean>,
  ): Promise<boolean> => {
    const coverBlob =
      local?.coverBlob ?? (details.posterUrl ? await downloadCoverImage(details.posterUrl) : null);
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
        coverUrl: local?.coverUrl ?? details.posterUrl,
        coverBlob,
        titleRomaji: null,
        titleEnglish: details.titleEnglish,
        episodesTotal: details.episodesTotal,
      });
      publishMatch(db, videoId, undefined, details.posterUrl);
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
          if (assignment()?.identity !== initial.identity || !unchanged()) return false;
          return work() ?? true;
        });
      const existing = getCoverArt(db, videoId);
      if (hasResolvedCover(db, existing)) return true;
      const local =
        existing?.coverBlob && existing.coverUrl?.startsWith('local:') ? existing : null;
      const miss = localMisses.get(db)?.get(videoId);
      if (miss && miss.fetchedAt === local?.fetchedAtMs && miss.until > Date.now()) return false;
      localMisses.get(db)?.delete(videoId);

      const identity = () =>
        db
          .prepare(
            `SELECT v.source_path AS file, a.anime_id AS animeId, a.tmdb_type AS tmdbType, a.anilist_id AS id, a.tmdb_id AS tmdb,
              CASE WHEN f.path IS NULL THEN v.parsed_season ELSE f.season END AS season,
              COALESCE(f.title,v.parsed_title) AS title, f.title AS indexedTitle, f.episode AS indexedEpisode
             FROM imm_videos v LEFT JOIN imm_anime a ON a.anime_id=v.anime_id
             LEFT JOIN home_files f ON ${libraryFileMatch} WHERE v.video_id=?`,
          )
          .get(videoId) as
          | {
              animeId: number | null;
              tmdbType: string | null;
              file: string | null;
              id: number | null;
              tmdb: number | null;
              season: number | null;
              title: string | null;
              indexedTitle: string | null;
              indexedEpisode: number | null;
            }
          | undefined;
      const original = identity();
      const unchanged = () => {
        const current = identity();
        return (
          !!current &&
          current.animeId === original?.animeId &&
          current.tmdbType === original?.tmdbType &&
          current.id === original?.id &&
          current.tmdb === original?.tmdb &&
          current.season === original?.season &&
          current.title === original?.title
        );
      };
      if (
        !local &&
        original?.animeId &&
        getAnimeCoverArt(db, original.animeId)?.coverBlob &&
        (await write(() => reuseAnimeCoverArt(db, videoId, existing)))
      )
        return true;
      // A Jellyfin sibling may be the newest video before it has its own art row.
      const sibling =
        !existing?.coverUrl &&
        (db
          .prepare(
            `SELECT art.video_id AS id
        FROM imm_videos v JOIN imm_anime a ON a.anime_id=v.anime_id
        JOIN imm_videos other ON other.anime_id=a.anime_id
        JOIN imm_media_art art ON art.video_id=other.video_id
        WHERE v.video_id=? AND art.cover_url LIKE 'https://%' AND art.anilist_id IS a.anilist_id
        AND art.cover_blob_hash IS NULL ORDER BY art.fetched_at_ms DESC LIMIT 1`,
          )
          .get(videoId) as { id: number } | undefined);
      const retry = sibling ? getCoverArt(db, sibling.id) : existing;
      if (retry?.coverUrl && !retry.coverUrl.startsWith('local:')) {
        const coverBlob = await downloadCoverImage(retry.coverUrl);
        if (!unchanged()) return false;
        if (coverBlob) {
          return write(() => {
            upsertCoverArt(db, videoId, {
              anilistId: retry.anilistId,
              coverUrl: retry.coverUrl,
              coverBlob,
              titleRomaji: retry.titleRomaji,
              titleEnglish: retry.titleEnglish,
              episodesTotal: retry.episodesTotal,
            });
            publishMatch(db, videoId);
            return true;
          });
        }
      }

      if (
        existing &&
        existing.coverUrl === null &&
        existing.anilistId === null &&
        Date.now() - existing.fetchedAtMs < NO_MATCH_RETRY_MS
      ) {
        return false;
      }

      // A saved match still needs retries and sibling artwork, but no title search.
      if (hasSharedMatch(db, videoId)) return false;

      // A live-action entry already knows its TMDB title; AniList has nothing
      // to add and would only produce a spurious anime match.
      const hasAnilistLink = Boolean(original?.id);
      const tmdbLink = getVideoTmdbLink(db, videoId);
      if (tmdbLink && !hasAnilistLink) {
        const details = await options.liveAction?.resolveById(tmdbLink.tmdbType, tmdbLink.tmdbId);
        if (!unchanged()) return false;
        if (details) {
          return storeLiveActionArt(db, videoId, details, local, write);
        }
        await write(() => cacheNoMatch(db, videoId, local));
        return false;
      }

      const effectiveTitle = resolveCanonicalTitle(db, videoId, canonicalTitle);
      const cleaned = original?.indexedTitle || stripFilenameTags(effectiveTitle);
      const file = original?.file;
      const nfo = file && path.isAbsolute(file) ? await localMetadata(file) : null;
      const knownSeason =
        nfo?.episodeSeason ??
        original?.season ??
        (file ? seasonNumber(path.basename(path.dirname(file))) : null);
      const parsedInfo = original?.indexedTitle
        ? {
            title: original.indexedTitle,
            season: original.season,
            episode: original.indexedEpisode,
          }
        : original?.id || (nfo?.anilistId && knownSeason != null)
          ? null
          : await resolveMediaInfo(db, videoId, canonicalTitle);
      const season = knownSeason ?? parsedInfo?.season;
      // An NFO beside the episode can identify this release directly. A parent
      // series NFO (or an unnumbered flat series) anchors the sequel lookup.
      const seasonNfo =
        nfo?.anilistId &&
        file &&
        nfo.directory === path.dirname(file) &&
        season &&
        (seasonNumber(path.basename(nfo.directory)) === season ||
          namedSeasons({
            id: nfo.anilistId,
            title: { english: nfo.name, romaji: path.basename(nfo.directory) },
          }).has(season));
      const anchorId =
        season && season > 1 && nfo?.format === 'TV' && !seasonNfo ? nfo.anilistId : undefined;
      const explicitId = original?.id ?? (anchorId ? undefined : nfo?.anilistId);
      if (!cleaned && !explicitId && !nfo?.name) {
        logger.warn('cover-art: empty title after stripping tags for videoId=%d', videoId);
        await write(() => cacheNoMatch(db, videoId, local));
        return false;
      }

      const searchBase = cleanReleaseTitle(
        nfo?.name ??
          (season && season > 1 ? original?.title : null) ??
          parsedInfo?.title ??
          cleaned,
      );
      const category = libraryCategory(file ? path.basename(file) : effectiveTitle, season);
      const format =
        nfo?.format === 'MOVIE' || category === 'movie'
          ? 'movie'
          : nfo?.format === 'TV' || parsedInfo?.episode || season
            ? 'series'
            : undefined;
      const searchTitles = [...new Set([searchBase, cleaned].filter(Boolean))];
      // A short folder alias may omit part of the release's actual title.
      if (file && !nfo?.name && format === 'series' && !lookupTitle(searchBase).year) {
        const stem = path.parse(file).name;
        const release = numberedRelease(stem)?.title ?? stem.match(/^(.+?)[ ._-]+s\d+e\d+/i)?.[1];
        if (release) {
          const full = cleanReleaseTitle(release);
          if (
            full.length > searchBase.length &&
            full.toLowerCase().startsWith(searchBase.toLowerCase()) &&
            !searchTitles.includes(full)
          )
            searchTitles.push(full);
        }
      }

      const execute: AnilistQueryExecutor = (query, variables) =>
        executeAnilistQuery(rateLimiter, query, variables);

      let resolution: Pick<
        AnilistSeasonResolution,
        'media' | 'exactTitleMatch' | 'seasonResolved' | 'requestedSeason' | 'title'
      > | null = null;
      let ambiguous = false;
      try {
        if (explicitId) {
          const media = await anilistById(explicitId, execute);
          if (media)
            resolution = {
              media,
              exactTitleMatch: true,
              seasonResolved: true,
              requestedSeason: null,
              title: searchBase,
            };
        } else
          for (const searchTitle of searchTitles) {
            logger.info('cover-art: searching Anilist for "%s" (videoId=%d)', searchTitle, videoId);
            resolution = await resolveAnilistSeasonMedia(
              {
                title: searchTitle,
                season,
                anchorId,
                episode: parsedInfo?.episode ?? null,
              },
              {
                execute,
                includeDescription: true,
                library: {
                  format,
                  allowSubtitle: format === 'series',
                  onAmbiguous: () => {
                    ambiguous = true;
                  },
                },
                logInfo: (message) => logger.info('%s', message),
              },
            );
            if (resolution || ambiguous || anchorId) break;
          }
      } catch (err) {
        if (local) cacheNoMatch(db, videoId, local);
        if (err instanceof AnilistRateLimitedError) {
          logger.warn('cover-art: rate-limited by Anilist, skipping videoId=%d', videoId);
          return false;
        }
        logger.error('cover-art: Anilist search error for "%s": %s', searchBase, err);
        return false;
      }

      if (!unchanged()) return false;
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
        await write(() => cacheNoMatch(db, videoId, local));
        return false;
      }

      const selected = resolution?.media ?? null;
      if (!selected) {
        if (options.liveAction && !explicitId && !anchorId && !ambiguous) {
          for (const searchTitle of searchTitles) {
            const details = await options.liveAction.resolveByTitle(searchTitle, format);
            if (!unchanged()) return false;
            if (details) {
              return storeLiveActionArt(db, videoId, details, local, write);
            }
          }
        }
        logger.info('cover-art: no Anilist or TMDB results for "%s", caching no-match', searchBase);
        await write(() => cacheNoMatch(db, videoId, local));
        return false;
      }

      const providerPoster = selected.coverImage?.large ?? selected.coverImage?.medium ?? null;
      const coverUrl = local?.coverUrl ?? providerPoster;
      const coverBlob = local?.coverBlob ?? (coverUrl ? await downloadCoverImage(coverUrl) : null);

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
        if (selected.description) {
          db.prepare(
            'UPDATE imm_anime SET description=COALESCE(description,?) WHERE anilist_id=?',
          ).run(selected.description, selected.id);
        }
        publishMatch(db, videoId, selected.format, providerPoster);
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
