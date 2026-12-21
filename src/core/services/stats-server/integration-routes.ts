import { isProviderCover } from '../cover-thumbnail';
import { searchAnime, searchTmdb } from '../library-search';
import { executeAnilistQuery } from '../anilist/anilist-graphql';
import type { Context, Hono } from 'hono';
import type { AnkiConnectConfig } from '../../../types.js';
import {
  statsJson,
  type StatsAnkiBrowseResponse,
  type StatsAnilistAssignment,
} from '../../../types/stats-http-contract.js';
import { isTmdbMediaType } from '../../../shared/media-kind.js';
import { createAnilistRateLimiter, type AnilistRateLimiter } from '../anilist/rate-limiter.js';
import { TmdbApiKeyMissingError, type TmdbClient } from '../tmdb/tmdb-client.js';
import { registerStatsCoverRoutes } from '../stats-cover-routes.js';
import type { ImmersionTrackerService } from '../immersion-tracker-service.js';
import {
  buildAnkiNotePreview,
  countKnownWords,
  enrichSessionsWithKnownWordMetrics,
  isPositiveSafeInteger,
  loadKnownWordsSet,
  parsePositiveId,
  parsePositiveIdList,
} from './route-support.js';

const ANKI_CONNECT_FETCH_TIMEOUT_MS = 3_000;
const ANILIST_FETCH_TIMEOUT_MS = 3_000;

export function registerStatsIntegrationRoutes(
  app: Hono,
  tracker: ImmersionTrackerService,
  options?: {
    knownWordCachePath?: string;
    ankiConnectConfig?: AnkiConnectConfig;
    getAnkiConnectConfig?: () => AnkiConnectConfig | undefined;
    anilistRateLimiter?: AnilistRateLimiter;
    tmdbClient?: TmdbClient;
    resolveAnkiNoteId?: (noteId: number) => number;
  },
): void {
  const limiter = options?.anilistRateLimiter ?? createAnilistRateLimiter();
  const getAnkiConnectConfig = (): AnkiConnectConfig | undefined =>
    options?.getAnkiConnectConfig?.() ?? options?.ankiConnectConfig;
  app.get('/api/stats/anilist/search', async (c) => {
    const query = (c.req.query('q') ?? '').trim();
    if (!query) return c.json(statsJson('anilistSearch', []));
    try {
      const hits = await searchAnime(query, (request, variables) =>
        executeAnilistQuery(
          limiter,
          request,
          variables,
          c.req.raw.signal,
          ANILIST_FETCH_TIMEOUT_MS,
        ),
      );
      return c.json(statsJson('anilistSearch', hits));
    } catch {
      return c.json(statsJson('anilistSearch', []));
    }
  });

  const tmdbUnavailable = (c: Context, err: unknown) => {
    if (err instanceof TmdbApiKeyMissingError) {
      return c.json(statsJson('error', { error: err.message }), 503);
    }
    return c.json(statsJson('error', { error: 'TMDB request failed' }), 502);
  };

  app.get('/api/stats/tmdb/search', async (c) => {
    const query = (c.req.query('q') ?? '').trim();
    if (!query) return c.json(statsJson('tmdbSearch', []));
    const tmdbClient = options?.tmdbClient;
    if (!tmdbClient) return c.json(statsJson('tmdbSearch', []));
    try {
      return c.json(statsJson('tmdbSearch', await searchTmdb(query, tmdbClient, c.req.raw.signal)));
    } catch (err) {
      return tmdbUnavailable(c, err);
    }
  });

  app.patch('/api/stats/anime/:animeId/tmdb', async (c) => {
    const animeId = parsePositiveId(c.req.param('animeId'));
    if (animeId === null) return c.body(null, 400);
    const body = await c.req.json().catch(() => null);
    const tmdbId = body?.tmdbId;
    if (
      typeof tmdbId !== 'number' ||
      !Number.isInteger(tmdbId) ||
      tmdbId <= 0 ||
      !isTmdbMediaType(body?.tmdbType)
    ) {
      return c.body(null, 400);
    }
    if (!(await tracker.hasAnime(animeId))) return c.body(null, 404);
    const tmdbClient = options?.tmdbClient;
    if (!tmdbClient) return c.json(statsJson('error', { error: 'TMDB is not available' }), 503);
    try {
      const details = await tmdbClient.getDetails(body.tmdbType, tmdbId);
      if (!details) return c.body(null, 404);
      await tracker.reassignAnimeTmdb(animeId, details);
      return c.json(statsJson('reassignAnimeTmdb', { ok: true }));
    } catch (err) {
      return tmdbUnavailable(c, err);
    }
  });

  app.get('/api/stats/known-words', (c) => {
    const knownWordsSet = loadKnownWordsSet(options?.knownWordCachePath);
    if (!knownWordsSet) return c.json(statsJson('knownWords', []));
    return c.json(statsJson('knownWords', [...knownWordsSet]));
  });

  app.get('/api/stats/known-words-summary', async (c) => {
    const knownWordsSet = loadKnownWordsSet(options?.knownWordCachePath);
    if (!knownWordsSet) {
      return c.json(statsJson('knownWordsSummary', { totalUniqueWords: 0, knownWordCount: 0 }));
    }
    const headwords = await tracker.getAllDistinctHeadwords();
    return c.json(statsJson('knownWordsSummary', countKnownWords(headwords, knownWordsSet)));
  });

  app.get('/api/stats/anime/:animeId/known-words-summary', async (c) => {
    const animeId = parsePositiveId(c.req.param('animeId'));
    if (animeId === null) {
      return c.json(
        statsJson('animeKnownWordsSummary', { totalUniqueWords: 0, knownWordCount: 0 }),
        400,
      );
    }
    const knownWordsSet = loadKnownWordsSet(options?.knownWordCachePath);
    if (!knownWordsSet) {
      return c.json(
        statsJson('animeKnownWordsSummary', { totalUniqueWords: 0, knownWordCount: 0 }),
      );
    }
    const headwords = await tracker.getAnimeDistinctHeadwords(animeId);
    return c.json(statsJson('animeKnownWordsSummary', countKnownWords(headwords, knownWordsSet)));
  });

  app.get('/api/stats/media/:videoId/known-words-summary', async (c) => {
    const videoId = parsePositiveId(c.req.param('videoId'));
    if (videoId === null) {
      return c.json(
        statsJson('mediaKnownWordsSummary', { totalUniqueWords: 0, knownWordCount: 0 }),
        400,
      );
    }
    const knownWordsSet = loadKnownWordsSet(options?.knownWordCachePath);
    if (!knownWordsSet) {
      return c.json(
        statsJson('mediaKnownWordsSummary', { totalUniqueWords: 0, knownWordCount: 0 }),
      );
    }
    const headwords = await tracker.getMediaDistinctHeadwords(videoId);
    return c.json(statsJson('mediaKnownWordsSummary', countKnownWords(headwords, knownWordsSet)));
  });

  app.patch('/api/stats/anime/:animeId/anilist', async (c) => {
    const animeId = parsePositiveId(c.req.param('animeId'));
    if (animeId === null) return c.body(null, 400);
    const body = await c.req
      .json<Partial<Record<keyof StatsAnilistAssignment, unknown>>>()
      .catch(() => null);
    if (
      !isPositiveSafeInteger(body?.anilistId) ||
      body.anilistId > 2147483647 ||
      (body.coverUrl != null && !isProviderCover(body.coverUrl, 'anilist')) ||
      (body.episodesTotal != null && !isPositiveSafeInteger(body.episodesTotal)) ||
      (['format', 'titleRomaji', 'titleEnglish', 'titleNative', 'description'] as const).some(
        (key) =>
          body[key] != null &&
          (typeof body[key] !== 'string' ||
            body[key].length > (key === 'description' ? 65536 : 512)),
      )
    ) {
      return c.body(null, 400);
    }
    await tracker.reassignAnimeAnilist(animeId, body as StatsAnilistAssignment);
    return c.json(statsJson('reassignAnimeAnilist', { ok: true }));
  });

  registerStatsCoverRoutes(app, tracker);

  app.get('/api/stats/episode/:videoId/detail', async (c) => {
    const videoId = parsePositiveId(c.req.param('videoId'));
    if (videoId === null) return c.body(null, 400);
    const rawSessions = await tracker.getEpisodeSessions(videoId);
    const words = await tracker.getEpisodeWords(videoId);
    const cardEvents = await tracker.getEpisodeCardEvents(videoId);
    const sessions = await enrichSessionsWithKnownWordMetrics(
      tracker,
      rawSessions,
      options?.knownWordCachePath,
    );
    return c.json(statsJson('episodeDetail', { sessions, words, cardEvents }));
  });

  app.post('/api/stats/anki/browse', async (c) => {
    const noteId = parsePositiveId(c.req.query('noteId'));
    if (noteId === null) return c.body(null, 400);
    const ankiConfig = getAnkiConnectConfig();
    try {
      const response = await fetch(ankiConfig?.url ?? 'http://127.0.0.1:8765', {
        method: 'POST',
        headers: { 'Content-Type': 'application/json' },
        signal: AbortSignal.timeout(ANKI_CONNECT_FETCH_TIMEOUT_MS),
        body: JSON.stringify({
          action: 'guiBrowse',
          version: 6,
          params: { query: `nid:${noteId}` },
        }),
      });
      const result = (await response.json()) as StatsAnkiBrowseResponse;
      return c.json(statsJson('ankiBrowse', result));
    } catch {
      return c.json(statsJson('error', { error: 'Failed to reach AnkiConnect' }), 502);
    }
  });

  app.post('/api/stats/anki/notesInfo', async (c) => {
    const body = await c.req.json().catch(() => null);
    const noteIds = parsePositiveIdList(body?.noteIds);
    if (!noteIds) return c.body(null, 400);
    if (noteIds.length === 0) return c.json(statsJson('ankiNotesInfo', []));
    const resolvedNoteIds = Array.from(
      new Set(
        noteIds.map((noteId) => {
          const resolvedNoteId = options?.resolveAnkiNoteId?.(noteId);
          return isPositiveSafeInteger(resolvedNoteId) ? resolvedNoteId : noteId;
        }),
      ),
    );
    try {
      const ankiConfig = getAnkiConnectConfig();
      const response = await fetch(ankiConfig?.url ?? 'http://127.0.0.1:8765', {
        method: 'POST',
        headers: { 'Content-Type': 'application/json' },
        signal: AbortSignal.timeout(ANKI_CONNECT_FETCH_TIMEOUT_MS),
        body: JSON.stringify({
          action: 'notesInfo',
          version: 6,
          params: { notes: resolvedNoteIds },
        }),
      });
      const result = (await response.json()) as {
        result?: Array<{ noteId: number; fields: Record<string, { value: string }> }>;
      };
      return c.json(
        statsJson(
          'ankiNotesInfo',
          (result.result ?? []).map((note) => ({
            ...note,
            preview: buildAnkiNotePreview(note.fields, ankiConfig),
          })),
        ),
      );
    } catch {
      return c.json(statsJson('ankiNotesInfo', []), 502);
    }
  });
}
