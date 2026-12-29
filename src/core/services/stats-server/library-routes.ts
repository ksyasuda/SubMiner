import type { Hono } from 'hono';
import { statsJson } from '../../../types/stats-http-contract.js';
import {
  INCOMPATIBLE_PROVIDER_MERGE_MESSAGE,
  MEDIA_KIND_MISMATCH_MESSAGE,
  UNKNOWN_MOVE_TARGET_MESSAGE,
} from '../immersion-tracker/anime-merge.js';
import type { ImmersionTrackerService } from '../immersion-tracker-service.js';
import {
  buildSentenceSearchOptions,
  enrichSessionsWithKnownWordMetrics,
  isPositiveSafeInteger,
  loadKnownWordMatcher,
  loadKnownWords,
  parseAnimeGroupOverrideBody,
  parseBooleanQuery,
  parseDuplicateLineCleanupBody,
  parseExcludedWordsBody,
  parseDictionaryWordQuery,
  parseIntQuery,
  parsePositiveId,
  parsePositiveIdList,
  type KnownWordOptions,
} from './route-support.js';

export function registerStatsLibraryRoutes(
  app: Hono,
  tracker: ImmersionTrackerService,
  options?: KnownWordOptions & {
    resolveSentenceSearchHeadwords?: (term: string) => Promise<string[]> | string[];
  },
): void {
  app.get('/api/stats/vocabulary', async (c) => {
    const limit = parseIntQuery(c.req.query('limit'), 100, 500);
    const excludePos = c.req
      .query('excludePos')
      ?.split(',')
      .map((entry) => entry.trim())
      .filter(Boolean);
    const vocab = await tracker.getVocabularyStats(limit, excludePos);
    return c.json(statsJson('vocabulary', vocab));
  });

  app.get('/api/stats/vocabulary/summary', async (c) => {
    const summary = await tracker.getVocabularySummary(loadKnownWords(options));
    return c.json(statsJson('vocabularySummary', summary));
  });

  app.get('/api/stats/vocabulary/charts', async (c) => {
    return c.json(statsJson('vocabularyCharts', await tracker.getVocabularyChartData()));
  });

  app.get('/api/stats/vocabulary/words', async (c) => {
    const page = await tracker.getDictionaryWords(
      loadKnownWordMatcher(options),
      parseDictionaryWordQuery((name) => c.req.query(name)),
    );
    return c.json(statsJson('dictionaryWords', page));
  });

  app.get('/api/stats/vocabulary/coverage', async (c) => {
    const isKnown = loadKnownWordMatcher(options);
    const coverage = isKnown ? await tracker.getVocabularyCoverage(isKnown) : [];
    return c.json(statsJson('vocabularyCoverage', coverage));
  });

  app.get('/api/stats/excluded-words', async (c) => {
    return c.json(statsJson('excludedWords', await tracker.getStatsExcludedWords()));
  });

  app.put('/api/stats/excluded-words', async (c) => {
    const body = await c.req.json().catch(() => null);
    const words = parseExcludedWordsBody(body);
    if (!words) return c.body(null, 400);
    await tracker.replaceStatsExcludedWords(words);
    return c.json(statsJson('setExcludedWords', { ok: true }));
  });

  // Collapse animation bursts older versions recorded frame by frame. `dryRun` measures
  // the same scan without writing, so the confirmation the user sees is the real cost.
  app.post('/api/stats/maintenance/duplicate-lines', async (c) => {
    const contentType = c.req.header('content-type')?.split(';', 1)[0]?.trim().toLowerCase();
    if (contentType !== 'application/json') return c.body(null, 415);
    const body = await c.req.json().catch(() => null);
    const options = parseDuplicateLineCleanupBody(body);
    if (!options) return c.body(null, 400);
    const { dryRun, lookbackDays } = options;
    const result = await tracker.cleanupDuplicateSubtitleLines({ dryRun, lookbackDays });
    return c.json(statsJson('duplicateLineCleanup', result));
  });

  app.get('/api/stats/vocabulary/occurrences', async (c) => {
    const headword = (c.req.query('headword') ?? '').trim();
    const word = (c.req.query('word') ?? '').trim();
    const reading = (c.req.query('reading') ?? '').trim();
    const requestedForms = c.req.query('forms');
    const forms = requestedForms === 'word' || requestedForms === 'name' ? requestedForms : 'exact';
    // Legacy rows can lack a headword or form, so an all-forms lookup falls back the same
    // way the word list does. An exact lookup can only match a row that has both.
    const dictionaryWord = headword || word || reading;
    if (forms === 'exact' ? !headword || !word : !dictionaryWord) {
      return c.json(statsJson('wordOccurrences', []), 400);
    }
    const limit = parseIntQuery(c.req.query('limit'), 50, 500);
    const offset = parseIntQuery(c.req.query('offset'), 0, 10_000);
    const occurrences = await tracker.getWordOccurrences(
      dictionaryWord,
      word,
      reading,
      limit,
      offset,
      forms,
    );
    return c.json(statsJson('wordOccurrences', occurrences));
  });

  app.get('/api/stats/sentences/search', async (c) => {
    const query = (c.req.query('q') ?? '').trim();
    if (!query) return c.json(statsJson('sentenceSearch', []));
    const limit = parseIntQuery(c.req.query('limit'), 50, 100);
    const searchByHeadword = parseBooleanQuery(c.req.query('headword'), true);
    const searchOptions = await buildSentenceSearchOptions(
      query,
      searchByHeadword,
      options?.resolveSentenceSearchHeadwords,
    );
    const rows = await tracker.searchSubtitleSentences(query, limit, searchOptions);
    return c.json(statsJson('sentenceSearch', rows));
  });

  app.get('/api/stats/kanji', async (c) => {
    const limit = parseIntQuery(c.req.query('limit'), 100, 10_000);
    const kanji = await tracker.getKanjiStats(limit);
    return c.json(statsJson('kanji', kanji));
  });

  app.get('/api/stats/kanji/occurrences', async (c) => {
    const kanji = (c.req.query('kanji') ?? '').trim();
    if (!kanji) {
      return c.json(statsJson('kanjiOccurrences', []), 400);
    }
    const limit = parseIntQuery(c.req.query('limit'), 50, 500);
    const offset = parseIntQuery(c.req.query('offset'), 0, 10_000);
    const occurrences = await tracker.getKanjiOccurrences(kanji, limit, offset);
    return c.json(statsJson('kanjiOccurrences', occurrences));
  });

  app.get('/api/stats/vocabulary/:wordId/detail', async (c) => {
    const wordId = parsePositiveId(c.req.param('wordId'));
    if (wordId === null) return c.body(null, 400);
    const detail = await tracker.getWordDetail(wordId);
    if (!detail) return c.body(null, 404);
    const animeAppearances = await tracker.getWordAnimeAppearances(wordId);
    const similarWords = await tracker.getSimilarWords(wordId);
    return c.json(statsJson('wordDetail', { detail, animeAppearances, similarWords }));
  });

  app.get('/api/stats/kanji/:kanjiId/detail', async (c) => {
    const kanjiId = parsePositiveId(c.req.param('kanjiId'));
    if (kanjiId === null) return c.body(null, 400);
    const detail = await tracker.getKanjiDetail(kanjiId);
    if (!detail) return c.body(null, 404);
    const animeAppearances = await tracker.getKanjiAnimeAppearances(kanjiId);
    const words = await tracker.getKanjiWords(kanjiId);
    return c.json(statsJson('kanjiDetail', { detail, animeAppearances, words }));
  });

  app.get('/api/stats/media', async (c) => {
    const library = await tracker.getMediaLibrary();
    return c.json(statsJson('mediaLibrary', library));
  });

  app.get('/api/stats/media/:videoId', async (c) => {
    const videoId = parsePositiveId(c.req.param('videoId'));
    if (videoId === null) return c.json(statsJson('error', null), 400);
    const [detail, rawSessions, rollups] = await Promise.all([
      tracker.getMediaDetail(videoId),
      tracker.getMediaSessions(videoId, 100),
      tracker.getMediaDailyRollups(videoId, 90),
    ]);
    const sessions = await enrichSessionsWithKnownWordMetrics(tracker, rawSessions, options);
    return c.json(statsJson('mediaDetail', { detail, sessions, rollups }));
  });

  app.get('/api/stats/library-version', (c) => c.json(tracker.getLibraryVersion()));
  app.get('/api/stats/anime', async (c) => {
    const rows = await tracker.getAnimeLibrary();
    return c.json(statsJson('animeLibrary', rows));
  });

  // Registered before `/api/stats/anime/:animeId` so `groups` is not read as an id.
  app.get('/api/stats/anime/groups', async (c) => {
    return c.json(statsJson('animeLibraryGroups', await tracker.getAnimeLibraryGroups()));
  });

  app.get('/api/stats/anime/merge-recommendations', async (c) => {
    const recommendations = await tracker.getAnimeMergeRecommendations();
    return c.json(statsJson('animeMergeRecommendations', { recommendations }));
  });

  app.delete('/api/stats/anime/merge-recommendations/:recommendationId', async (c) => {
    const recommendationId = parsePositiveId(c.req.param('recommendationId'));
    if (recommendationId === null) return c.body(null, 400);
    const dismissed = await tracker.dismissAnimeMergeRecommendation(recommendationId);
    if (!dismissed) return c.body(null, 404);
    return c.json(statsJson('dismissAnimeMergeRecommendation', { ok: true }));
  });

  app.get('/api/stats/anime/:animeId', async (c) => {
    const animeId = parsePositiveId(c.req.param('animeId'));
    if (animeId === null) return c.body(null, 400);
    const detail = await tracker.getAnimeDetail(animeId);
    if (!detail) return c.body(null, 404);
    const [episodes, anilistEntries, group] = await Promise.all([
      tracker.getAnimeEpisodes(animeId),
      tracker.getAnimeAnilistEntries(animeId),
      tracker.getAnimeGroupPlacement(animeId),
    ]);
    return c.json(statsJson('animeDetail', { detail, episodes, anilistEntries, group }));
  });

  app.get('/api/stats/anime/:animeId/words', async (c) => {
    const animeId = parsePositiveId(c.req.param('animeId'));
    const limit = parseIntQuery(c.req.query('limit'), 50, 200);
    if (animeId === null) return c.body(null, 400);
    return c.json(statsJson('animeWords', await tracker.getAnimeWords(animeId, limit)));
  });

  app.get('/api/stats/anime/:animeId/rollups', async (c) => {
    const animeId = parsePositiveId(c.req.param('animeId'));
    const limit = parseIntQuery(c.req.query('limit'), 90, 365);
    if (animeId === null) return c.body(null, 400);
    return c.json(statsJson('animeRollups', await tracker.getAnimeDailyRollups(animeId, limit)));
  });

  app.patch('/api/stats/media/:videoId/watched', async (c) => {
    const videoId = parsePositiveId(c.req.param('videoId'));
    if (videoId === null) return c.body(null, 400);
    const body = await c.req.json().catch(() => null);
    const watched = typeof body?.watched === 'boolean' ? body.watched : true;
    await tracker.setVideoWatched(videoId, watched);
    return c.json(statsJson('setVideoWatched', { ok: true }));
  });

  app.delete('/api/stats/sessions', async (c) => {
    const body = await c.req.json().catch(() => null);
    const ids = parsePositiveIdList(body?.sessionIds);
    if (!ids || ids.length === 0) return c.body(null, 400);
    await tracker.deleteSessions(ids);
    return c.json(statsJson('deleteSessions', { ok: true }));
  });

  app.delete('/api/stats/sessions/:sessionId', async (c) => {
    const sessionId = parsePositiveId(c.req.param('sessionId'));
    if (sessionId === null) return c.body(null, 400);
    await tracker.deleteSession(sessionId);
    return c.json(statsJson('deleteSession', { ok: true }));
  });

  app.delete('/api/stats/media/:videoId', async (c) => {
    const videoId = parsePositiveId(c.req.param('videoId'));
    if (videoId === null) return c.body(null, 400);
    await tracker.deleteVideo(videoId);
    return c.json(statsJson('deleteVideo', { ok: true }));
  });

  app.delete('/api/stats/anime/:animeId', async (c) => {
    const animeId = parsePositiveId(c.req.param('animeId'));
    if (animeId === null) return c.body(null, 400);
    await tracker.deleteAnime(animeId);
    return c.json(statsJson('deleteAnime', { ok: true }));
  });

  app.put('/api/stats/anime/:animeId/group', async (c) => {
    const animeId = parsePositiveId(c.req.param('animeId'));
    if (animeId === null) return c.body(null, 400);
    const request = parseAnimeGroupOverrideBody(await c.req.json().catch(() => null));
    if (!request) return c.body(null, 400);
    if (request.mode === 'join' && request.targetAnimeId === animeId) return c.body(null, 400);
    const result = await tracker.setAnimeGroupOverride(animeId, request);
    if (result.ok) return c.json(statsJson('setAnimeGroupOverride', { ok: true }));
    if (result.reason === 'not-found') return c.body(null, 404);
    const error =
      result.reason === 'unsupported-kind'
        ? 'Only anime entries can be grouped.'
        : 'That title has no AniList entry to group with. Link it to AniList or merge the entries instead.';
    return c.json(statsJson('error', { error }), 409);
  });

  app.post('/api/stats/anime/:animeId/merge', async (c) => {
    const animeId = parsePositiveId(c.req.param('animeId'));
    if (animeId === null) return c.body(null, 400);
    const body = await c.req.json().catch(() => null);
    const parsedSourceAnimeIds = parsePositiveIdList(body?.sourceAnimeIds);
    if (!parsedSourceAnimeIds) return c.body(null, 400);
    const sourceAnimeIds = parsedSourceAnimeIds.filter((id) => id !== animeId);
    if (sourceAnimeIds.length === 0) return c.body(null, 400);
    let summary: Awaited<ReturnType<typeof tracker.mergeAnime>>;
    try {
      summary = await tracker.mergeAnime(animeId, sourceAnimeIds);
    } catch (error) {
      // Mixing providers or kinds is a rejected request, not a server fault,
      // so the dashboard can explain it instead of showing a bare 500.
      if (
        error instanceof Error &&
        (error.message === INCOMPATIBLE_PROVIDER_MERGE_MESSAGE ||
          error.message === MEDIA_KIND_MISMATCH_MESSAGE)
      ) {
        return c.json(statsJson('error', { error: error.message }), 409);
      }
      throw error;
    }
    // Nothing folded means the target or every source was already gone, so the
    // caller should not be told the merge succeeded.
    if (summary.mergedAnimeIds.length === 0) return c.body(null, 404);
    return c.json(
      statsJson('mergeAnime', {
        ok: true,
        animeId: summary.survivingAnimeId,
        mergedAnimeIds: summary.mergedAnimeIds,
        movedVideos: summary.movedVideos,
      }),
    );
  });

  app.patch('/api/stats/media/:videoId/anime', async (c) => {
    const videoId = parsePositiveId(c.req.param('videoId'));
    if (videoId === null) return c.body(null, 400);
    const body = await c.req.json().catch(() => null);
    const animeId = body?.animeId;
    if (!isPositiveSafeInteger(animeId)) return c.body(null, 400);
    try {
      const summary = await tracker.moveVideoToAnime(videoId, animeId);
      return c.json(
        statsJson('moveVideoToAnime', {
          ok: true,
          animeId: summary.targetAnimeId,
          previousAnimeId: summary.previousAnimeId,
          removedPreviousAnime: summary.removedPreviousAnime,
        }),
      );
    } catch (error) {
      // Only a missing episode or entry is a 404; storage failures must not be
      // reported to the caller as "not found".
      if (error instanceof Error && error.message === UNKNOWN_MOVE_TARGET_MESSAGE) {
        return c.body(null, 404);
      }
      if (error instanceof Error && error.message === MEDIA_KIND_MISMATCH_MESSAGE) {
        return c.text(MEDIA_KIND_MISMATCH_MESSAGE, 409);
      }
      throw error;
    }
  });
}
