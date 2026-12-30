import {
  existingLibraryAnime,
  hasResolvedCover,
  bindWatched,
  findLibraryFile,
  publishStats,
  readPoster,
} from './immersion-tracker/library-catalog';
import { catalogVersion } from './immersion-tracker/library-schema';
import path from 'node:path';
import * as fs from 'node:fs';
import { randomUUID } from 'node:crypto';
import { withMaintenanceLock } from './immersion-tracker/compaction-file';
import { createLogger } from '../../logger';
import { sanitizeMediaTitle, toMediaIdentityPath } from '../../shared/media-identity';
import { MediaGenerator } from '../../media-generator';
import { compactCover, fetchCover, isProviderCover } from './cover-thumbnail';
import {
  compactStoredCovers,
  discardYoutubeProbeCache,
} from './immersion-tracker/compact-metadata';
import type { CoverArtFetcher } from './anilist/cover-art-fetcher';
import type { AnilistRelationFetcher } from './anilist/franchise-relation-fetcher';
import {
  createFranchiseRelationRefresher,
  type FranchiseRelationRefresher,
} from './immersion-tracker/franchise-relation-refresher';
import {
  getAnimeGroupPlacement,
  getAnimeLibraryGroups,
  setAnimeGroupOverride,
  type AnimeGroupOverrideResult,
  type AnimeGroupOverrideTarget,
} from './immersion-tracker/query-library-groups';
import { getLocalVideoMetadata, guessAnimeVideoMetadata } from './immersion-tracker/metadata';
import {
  pruneRawRetention,
  pruneRollupRetention,
  runOptimizeMaintenance,
  rollupZoneChanged,
  runRollupMaintenance,
} from './immersion-tracker/maintenance';
import { hasLegacyLookupEvents } from './immersion-tracker/compaction';
import { IdleCompaction } from './immersion-tracker/idle-compaction';
import {
  Database,
  tryImmediateWrite,
  immediateTransaction,
  isDatabaseBusy,
  type DatabaseSync,
} from './immersion-tracker/sqlite';
import {
  PlaybackWriter,
  recoverPlayback,
  savePendingPlayback,
  type Playback,
  type FinishedPlayback,
} from './immersion-tracker/playback-writer';
import {
  applyPragmas,
  ensureSchema,
  findManualDirectoryAnimeAssignment,
  getManualAnimeAssignment,
  getOrCreateAnimeRecord,
  linkVideoToAnimeRecord,
  linkYoutubeVideoToAnimeRecord,
  updateVideoMetadataRecord,
  updateVideoTitleRecord,
  upsertYoutubeVideoMetadata,
} from './immersion-tracker/storage';
import {
  rebuildLifetimeSummaries as rebuildLifetimeSummaryTables,
  rebuildLifetimeSummariesInTransaction,
  recomputeLifetimeAnimeFromMedia,
  recomputeLifetimeGlobalFromSummaries,
  repairLifetimeSummariesFromMedia,
  shouldBackfillLifetimeSummaries,
} from './immersion-tracker/lifetime';
import {
  getCountableWords,
  getDailyRollups,
  getMonthlyRollups,
  getQueryHints,
  getSessionSummaries,
  getSessionTimeline,
  getSessionWordsByLine,
  type WordScope,
} from './immersion-tracker/query-sessions';
import { getStatsExcludedWords, isProperNoun } from './immersion-tracker/countable-words';
import { moveCharacterNames, type CharacterName } from './immersion-tracker/name-backfill';
import type { KnownWordMatcher, KnownWordSource } from './immersion-tracker/known-word-matcher';
import { getTrendsDashboard } from './immersion-tracker/query-trends';
import {
  getDictionaryWordPage,
  getVocabularyCoverage,
} from './immersion-tracker/query-vocabulary-words';
import type {
  StatsDayRange,
  StatsDictionaryWordQuery,
  StatsTrendGroupBy,
  StatsTrendRange,
  StatsWordOccurrenceForms,
} from '../../types/stats-http-contract';
import type { AnimeGroupPlacement, AnimeLibraryGroup } from '../../types/stats-wire';
import {
  getKanjiAnimeAppearances,
  getKanjiDetail,
  getKanjiOccurrences,
  getKanjiStats,
  getKanjiWords,
  getSessionEvents,
  getSimilarWords,
  getVocabularyChartData,
  getVocabularyStats,
  replaceStatsExcludedWords,
  searchSubtitleSentences,
  getWordAnimeAppearances,
  getWordDetail,
  getWordOccurrences,
} from './immersion-tracker/query-lexical';
import {
  getAnimeAnilistEntries,
  getAnimeCoverArt,
  getAnimeDailyRollups,
  getAnimeDetail,
  getAnimeEpisodes,
  getAnimeLibrary,
  getAnimeWords,
  getCoverArt,
  getEpisodeCardEvents,
  getEpisodeSessions,
  getEpisodeWords,
  getEpisodesPerDay,
  getMediaDailyRollups,
  getMediaDetail,
  getMediaLibrary,
  getMediaSessions,
  getNewAnimePerDay,
  getStreakCalendar,
  getWatchTimePerAnime,
} from './immersion-tracker/query-library';
import {
  cleanupVocabularyStats,
  clearAnimeCoverArt,
  getVideoDurationMs,
  markVideoWatched,
  upsertCoverArt,
} from './immersion-tracker/query-maintenance';
import {
  DeleteMaintenanceWorkerRuntime,
  type RunDeleteMaintenanceTask,
} from './immersion-tracker/delete-maintenance-worker-runtime';
import {
  VocabularySummaryWorkerRuntime,
  type RunVocabularySummaryTask,
} from './immersion-tracker/vocabulary-summary-worker-runtime';
import { LexicalRollupWorkerRuntime } from './immersion-tracker/lexical-rollup-worker-runtime';
import { areLexicalDailyRollupsReady } from './immersion-tracker/lexical-rollups';
import { DeleteMaintenanceScheduler } from './immersion-tracker/delete-maintenance-scheduler';
import {
  cleanupDuplicateSubtitleLines,
  type DuplicateSubtitleLineCleanupOptions,
  type DuplicateSubtitleLineCleanupSummary,
} from './immersion-tracker/duplicate-line-cleanup';
import {
  storeJellyfinMetadata,
  type JellyfinMetadata,
} from './immersion-tracker/jellyfin-metadata';
import { repairJellyfinStreamVideoLinks } from './immersion-tracker/jellyfin-link-repair';
import {
  dismissAnimeMergeRecommendation,
  getAnimeMergeRecommendations,
  repairLegacySeasonlessAnimeRows,
  resolveAnimeAnilistConflictInTransaction,
  type AnimeMergeRecommendation,
} from './immersion-tracker/anime-season-repair';
import {
  mergeAnimeRecords,
  moveVideoToAnime as moveVideoToAnimeQuery,
  type AnimeMergeSummary,
  type VideoMoveSummary,
} from './immersion-tracker/anime-merge';
import {
  linkAnimeToTmdbTitleInTransaction,
  type LiveActionLinkResult,
  type LiveActionTitleInput,
} from './immersion-tracker/live-action-link';
import {
  buildVideoKey,
  createInitialSessionState,
  isKanji,
  isRemoteSource,
  normalizeMediaPath,
  normalizeText,
  resolveBoundedInt,
  sanitizePayload,
  secToMs,
} from './immersion-tracker/reducer';
import { DEFAULT_MIN_WATCH_RATIO } from '../../shared/watch-threshold';
import { enqueueWrite } from './immersion-tracker/queue';
import { nowMs } from './immersion-tracker/time';
import {
  DEFAULT_BATCH_SIZE,
  DEFAULT_FLUSH_INTERVAL_MS,
  DEFAULT_MAINTENANCE_INTERVAL_MS,
  DEFAULT_MAX_PAYLOAD_BYTES,
  DEFAULT_QUEUE_CAP,
  EVENT_CARD_MINED,
  EVENT_MEDIA_BUFFER,
  EVENT_PAUSE_END,
  EVENT_PAUSE_START,
  EVENT_SEEK_BACKWARD,
  EVENT_SEEK_FORWARD,
  EVENT_SUBTITLE_LINE,
  EVENT_YOMITAN_LOOKUP,
  SOURCE_TYPE_LOCAL,
  SOURCE_TYPE_REMOTE,
  type ImmersionSessionRollupRow,
  type EpisodeCardEventRow,
  type EpisodesPerDayRow,
  type ImmersionTrackerOptions,
  type KanjiAnimeAppearanceRow,
  type KanjiDetailRow,
  type KanjiOccurrenceRow,
  type KanjiStatsRow,
  type KanjiWordRow,
  type LifetimeRebuildSummary,
  type LegacyVocabularyPosResolution,
  type LegacyVocabularyPosRow,
  type AnimeAnilistEntryRow,
  type AnimeDetailRow,
  type AnimeEpisodeRow,
  type AnimeLibraryRow,
  type AnimeWordRow,
  type MediaArtRow,
  type MediaDetailRow,
  type MediaLibraryRow,
  type NewAnimePerDayRow,
  type QueuedWrite,
  type SentenceSearchOptions,
  type SentenceSearchResultRow,
  type SessionEventRow,
  type SessionState,
  type SessionSummaryQueryRow,
  type SessionTimelineRow,
  type SimilarWordRow,
  type StatsExcludedWordRow,
  type StreakCalendarRow,
  type VocabularyCleanupSummary,
  type VocabularyStatsSummary,
  type WatchTimePerAnimeRow,
  type WordAnimeAppearanceRow,
  type WordDetailRow,
  type WordOccurrenceRow,
  type VocabularyStatsRow,
  type CountedWordOccurrence,
} from './immersion-tracker/types';
import type { MergedToken } from '../../types';
import { shouldExcludeTokenFromVocabularyPersistence } from './tokenizer/annotation-stage';
import { deriveStoredPartOfSpeech } from './tokenizer/part-of-speech';
import { probeYoutubeVideoMetadata } from './youtube/metadata-probe';

const YOUTUBE_COVER_RETRY_MS = 5 * 60 * 1000;
const YOUTUBE_SCREENSHOT_MAX_SECONDS = 120;
const YOUTUBE_OEMBED_ENDPOINT = 'https://www.youtube.com/oembed';
const YOUTUBE_ID_PATTERN = /^[A-Za-z0-9_-]{6,}$/;
const YOUTUBE_METADATA_REFRESH_MS = 24 * 60 * 60 * 1000;
const DELETE_MAINTENANCE_BATCH_WINDOW_MS = 10;

function isValidYouTubeVideoId(value: string | null): boolean {
  return Boolean(value && YOUTUBE_ID_PATTERN.test(value));
}

function extractYouTubeVideoId(mediaUrl: string): string | null {
  let parsed: URL;
  try {
    parsed = new URL(mediaUrl);
  } catch {
    return null;
  }

  const host = parsed.hostname.toLowerCase();
  if (
    host !== 'youtu.be' &&
    !host.endsWith('.youtu.be') &&
    !host.endsWith('youtube.com') &&
    !host.endsWith('youtube-nocookie.com')
  ) {
    return null;
  }

  if (host === 'youtu.be' || host.endsWith('.youtu.be')) {
    const pathId = parsed.pathname.split('/').filter(Boolean)[0];
    return isValidYouTubeVideoId(pathId ?? null) ? (pathId as string) : null;
  }

  const queryId = parsed.searchParams.get('v') ?? parsed.searchParams.get('vi') ?? null;
  if (isValidYouTubeVideoId(queryId)) {
    return queryId;
  }

  const pathParts = parsed.pathname.split('/').filter(Boolean);
  for (let i = 0; i < pathParts.length; i += 1) {
    const current = pathParts[i];
    const next = pathParts[i + 1];
    if (!current || !next) continue;
    if (
      current.toLowerCase() === 'shorts' ||
      current.toLowerCase() === 'embed' ||
      current.toLowerCase() === 'live' ||
      current.toLowerCase() === 'v'
    ) {
      const candidate = decodeURIComponent(next);
      if (isValidYouTubeVideoId(candidate)) {
        return candidate;
      }
    }
  }

  return null;
}

function buildYouTubeThumbnailUrls(videoId: string): string[] {
  return [
    `https://i.ytimg.com/vi/${videoId}/maxresdefault.jpg`,
    `https://i.ytimg.com/vi/${videoId}/hqdefault.jpg`,
    `https://i.ytimg.com/vi/${videoId}/sddefault.jpg`,
    `https://i.ytimg.com/vi/${videoId}/mqdefault.jpg`,
    `https://i.ytimg.com/vi/${videoId}/0.jpg`,
    `https://i.ytimg.com/vi/${videoId}/default.jpg`,
  ];
}

async function fetchYouTubeOEmbedThumbnail(mediaUrl: string): Promise<string | null> {
  try {
    const response = await fetch(
      `${YOUTUBE_OEMBED_ENDPOINT}?url=${encodeURIComponent(mediaUrl)}&format=json`,
    );
    if (!response.ok) {
      return null;
    }
    const payload = (await response.json()) as { thumbnail_url?: unknown };
    const candidate = typeof payload.thumbnail_url === 'string' ? payload.thumbnail_url.trim() : '';
    return candidate || null;
  } catch {
    return null;
  }
}

async function downloadImage(url: string): Promise<Buffer | null> {
  try {
    const response = await fetch(url);
    if (!response.ok) return null;
    const contentType = response.headers.get('content-type');
    if (contentType && !contentType.toLowerCase().startsWith('image/')) {
      return null;
    }
    return Buffer.from(await response.arrayBuffer());
  } catch {
    return null;
  }
}

export type {
  AnimeAnilistEntryRow,
  AnimeDetailRow,
  AnimeEpisodeRow,
  AnimeLibraryRow,
  AnimeWordRow,
  EpisodeCardEventRow,
  EpisodesPerDayRow,
  ImmersionSessionRollupRow,
  ImmersionTrackerOptions,
  ImmersionTrackerPolicy,
  KanjiAnimeAppearanceRow,
  KanjiDetailRow,
  KanjiOccurrenceRow,
  KanjiStatsRow,
  KanjiWordRow,
  MediaArtRow,
  MediaDetailRow,
  MediaLibraryRow,
  NewAnimePerDayRow,
  SessionEventRow,
  SessionSummaryQueryRow,
  SessionTimelineRow,
  SimilarWordRow,
  StatsExcludedWordRow,
  StreakCalendarRow,
  WatchTimePerAnimeRow,
  WordAnimeAppearanceRow,
  WordDetailRow,
  WordOccurrenceRow,
  VocabularyStatsRow,
} from './immersion-tracker/types';

export interface JellyfinPlaybackMetadataInput extends JellyfinMetadata {
  mediaPath: string;
}

function buildJellyfinStatsMediaPath(mediaPath: string, itemId: string): string {
  const normalizedItemId = normalizeText(itemId);
  if (!normalizedItemId) {
    return toMediaIdentityPath(mediaPath);
  }
  try {
    const parsed = new URL(mediaPath);
    return `jellyfin://${parsed.host}/item/${encodeURIComponent(normalizedItemId)}`;
  } catch {
    return `jellyfin://item/${encodeURIComponent(normalizedItemId)}`;
  }
}

const JELLYFIN_MEDIA_ALIAS_QUERY_KEYS = [
  'api_key',
  'ApiKey',
  'StartTimeTicks',
  'AudioStreamIndex',
  'SubtitleStreamIndex',
];

function deleteSearchParamsCaseInsensitive(searchParams: URLSearchParams, names: string[]): void {
  const loweredNames = new Set(names.map((name) => name.toLowerCase()));
  for (const key of [...searchParams.keys()]) {
    if (loweredNames.has(key.toLowerCase())) {
      searchParams.delete(key);
    }
  }
}

function buildJellyfinMediaPathAliasCandidates(mediaPath: string): string[] {
  const candidates = new Set<string>([mediaPath]);
  try {
    const parsed = new URL(mediaPath);
    deleteSearchParamsCaseInsensitive(parsed.searchParams, JELLYFIN_MEDIA_ALIAS_QUERY_KEYS);
    candidates.add(parsed.toString());
  } catch {
    // Non-URL fallback paths are already represented by the raw candidate.
  }
  return [...candidates];
}

export class ImmersionTrackerService {
  private readonly logger = createLogger('main:immersion-tracker');
  private readonly db: DatabaseSync;
  private readonly queue: QueuedWrite[] = [];
  private readonly queueCap: number;
  private readonly batchSize: number;
  private readonly flushIntervalMs: number;
  private readonly maintenanceIntervalMs: number;
  private readonly maxPayloadBytes: number;
  private readonly eventsRetentionMs: number;
  private readonly telemetryRetentionMs: number;
  private readonly sessionsRetentionMs: number;
  private readonly eventsRetentionDays: number | null;
  private readonly telemetryRetentionDays: number | null;
  private readonly sessionsRetentionDays: number | null;
  private readonly dailyRollupRetentionMs: number;
  private readonly monthlyRollupRetentionMs: number;
  private readonly vacuumIntervalMs: number;
  private readonly dbPath: string;
  private readonly writeLock = {
    locked: false,
    reasons: new Set<'flush' | 'delete-maintenance' | 'lexical-rollup-backfill'>(),
  };
  private readonly destroyDeleteMaintenanceRunner: () => void;
  private readonly runVocabularySummaryTask: (
    knownWords: KnownWordSource | null,
  ) => Promise<VocabularyStatsSummary>;
  private readonly vocabularySummariesInFlight = new Map<string, Promise<VocabularyStatsSummary>>();
  private readonly destroyVocabularySummaryRunner: () => void;
  private readonly runLexicalRollupBackfillTask: () => Promise<void>;
  private readonly destroyLexicalRollupBackfillRunner: () => void;
  private readonly deleteMaintenanceScheduler: DeleteMaintenanceScheduler;
  private flushTimer: ReturnType<typeof setTimeout> | null = null;
  private maintenanceTimer: ReturnType<typeof setInterval> | null = null;
  private flushScheduled = false;
  private droppedWriteCount = 0;
  private preserveWriteQueueUntilDrained = false;
  private readonly compaction: IdleCompaction;
  private isDestroyed = false;
  private sessionState: SessionState | null = null;
  private currentVideoKey = '';
  private currentMediaPathOrUrl = '';
  private playback?: Playback;
  private readonly finished: FinishedPlayback[] = [];
  private readonly writer: PlaybackWriter;
  private readonly mediaGenerator = new MediaGenerator();
  private coverArtFetcher: CoverArtFetcher | null = null;
  private franchiseRelations: FranchiseRelationRefresher | null = null;
  private readonly pendingCoverFetches = new Map<number, Promise<boolean>>();
  private readonly pendingYoutubeMetadataFetches = new Map<number, Promise<void>>();
  private readonly recordedSubtitleKeys = new Set<string>();
  private readonly pendingAnimeMetadataUpdates = new Map<number, Promise<void>>();
  private readonly pendingJellyfin = new Map<string, JellyfinMetadata>();
  private readonly mediaPathAliases = new Map<string, string>();
  private readonly resolveLegacyVocabularyPos:
    | ((row: LegacyVocabularyPosRow) => Promise<LegacyVocabularyPosResolution | null>)
    | undefined;

  constructor(
    options: ImmersionTrackerOptions,
    dependencies: {
      runDeleteMaintenanceTask?: RunDeleteMaintenanceTask;
      destroyDeleteMaintenanceRunner?: () => void;
      runVocabularySummaryTask?: RunVocabularySummaryTask;
      destroyVocabularySummaryRunner?: () => void;
      runLexicalRollupBackfillTask?: (dbPath: string) => Promise<void>;
      destroyLexicalRollupBackfillRunner?: () => void;
    } = {},
  ) {
    this.dbPath = options.dbPath;
    this.resolveLegacyVocabularyPos = options.resolveLegacyVocabularyPos;
    let runDeleteMaintenanceTask: RunDeleteMaintenanceTask;
    if (dependencies.runDeleteMaintenanceTask) {
      runDeleteMaintenanceTask = dependencies.runDeleteMaintenanceTask;
      this.destroyDeleteMaintenanceRunner =
        dependencies.destroyDeleteMaintenanceRunner ?? (() => {});
    } else {
      const deleteMaintenanceRuntime = new DeleteMaintenanceWorkerRuntime();
      runDeleteMaintenanceTask = (dbPath, task) => deleteMaintenanceRuntime.run(dbPath, task);
      this.destroyDeleteMaintenanceRunner = () => deleteMaintenanceRuntime.destroy();
    }
    this.deleteMaintenanceScheduler = new DeleteMaintenanceScheduler({
      batchWindowMs: DELETE_MAINTENANCE_BATCH_WINDOW_MS,
      runTask: (task) => runDeleteMaintenanceTask(this.dbPath, task),
      onBusy: () => {
        this.requireWriteQueueDrained('delete maintenance');
        this.setWriteLock('delete-maintenance', true);
      },
      onIdle: () => {
        this.setWriteLock('delete-maintenance', false);
      },
    });
    if (dependencies.runVocabularySummaryTask) {
      this.runVocabularySummaryTask = (knownWords) =>
        dependencies.runVocabularySummaryTask!(this.dbPath, knownWords);
      this.destroyVocabularySummaryRunner =
        dependencies.destroyVocabularySummaryRunner ?? (() => {});
    } else {
      const vocabularySummaryRuntime = new VocabularySummaryWorkerRuntime();
      this.runVocabularySummaryTask = (knownWords) =>
        vocabularySummaryRuntime.run(this.dbPath, knownWords);
      this.destroyVocabularySummaryRunner = () => vocabularySummaryRuntime.destroy();
    }
    if (dependencies.runLexicalRollupBackfillTask) {
      this.runLexicalRollupBackfillTask = () =>
        dependencies.runLexicalRollupBackfillTask!(this.dbPath);
      this.destroyLexicalRollupBackfillRunner =
        dependencies.destroyLexicalRollupBackfillRunner ?? (() => {});
    } else {
      const lexicalRollupRuntime = new LexicalRollupWorkerRuntime();
      this.runLexicalRollupBackfillTask = () => lexicalRollupRuntime.run(this.dbPath);
      this.destroyLexicalRollupBackfillRunner = () => lexicalRollupRuntime.destroy();
    }
    const parentDir = path.dirname(this.dbPath);
    if (!fs.existsSync(parentDir)) {
      fs.mkdirSync(parentDir, { recursive: true });
    }

    const policy = options.policy ?? {};
    this.queueCap = resolveBoundedInt(policy.queueCap, DEFAULT_QUEUE_CAP, 100, 100_000);
    this.batchSize = resolveBoundedInt(policy.batchSize, DEFAULT_BATCH_SIZE, 1, 10_000);
    this.flushIntervalMs = resolveBoundedInt(
      policy.flushIntervalMs,
      DEFAULT_FLUSH_INTERVAL_MS,
      50,
      60_000,
    );
    this.maintenanceIntervalMs = resolveBoundedInt(
      policy.maintenanceIntervalMs,
      DEFAULT_MAINTENANCE_INTERVAL_MS,
      60_000,
      7 * 24 * 60 * 60 * 1000,
    );
    this.maxPayloadBytes = resolveBoundedInt(
      policy.payloadCapBytes,
      DEFAULT_MAX_PAYLOAD_BYTES,
      64,
      8192,
    );

    const retention = policy.retention ?? {};
    const daysToRetentionWindow = (
      value: number | undefined,
      fallbackDays: number,
      maxDays: number,
    ): { ms: number; days: number | null } => {
      const resolvedDays = resolveBoundedInt(value, fallbackDays, 0, maxDays);
      return {
        ms: resolvedDays === 0 ? Number.POSITIVE_INFINITY : resolvedDays * 86_400_000,
        days: resolvedDays === 0 ? null : resolvedDays,
      };
    };

    const eventsRetention = daysToRetentionWindow(retention.eventsDays, 7, 3650);
    const telemetryRetention = daysToRetentionWindow(retention.telemetryDays, 30, 3650);
    const sessionsRetention = daysToRetentionWindow(retention.sessionsDays, 30, 3650);
    this.eventsRetentionMs = eventsRetention.ms;
    this.eventsRetentionDays = eventsRetention.days;
    this.telemetryRetentionMs = telemetryRetention.ms;
    this.telemetryRetentionDays = telemetryRetention.days;
    this.sessionsRetentionMs = sessionsRetention.ms;
    this.sessionsRetentionDays = sessionsRetention.days;
    this.dailyRollupRetentionMs = daysToRetentionWindow(retention.dailyRollupsDays, 365, 36500).ms;
    this.monthlyRollupRetentionMs = daysToRetentionWindow(
      retention.monthlyRollupsDays,
      5 * 365,
      36500,
    ).ms;
    this.vacuumIntervalMs = daysToRetentionWindow(retention.vacuumIntervalDays, 7, 3650).ms;
    this.db = new Database(this.dbPath);
    try {
      applyPragmas(this.db, 0);
      if (!tryImmediateWrite(this.db)) throw new Error('Stats database is locked');
      ensureSchema(this.db, options.legacyHomePath);
      const recover = () => recoverPlayback(this.dbPath, this.db);
      const reconciledSessions =
        this.dbPath === ':memory:' ? recover() : withMaintenanceLock(this.dbPath, 'idle', recover);
      if (reconciledSessions > 0) {
        this.logger.info(
          `Recovered stale active sessions on startup: reconciledSessions=${reconciledSessions}`,
        );
      }
      const jellyfinRepair = repairJellyfinStreamVideoLinks(this.db);
      if (jellyfinRepair.repaired > 0) {
        this.logger.info(
          `Repaired Jellyfin stats links on startup: scanned=${jellyfinRepair.scanned} repaired=${jellyfinRepair.repaired}`,
        );
      }
      const seasonRepair = repairLegacySeasonlessAnimeRows(this.db);
      if (seasonRepair.movedVideos > 0 || seasonRepair.deletedAnimeRows > 0) {
        this.logger.info(
          `Repaired season-scoped stats links on startup: scanned=${seasonRepair.scanned} movedVideos=${seasonRepair.movedVideos} deletedAnimeRows=${seasonRepair.deletedAnimeRows}`,
        );
        repairLifetimeSummariesFromMedia(this.db);
      }
      if (shouldBackfillLifetimeSummaries(this.db)) {
        const result = rebuildLifetimeSummaryTables(this.db);
        if (result.appliedSessions > 0) {
          this.logger.info(
            `Backfilled lifetime summaries from retained sessions: appliedSessions=${result.appliedSessions}`,
          );
        }
      }
      this.compaction = new IdleCompaction({
        db: this.db,
        dbPath: this.dbPath,
        intervalMs: this.vacuumIntervalMs,
        rollupRetention: {
          dailyRollupRetentionMs: this.dailyRollupRetentionMs,
          monthlyRollupRetentionMs: this.monthlyRollupRetentionMs,
        },
        idle: () =>
          !this.finished.length &&
          !this.sessionState &&
          !this.writeLock.locked &&
          this.queue.length === 0,
        warn: (error) => this.logger.warn('Stats compaction deferred', error),
      });
      this.writer = new PlaybackWriter(this.dbPath, this.db);
    } catch (error) {
      this.db.close();
      throw error;
    }
    try {
      this.startBackgroundTasks();
    } catch (error) {
      this.destroy();
      throw error;
    }
  }

  private startBackgroundTasks(): void {
    this.scheduleMaintenance();
    void compactStoredCovers(
      this.db,
      () => this.isDestroyed,
      () => this.writeLock.locked,
    ).catch((error: unknown) => {
      this.logger.warn('Could not compact cached covers', error);
    });
    if (!areLexicalDailyRollupsReady(this.db)) this.startLexicalRollupBackfill();
    this.scheduleFlush();
    this.linkRecoveredVideos();
  }

  destroy(): void {
    if (this.isDestroyed) return;
    if (this.flushTimer) {
      clearTimeout(this.flushTimer);
      this.flushTimer = null;
    }
    if (this.maintenanceTimer) {
      clearInterval(this.maintenanceTimer);
      this.maintenanceTimer = null;
    }
    this.compaction.destroy();
    try {
      this.finalizeActiveSession();
      if (this.finished.length) this.flushNow();
      if (this.finished.length) savePendingPlayback(this.dbPath, this.finished);
    } catch (error) {
      this.logger.warn('Failed to save outstanding playback on shutdown', error);
    } finally {
      this.isDestroyed = true;
      if (this.flushTimer) clearTimeout(this.flushTimer);
      this.franchiseRelations?.stop();
      this.deleteMaintenanceScheduler.destroy();
      this.destroyDeleteMaintenanceRunner();
      this.destroyVocabularySummaryRunner();
      this.destroyLexicalRollupBackfillRunner();
      this.writer.close();
      this.db.close();
    }
  }

  private waitForWriter<T>(write: () => T): Promise<T> {
    return this.retryTransaction(() => immediateTransaction(this.db, write));
  }

  // For operations that own their BEGIN IMMEDIATE. Never hold a transaction
  // while awaiting network, tokenizer or worker results.
  private async retryTransaction<T>(transaction: () => T | Promise<T>): Promise<T> {
    this.compaction.pause();
    const deadline = Date.now() + 120_000;
    try {
      while (!this.isDestroyed) {
        try {
          return await transaction();
        } catch (error) {
          if (
            !isDatabaseBusy(error) &&
            !(error instanceof Error && /statements in progress/i.test(error.message))
          )
            throw error;
          if (Date.now() >= deadline) throw error;
          await new Promise((resolve) => setTimeout(resolve, 50));
        }
      }
      throw new Error('Immersion tracker is shutting down');
    } finally {
      if (!this.sessionState) this.compaction.schedule();
    }
  }

  deferCompactionForHome(): void {
    this.compaction.pause();
    if (!this.sessionState) this.compaction.schedule();
  }

  pauseCompactionForSync(): () => void {
    return this.compaction.pauseForSync();
  }

  async getSessionSummaries(
    limit = 50,
    dayRange?: StatsDayRange,
  ): Promise<SessionSummaryQueryRow[]> {
    return getSessionSummaries(this.db, limit, dayRange);
  }

  async getSessionTimeline(sessionId: number, limit?: number): Promise<SessionTimelineRow[]> {
    return getSessionTimeline(this.db, sessionId, limit);
  }

  async getSessionWordsByLine(sessionId: number) {
    return getSessionWordsByLine(this.db, sessionId);
  }

  async getCountableWords(scope: WordScope) {
    return getCountableWords(this.db, scope);
  }

  async getQueryHints(): Promise<{
    totalSessions: number;
    activeSessions: number;
    episodesToday: number;
    activeAnimeCount: number;
    totalEpisodesWatched: number;
    totalAnimeCompleted: number;
    totalActiveMin: number;
    totalCards: number;
    activeDays: number;
    totalTokensSeen: number;
    totalLookupCount: number;
    totalLookupHits: number;
    totalYomitanLookupCount: number;
    wordsToday: number;
    newWordsToday: number;
    newWordsThisWeek: number;
  }> {
    return getQueryHints(this.db);
  }

  async getDailyRollups(limit = 60): Promise<ImmersionSessionRollupRow[]> {
    return getDailyRollups(this.db, limit);
  }

  async getMonthlyRollups(limit = 24): Promise<ImmersionSessionRollupRow[]> {
    return getMonthlyRollups(this.db, limit);
  }

  async getTrendsDashboard(
    range: StatsTrendRange = '30d',
    groupBy: StatsTrendGroupBy = 'day',
    fillEmptyBuckets = true,
    title: string | null = null,
  ) {
    return getTrendsDashboard(this.db, range, groupBy, fillEmptyBuckets, title);
  }

  async getVocabularyStats(limit = 100, excludePos?: string[]): Promise<VocabularyStatsRow[]> {
    return getVocabularyStats(this.db, limit, excludePos);
  }

  async getVocabularySummary(knownWords: KnownWordSource | null) {
    const key = JSON.stringify(knownWords);
    const inFlight = this.vocabularySummariesInFlight.get(key);
    if (inFlight) return inFlight;
    const task = this.runVocabularySummaryTask(knownWords);
    this.vocabularySummariesInFlight.set(key, task);
    try {
      return await task;
    } finally {
      if (this.vocabularySummariesInFlight.get(key) === task) {
        this.vocabularySummariesInFlight.delete(key);
      }
    }
  }

  async getVocabularyChartData() {
    return getVocabularyChartData(this.db);
  }

  async getDictionaryWords(isKnown: KnownWordMatcher | null, query: StatsDictionaryWordQuery) {
    return getDictionaryWordPage(this.db, isKnown, query);
  }

  async getVocabularyCoverage(isKnown: KnownWordMatcher) {
    return getVocabularyCoverage(this.db, isKnown);
  }

  async getStatsExcludedWords(): Promise<StatsExcludedWordRow[]> {
    return getStatsExcludedWords(this.db);
  }

  async replaceStatsExcludedWords(words: StatsExcludedWordRow[]): Promise<void> {
    await this.retryTransaction(() => replaceStatsExcludedWords(this.db, words));
  }

  /**
   * Fixes older sessions of a season once its character dictionary is ready. Lines played
   * before then may still be queued, so they are written first. `playingVideoId` is the
   * episode the dictionary was picked for, when known.
   */
  async moveCharacterNames(
    anilistId: number,
    names: readonly CharacterName[],
    playingVideoId: number | null = null,
  ): Promise<number> {
    return this.retryTransaction(() => {
      this.requireWriteQueueDrained('moving character names');
      return immediateTransaction(this.db, () =>
        moveCharacterNames(this.db, anilistId, names, playingVideoId),
      );
    });
  }

  getPlayingVideoId(): number | null {
    // The id is 0 until a new video's first write succeeds.
    return this.sessionState?.videoId || null;
  }

  async cleanupVocabularyStats(): Promise<VocabularyCleanupSummary> {
    return cleanupVocabularyStats(this.db, {
      write: (work) => this.waitForWriter(work),
      resolveLegacyPos: this.resolveLegacyVocabularyPos,
    });
  }

  /**
   * Collapse animation bursts that earlier versions recorded frame by frame. The whole
   * queue is drained first so a burst still waiting to be written is scanned as stored
   * rows rather than surviving the cleanup and landing a moment after it.
   */
  async cleanupDuplicateSubtitleLines(
    options: DuplicateSubtitleLineCleanupOptions = {},
  ): Promise<DuplicateSubtitleLineCleanupSummary> {
    return this.retryTransaction(() => {
      this.requireWriteQueueDrained('cleaning up duplicate subtitle lines');
      return cleanupDuplicateSubtitleLines(this.db, options);
    });
  }

  async rebuildLifetimeSummaries(): Promise<LifetimeRebuildSummary> {
    const repaired = await this.retryTransaction(() => {
      this.requireWriteQueueDrained('rebuilding lifetime summaries');
      // Non-destructive: recomputes from the media ledger (or bootstraps empty
      // lifetime tables), so history older than session retention is never reset.
      return repairLifetimeSummariesFromMedia(this.db);
    });
    // Sessions currently tracked in the applied-sessions ledger, not sessions
    // processed by this call — the repair recomputes summaries instead of
    // re-applying sessions. Retention prunes these rows (FK cascade), so on an
    // old database this reads lower than the history the totals still include.
    const appliedRow = this.db
      .prepare('SELECT COUNT(*) AS count FROM imm_lifetime_applied_sessions')
      .get() as { count: number };
    return { appliedSessions: Number(appliedRow.count), rebuiltAtMs: repaired.repairedAtMs };
  }

  async getKanjiStats(limit = 100): Promise<KanjiStatsRow[]> {
    return getKanjiStats(this.db, limit);
  }

  async getWordOccurrences(
    headword: string,
    word: string,
    reading: string,
    limit = 100,
    offset = 0,
    forms: StatsWordOccurrenceForms = 'exact',
  ): Promise<WordOccurrenceRow[]> {
    return getWordOccurrences(this.db, headword, word, reading, limit, offset, forms);
  }

  async getKanjiOccurrences(kanji: string, limit = 100, offset = 0): Promise<KanjiOccurrenceRow[]> {
    return getKanjiOccurrences(this.db, kanji, limit, offset);
  }

  async searchSubtitleSentences(
    query: string,
    limit = 50,
    options?: SentenceSearchOptions,
  ): Promise<SentenceSearchResultRow[]> {
    return searchSubtitleSentences(this.db, query, limit, options);
  }

  async getSessionEvents(
    sessionId: number,
    limit = 500,
    eventTypes?: number[],
  ): Promise<SessionEventRow[]> {
    return getSessionEvents(this.db, sessionId, limit, eventTypes);
  }

  async getMediaLibrary(): Promise<MediaLibraryRow[]> {
    const rows = getMediaLibrary(this.db);
    this.backfillYoutubeMetadataForLibrary();
    return rows;
  }

  async getMediaDetail(videoId: number): Promise<MediaDetailRow | null> {
    const detail = getMediaDetail(this.db, videoId);
    this.backfillYoutubeMetadataForVideo(videoId);
    return detail;
  }

  async getMediaSessions(videoId: number, limit = 100): Promise<SessionSummaryQueryRow[]> {
    return getMediaSessions(this.db, videoId, limit);
  }

  async getMediaDailyRollups(videoId: number, limit = 90): Promise<ImmersionSessionRollupRow[]> {
    return getMediaDailyRollups(this.db, videoId, limit);
  }

  getLibraryVersion() {
    return catalogVersion(this.db);
  }

  getCachedPoster(url: string): Buffer | null {
    if (this.isDestroyed || this.writeLock.locked) return null;
    const row = this.db
      .prepare(
        `
      SELECT b.cover_blob AS image FROM imm_media_art a
      JOIN imm_cover_art_blobs b ON b.blob_hash = a.cover_blob_hash
      WHERE a.cover_url = ? ORDER BY a.fetched_at_ms DESC LIMIT 1
    `,
      )
      .get(url) as { image: Buffer } | undefined;
    return row?.image ?? null;
  }

  async getCoverArt(videoId: number): Promise<MediaArtRow | null> {
    return getCoverArt(this.db, videoId);
  }

  async getAnimeLibrary(): Promise<AnimeLibraryRow[]> {
    this.scheduleYoutubeRelink();
    return getAnimeLibrary(this.db);
  }

  /** The library as franchise cards; also schedules a background AniList relation refresh. */
  async getAnimeLibraryGroups(): Promise<AnimeLibraryGroup[]> {
    this.scheduleYoutubeRelink();
    const groups = getAnimeLibraryGroups(this.db);
    this.franchiseRelations?.requestRefresh();
    return groups;
  }

  async getAnimeGroupPlacement(animeId: number): Promise<AnimeGroupPlacement | null> {
    return getAnimeGroupPlacement(this.db, animeId);
  }

  async setAnimeGroupOverride(
    animeId: number,
    target: AnimeGroupOverrideTarget,
  ): Promise<AnimeGroupOverrideResult> {
    const result = await this.waitForWriter(() => setAnimeGroupOverride(this.db, animeId, target));
    if (result.ok) this.franchiseRelations?.requestRefresh({ force: true });
    return result;
  }

  async getAnimeMergeRecommendations(): Promise<AnimeMergeRecommendation[]> {
    return getAnimeMergeRecommendations(this.db);
  }

  async dismissAnimeMergeRecommendation(recommendationId: number): Promise<boolean> {
    return this.waitForWriter(() => dismissAnimeMergeRecommendation(this.db, recommendationId));
  }

  async getAnimeDetail(animeId: number): Promise<AnimeDetailRow | null> {
    this.scheduleYoutubeRelink();
    return getAnimeDetail(this.db, animeId);
  }

  async hasAnime(animeId: number): Promise<boolean> {
    return Boolean(this.db.prepare('SELECT 1 FROM imm_anime WHERE anime_id = ?').get(animeId));
  }

  async getAnimeEpisodes(animeId: number): Promise<AnimeEpisodeRow[]> {
    return getAnimeEpisodes(this.db, animeId);
  }

  async getAnimeAnilistEntries(animeId: number): Promise<AnimeAnilistEntryRow[]> {
    return getAnimeAnilistEntries(this.db, animeId);
  }

  async getAnimeCoverArt(animeId: number): Promise<MediaArtRow | null> {
    return getAnimeCoverArt(this.db, animeId);
  }

  async getAnimeWords(animeId: number, limit = 50): Promise<AnimeWordRow[]> {
    return getAnimeWords(this.db, animeId, limit);
  }

  async getEpisodeWords(videoId: number, limit = 50): Promise<AnimeWordRow[]> {
    return getEpisodeWords(this.db, videoId, limit);
  }

  async getEpisodeSessions(videoId: number): Promise<SessionSummaryQueryRow[]> {
    return getEpisodeSessions(this.db, videoId);
  }

  async setVideoWatched(videoId: number, watched: boolean): Promise<void> {
    await this.retryTransaction(() => {
      const video = immediateTransaction(this.db, () => {
        markVideoWatched(this.db, videoId, watched);
        return this.db.prepare('SELECT video_key FROM imm_videos WHERE video_id=?').get(videoId) as
          | { video_key: string }
          | undefined;
      });
      // Supersede only marks queued before this edit committed.
      for (const playback of [...this.finished, this.playback]) {
        if (playback?.watchedAtMs === undefined) continue;
        const id = playback.state.videoId;
        const matches = id
          ? id === videoId
          : video?.video_key ===
            buildVideoKey(
              playback.path,
              isRemoteSource(playback.path) ? SOURCE_TYPE_REMOTE : SOURCE_TYPE_LOCAL,
            );
        if (matches) playback.watchedAtMs = undefined;
      }
    });
  }

  async markActiveVideoWatched(): Promise<boolean> {
    if (!this.sessionState) return false;
    if (!this.playback) return false;
    this.playback.watchedAtMs = nowMs();
    this.sessionState.markedWatched = true;
    this.flushNow();
    return true;
  }

  async deleteSession(sessionId: number): Promise<void> {
    if (this.sessionState?.sessionId === sessionId) {
      this.logger.warn(`Ignoring delete request for active immersion session ${sessionId}`);
      return;
    }
    await this.enqueueDeleteMaintenanceTask(() => ({ kind: 'session', sessionId }));
  }

  async deleteSessions(sessionIds: number[]): Promise<void> {
    await this.enqueueDeleteMaintenanceTask(() => {
      const activeSessionId = this.sessionState?.sessionId;
      const deletableSessionIds =
        activeSessionId === undefined
          ? sessionIds
          : sessionIds.filter((sessionId) => sessionId !== activeSessionId);
      if (deletableSessionIds.length !== sessionIds.length) {
        this.logger.warn(
          `Ignoring bulk delete request for active immersion session ${activeSessionId}`,
        );
      }
      if (deletableSessionIds.length === 0) return null;
      return { kind: 'sessions', sessionIds: deletableSessionIds };
    });
  }

  async deleteVideo(videoId: number): Promise<void> {
    await this.enqueueDeleteMaintenanceTask(() => {
      if (this.sessionState?.videoId === videoId) {
        this.logger.warn(`Ignoring delete request for active immersion video ${videoId}`);
        return null;
      }
      return { kind: 'video', videoId };
    });
  }

  async deleteAnime(animeId: number): Promise<void> {
    await this.enqueueDeleteMaintenanceTask(async () => {
      // Resolve this at dispatch time because another queued delete can leave
      // enough time for playback to switch to an episode of this anime.
      const pendingVideoId = this.sessionState?.videoId;
      if (pendingVideoId !== undefined) {
        await this.pendingAnimeMetadataUpdates.get(pendingVideoId);
      }

      const activeVideoId = this.sessionState?.videoId;
      if (activeVideoId !== undefined) {
        const activeAnime = this.db
          .prepare('SELECT anime_id FROM imm_videos WHERE video_id = ?')
          .get(activeVideoId) as { anime_id: number | null } | null;
        if (activeAnime?.anime_id === animeId) {
          this.logger.warn(`Ignoring delete request for active immersion anime ${animeId}`);
          return null;
        }
      }
      return { kind: 'anime', animeId };
    });
  }

  private async enqueueDeleteMaintenanceTask(
    resolveTask: Parameters<DeleteMaintenanceScheduler['enqueue']>[0],
  ): Promise<void> {
    if (this.isDestroyed) {
      return Promise.reject(new Error('Immersion tracker is shutting down'));
    }
    return this.retryTransaction(() => {
      return this.deleteMaintenanceScheduler.enqueue(async () => {
        const task = await resolveTask();
        // A media change during this batch can leave a locally owned row
        // active until the scheduler unlocks playback. Retry after it drains.
        if (this.finished.length) throw new Error('Stats database is locked');
        return task;
      });
    });
  }

  /**
   * Fold duplicate library entries into one. Sources that hold the currently
   * playing episode are fine: the videos move, nothing is deleted out from
   * under the active session.
   */
  async mergeAnime(targetAnimeId: number, sourceAnimeIds: number[]): Promise<AnimeMergeSummary> {
    const pendingVideoId = this.sessionState?.videoId;
    if (pendingVideoId !== undefined) {
      await this.pendingAnimeMetadataUpdates.get(pendingVideoId);
    }
    // This rebuilds the lifetime summaries, which recompute from the database:
    // queued writes have to land first or the active session is dropped from
    // the merged totals.
    return this.retryTransaction(() => {
      this.requireWriteQueueDrained('merging library entries');
      return mergeAnimeRecords(this.db, targetAnimeId, sourceAnimeIds);
    });
  }

  async moveVideoToAnime(videoId: number, targetAnimeId: number): Promise<VideoMoveSummary> {
    await this.pendingAnimeMetadataUpdates.get(videoId);
    return this.retryTransaction(() => {
      this.requireWriteQueueDrained('moving an episode');
      return moveVideoToAnimeQuery(this.db, videoId, targetAnimeId);
    });
  }

  /**
   * Persist every queued write before a caller recomputes summaries from the
   * database.
   *
   * A single `flushNow()` is not enough: forced telemetry is appended to the
   * back of the queue while `flushNow()` writes at most `batchSize` entries off
   * the front, so a busy session leaves the newest sample unwritten. Stops as
   * soon as a pass makes no progress — a rolled-back batch is pushed back onto
   * the queue, and looping on that would spin forever.
   *
   * Returns false when the queue could not be emptied. Summary-rebuilding
   * callers fail closed in that case.
   */
  private drainWriteQueue(context: string): boolean {
    this.flushTelemetry(true);
    if (this.finished.length) this.flushNow();
    if (this.finished.length) return false;
    while (this.queue.length > 0) {
      const pending = this.queue.length;
      this.flushNow();
      if (this.queue.length >= pending) {
        this.logger.warn(
          `Immersion tracker queue did not drain before ${context}; summaries may lag by ${this.queue.length} writes`,
        );
        return false;
      }
    }
    return true;
  }

  private requireWriteQueueDrained(context: string): void {
    // Avoid queuing a fresh telemetry sample on every retry while a
    // maintenance worker or another process prevents flushing.
    if (this.writeLock.locked || !tryImmediateWrite(this.db))
      throw new Error('Stats database is locked');
    if (!this.drainWriteQueue(context)) {
      if (!tryImmediateWrite(this.db)) throw new Error('Stats database is locked');
      throw new Error(`Immersion tracker queue did not drain before ${context}`);
    }
  }

  private setWriteLock(
    reason: 'flush' | 'delete-maintenance' | 'lexical-rollup-backfill',
    active: boolean,
  ): void {
    if (active && reason !== 'flush') {
      this.compaction.pause();
      this.preserveWriteQueueUntilDrained = true;
    }
    if (active) this.writeLock.reasons.add(reason);
    else this.writeLock.reasons.delete(reason);
    this.writeLock.locked = this.writeLock.reasons.size > 0;
    if (!this.isDestroyed && !this.writeLock.locked && reason !== 'flush') {
      if (this.hasPendingPlayback()) this.scheduleFlush(0);
      else this.preserveWriteQueueUntilDrained = false;
      if (!this.sessionState) this.compaction.schedule();
    }
  }

  private startLexicalRollupBackfill(): void {
    this.requireWriteQueueDrained('lexical rollup backfill');
    this.setWriteLock('lexical-rollup-backfill', true);
    void this.runLexicalRollupBackfillTask()
      .catch((error: unknown) => {
        this.logger.warn(
          'Lexical daily rollup backfill failed; it will retry on next startup',
          error,
        );
      })
      .finally(() => {
        this.setWriteLock('lexical-rollup-backfill', false);
      });
  }

  async reassignAnimeAnilist(
    animeId: number,
    info: {
      anilistId: number;
      format?: string | null;
      titleRomaji?: string | null;
      titleEnglish?: string | null;
      titleNative?: string | null;
      episodesTotal?: number | null;
      description?: string | null;
      coverUrl?: string | null;
    },
  ): Promise<void> {
    const coverBlob = await this.downloadReplacementCover(info.coverUrl, 'anilist');

    await this.retryTransaction(() => this.applyAnilistAssignment(animeId, info, coverBlob));
    this.franchiseRelations?.requestRefresh({ force: true });
  }

  private applyAnilistAssignment(
    animeId: number,
    info: Parameters<ImmersionTrackerService['reassignAnimeAnilist']>[1],
    coverBlob: Buffer | null,
  ): void {
    this.requireWriteQueueDrained('reassigning an AniList entry');
    this.db.exec('BEGIN IMMEDIATE');
    try {
      this.db
        .prepare('UPDATE imm_anime SET tmdb_id = NULL, tmdb_type = NULL WHERE anime_id = ?')
        .run(animeId);
      // The user is acting on this entry, so it is the one that survives when
      // another row already claims the same AniList id.
      const repair = resolveAnimeAnilistConflictInTransaction(this.db, animeId, info.anilistId, {
        survivor: 'target',
        matchConfidence: 'manual',
      });
      if (repair.anilistAssignmentBlocked) {
        this.db.exec('ROLLBACK');
        return;
      }
      this.db
        .prepare(
          `
      UPDATE imm_anime
      SET anilist_id = ?,
          media_kind = 'anime',
          tmdb_id = NULL,
          tmdb_type = NULL,
          title_romaji = COALESCE(?, title_romaji),
          title_english = COALESCE(?, title_english),
          title_native = COALESCE(?, title_native),
          episodes_total = COALESCE(?, episodes_total),
          description = CASE WHEN ? = 1 THEN ? ELSE description END,
          LAST_UPDATE_DATE = ?
      WHERE anime_id = ?
    `,
        )
        .run(
          info.anilistId,
          info.titleRomaji ?? null,
          info.titleEnglish ?? null,
          info.titleNative ?? null,
          info.episodesTotal ?? null,
          info.description !== undefined ? 1 : 0,
          info.description ?? null,
          nowMs(),
          animeId,
        );
      // Empty lifetime tables still need the retained-session bootstrap. Once a
      // media ledger exists, only the redistributed and explicitly edited anime
      // can have changed.
      if (shouldBackfillLifetimeSummaries(this.db)) {
        rebuildLifetimeSummariesInTransaction(this.db);
      } else {
        const affectedAnimeIds = new Set(repair.affectedAnimeIds);
        affectedAnimeIds.add(animeId);
        recomputeLifetimeAnimeFromMedia(this.db, [...affectedAnimeIds]);
        recomputeLifetimeGlobalFromSummaries(this.db);
      }

      if (info.coverUrl) {
        this.applyCoverArtToAnimeVideos(animeId, {
          anilistId: info.anilistId,
          coverUrl: info.coverUrl,
          coverBlob,
          titleRomaji: info.titleRomaji ?? null,
          titleEnglish: info.titleEnglish ?? null,
          episodesTotal: info.episodesTotal ?? null,
        });
      } else {
        clearAnimeCoverArt(this.db, animeId);
      }
      publishStats(this.db, animeId, true, info.format);
      this.db.exec('COMMIT');
    } catch (error) {
      this.db.exec('ROLLBACK');
      throw error;
    }
  }

  /**
   * Link a library entry to a TMDB title chosen in the dashboard. Every other
   * entry pointing at the same title is folded into this one, and its poster
   * replaces the art of every episode.
   */
  async reassignAnimeTmdb(
    animeId: number,
    details: LiveActionTitleInput & { posterUrl: string | null },
  ): Promise<LiveActionLinkResult> {
    const coverBlob = await this.downloadReplacementCover(details.posterUrl, 'tmdb');

    return this.retryTransaction(() => this.applyTmdbAssignment(animeId, details, coverBlob));
  }

  private applyTmdbAssignment(
    animeId: number,
    details: LiveActionTitleInput & { posterUrl: string | null },
    coverBlob: Buffer | null,
  ): LiveActionLinkResult {
    this.requireWriteQueueDrained('linking a TMDB title');
    this.db.exec('BEGIN IMMEDIATE');
    try {
      const result = linkAnimeToTmdbTitleInTransaction(this.db, animeId, details, {
        mode: 'manual',
      });
      if (details.posterUrl) {
        this.applyCoverArtToAnimeVideos(result.animeId, {
          anilistId: null,
          coverUrl: details.posterUrl,
          coverBlob,
          titleRomaji: null,
          titleEnglish: details.titleEnglish,
          episodesTotal: details.episodesTotal,
        });
      } else {
        // The user chose this title deliberately, so art from the previous link
        // must not keep standing in for it.
        clearAnimeCoverArt(this.db, result.animeId);
      }
      publishStats(this.db, result.animeId, true);
      this.db.exec('COMMIT');
      return result;
    } catch (error) {
      this.db.exec('ROLLBACK');
      throw error;
    }
  }

  private async downloadReplacementCover(
    url: string | null | undefined,
    provider: 'anilist' | 'tmdb',
  ): Promise<Buffer | null> {
    if (url == null) return null;
    if (!isProviderCover(url, provider)) throw new Error('Invalid provider cover URL');
    const cached = readPoster(this.db, url) ?? this.getCachedPoster(url);
    if (cached) return cached;
    return fetchCover(url);
  }

  /** Stores the downloaded replacement against every episode of the entry. */
  private applyCoverArtToAnimeVideos(
    animeId: number,
    art: {
      anilistId: number | null;
      coverUrl: string;
      coverBlob: Buffer | null;
      titleRomaji: string | null;
      titleEnglish: string | null;
      episodesTotal: number | null;
    },
  ): void {
    const videos = this.db
      .prepare('SELECT video_id FROM imm_videos WHERE anime_id = ?')
      .all(animeId) as Array<{ video_id: number }>;
    for (const v of videos) {
      upsertCoverArt(this.db, v.video_id, {
        anilistId: art.anilistId,
        coverUrl: art.coverUrl,
        coverBlob: art.coverBlob,
        titleRomaji: art.titleRomaji,
        titleEnglish: art.titleEnglish,
        episodesTotal: art.episodesTotal,
      });
    }
  }

  async getEpisodeCardEvents(videoId: number): Promise<EpisodeCardEventRow[]> {
    return getEpisodeCardEvents(this.db, videoId);
  }

  async getAnimeDailyRollups(animeId: number, limit = 90): Promise<ImmersionSessionRollupRow[]> {
    return getAnimeDailyRollups(this.db, animeId, limit);
  }

  async getStreakCalendar(days = 90): Promise<StreakCalendarRow[]> {
    return getStreakCalendar(this.db, days);
  }

  async getEpisodesPerDay(limit = 90): Promise<EpisodesPerDayRow[]> {
    return getEpisodesPerDay(this.db, limit);
  }

  async getNewAnimePerDay(limit = 90): Promise<NewAnimePerDayRow[]> {
    return getNewAnimePerDay(this.db, limit);
  }

  async getWatchTimePerAnime(limit = 90): Promise<WatchTimePerAnimeRow[]> {
    return getWatchTimePerAnime(this.db, limit);
  }

  async getWordDetail(wordId: number): Promise<WordDetailRow | null> {
    return getWordDetail(this.db, wordId);
  }

  async getWordAnimeAppearances(wordId: number): Promise<WordAnimeAppearanceRow[]> {
    return getWordAnimeAppearances(this.db, wordId);
  }

  async getSimilarWords(wordId: number, limit = 10): Promise<SimilarWordRow[]> {
    return getSimilarWords(this.db, wordId, limit);
  }

  async getKanjiDetail(kanjiId: number): Promise<KanjiDetailRow | null> {
    return getKanjiDetail(this.db, kanjiId);
  }

  async getKanjiAnimeAppearances(kanjiId: number): Promise<KanjiAnimeAppearanceRow[]> {
    return getKanjiAnimeAppearances(this.db, kanjiId);
  }

  async getKanjiWords(kanjiId: number, limit = 20): Promise<KanjiWordRow[]> {
    return getKanjiWords(this.db, kanjiId, limit);
  }

  setCoverArtFetcher(fetcher: CoverArtFetcher | null): void {
    this.coverArtFetcher = fetcher;
  }

  /** Enables franchise grouping refreshes; null disables them (tests, offline runs). */
  setAnilistRelationFetcher(fetcher: AnilistRelationFetcher | null): void {
    this.franchiseRelations?.stop();
    this.franchiseRelations = fetcher
      ? createFranchiseRelationRefresher({
          db: this.db,
          fetcher,
          retryTransaction: (work) => this.retryTransaction(work),
          logger: createLogger('immersion-tracker:franchise-relations'),
        })
      : null;
    this.franchiseRelations?.requestRefresh();
  }

  async ensureAnimeCoverArt(animeId: number): Promise<boolean> {
    const existing = await this.getAnimeCoverArt(animeId);
    if (hasResolvedCover(this.db, existing)) {
      return true;
    }
    const row = this.db
      .prepare(
        'SELECT video_id AS videoId FROM imm_videos WHERE anime_id = ? ORDER BY video_id DESC LIMIT 1',
      )
      .get(animeId) as { videoId: number } | undefined;
    if (!row?.videoId) {
      return false;
    }
    return this.ensureCoverArt(row.videoId);
  }

  async ensureCoverArt(videoId: number): Promise<boolean> {
    const existing = await this.getCoverArt(videoId);
    if (hasResolvedCover(this.db, existing)) {
      return true;
    }

    const row = this.db
      .prepare('SELECT source_url AS sourceUrl FROM imm_videos WHERE video_id = ?')
      .get(videoId) as { sourceUrl: string | null } | null;
    const sourceUrl = row?.sourceUrl?.trim() ?? '';
    const youtubeVideoId = sourceUrl ? extractYouTubeVideoId(sourceUrl) : null;
    if (youtubeVideoId) {
      const youtubePromise = this.ensureYouTubeCoverArt(videoId, sourceUrl, youtubeVideoId);
      return await youtubePromise;
    }

    if (!this.coverArtFetcher) {
      return !!existing?.coverBlob;
    }
    const inFlight = this.pendingCoverFetches.get(videoId);
    if (inFlight) {
      return await inFlight;
    }

    const fetchPromise = (async () => {
      const titleRow = this.db
        .prepare('SELECT canonical_title AS canonicalTitle FROM imm_videos WHERE video_id = ?')
        .get(videoId) as { canonicalTitle: string | null } | undefined;
      const canonicalTitle = titleRow?.canonicalTitle?.trim();
      if (!canonicalTitle) {
        return false;
      }
      const fetched = await this.coverArtFetcher!.fetchIfMissing(
        this.db,
        videoId,
        canonicalTitle,
        (work) => this.waitForWriter(work),
      );
      if (this.isDestroyed) return false;
      if (!fetched) {
        return !!existing?.coverBlob;
      }
      // A fresh AniList link may join this entry to a franchise card.
      this.franchiseRelations?.requestRefresh({ force: true });
      const cover = await this.getCoverArt(videoId);
      return cover?.coverBlob != null;
    })();

    this.pendingCoverFetches.set(videoId, fetchPromise);
    try {
      return await fetchPromise;
    } finally {
      this.pendingCoverFetches.delete(videoId);
    }
  }

  private ensureYouTubeCoverArt(
    videoId: number,
    sourceUrl: string,
    youtubeVideoId: string,
  ): Promise<boolean> {
    const existing = this.pendingCoverFetches.get(videoId);
    if (existing) {
      return existing;
    }
    const promise = this.captureYouTubeCoverArt(videoId, sourceUrl, youtubeVideoId)
      .catch((error) => {
        if (!this.isDestroyed) this.logger.warn('Failed to cache YouTube cover art', error);
        return false;
      })
      .finally(() => this.pendingCoverFetches.delete(videoId));
    this.pendingCoverFetches.set(videoId, promise);
    return promise;
  }

  private async captureYouTubeCoverArt(
    videoId: number,
    sourceUrl: string,
    youtubeVideoId: string,
  ): Promise<boolean> {
    if (this.isDestroyed) return false;
    const existing = await this.getCoverArt(videoId);
    if (existing?.coverBlob) {
      return true;
    }
    if (
      existing?.coverUrl === null &&
      existing?.anilistId === null &&
      existing?.coverBlob === null &&
      nowMs() - existing.fetchedAtMs < YOUTUBE_COVER_RETRY_MS
    ) {
      return false;
    }

    let coverBlob: Buffer | null = null;
    let coverUrl: string | null = null;

    const embedThumbnailUrl = await fetchYouTubeOEmbedThumbnail(sourceUrl);
    if (embedThumbnailUrl) {
      const embedBlob = await downloadImage(embedThumbnailUrl);
      if (embedBlob) {
        coverBlob = embedBlob;
        coverUrl = embedThumbnailUrl;
      }
    }

    if (!coverBlob) {
      for (const candidate of buildYouTubeThumbnailUrls(youtubeVideoId)) {
        const candidateBlob = await downloadImage(candidate);
        if (!candidateBlob) {
          continue;
        }
        coverBlob = candidateBlob;
        coverUrl = candidate;
        break;
      }
    }

    if (!coverBlob) {
      const durationMs = getVideoDurationMs(this.db, videoId);
      const maxSeconds =
        durationMs > 0 ? Math.min(durationMs / 1000, YOUTUBE_SCREENSHOT_MAX_SECONDS) : null;
      const seekSecond = Math.random() * (maxSeconds ?? YOUTUBE_SCREENSHOT_MAX_SECONDS);
      try {
        coverBlob = await this.mediaGenerator.generateScreenshot(sourceUrl, seekSecond, {
          format: 'jpg',
          quality: 90,
          maxWidth: 640,
        });
      } catch (error) {
        this.logger.warn(
          'cover-art: failed to generate YouTube screenshot for videoId=%d: %s',
          videoId,
          (error as Error).message,
        );
      }
    }

    if (coverBlob) coverBlob = await compactCover(coverBlob);
    if (this.isDestroyed) return false;
    return this.waitForWriter(() => {
      const current = getCoverArt(this.db, videoId);
      if (current?.coverBlob) return true;
      if (
        (current?.anilistId != null && (!coverBlob || current.anilistId !== existing?.anilistId)) ||
        (current?.coverUrl && (!coverBlob || current.coverUrl !== existing?.coverUrl))
      )
        return false;
      const eligible = this.db
        .prepare(
          `SELECT 1 FROM imm_videos v LEFT JOIN imm_anime a ON a.anime_id=v.anime_id
         WHERE v.video_id=? AND (? OR (a.anilist_id IS NULL AND a.tmdb_id IS NULL))`,
        )
        .get(videoId, coverBlob ? 1 : 0);
      if (!eligible) return false;
      upsertCoverArt(this.db, videoId, {
        anilistId: current?.anilistId ?? null,
        coverUrl,
        coverBlob,
        titleRomaji: current?.titleRomaji ?? null,
        titleEnglish: current?.titleEnglish ?? null,
        episodesTotal: current?.episodesTotal ?? null,
      });
      return Boolean(coverBlob);
    });
  }

  private captureYoutubeMetadataAsync(videoId: number, sourceUrl: string): void {
    if (this.pendingYoutubeMetadataFetches.has(videoId)) {
      return;
    }

    const pending = (async () => {
      try {
        const metadata = await probeYoutubeVideoMetadata(sourceUrl);
        if (!metadata) {
          return;
        }
        await this.waitForWriter(() => {
          upsertYoutubeVideoMetadata(this.db, videoId, metadata);
          linkYoutubeVideoToAnimeRecord(this.db, videoId, metadata);
          if (metadata.videoTitle?.trim()) {
            updateVideoTitleRecord(this.db, videoId, metadata.videoTitle.trim());
          }
        });
      } catch (error) {
        this.logger.debug(
          'youtube metadata capture skipped for videoId=%d: %s',
          videoId,
          (error as Error).message,
        );
      }
    })();

    this.pendingYoutubeMetadataFetches.set(videoId, pending);
    pending.finally(() => {
      this.pendingYoutubeMetadataFetches.delete(videoId);
    });
  }

  private backfillYoutubeMetadataForLibrary(): void {
    const candidate = this.db
      .prepare(
        `
          SELECT
            v.video_id AS videoId,
            v.source_url AS sourceUrl
          FROM imm_videos v
          JOIN imm_lifetime_media lm ON lm.video_id = v.video_id
          LEFT JOIN imm_youtube_videos yv ON yv.video_id = v.video_id
          WHERE
            v.source_type = ?
            AND v.source_url IS NOT NULL
            AND (
              LOWER(v.source_url) LIKE 'https://www.youtube.com/%'
              OR LOWER(v.source_url) LIKE 'https://youtube.com/%'
              OR LOWER(v.source_url) LIKE 'https://m.youtube.com/%'
              OR LOWER(v.source_url) LIKE 'https://youtu.be/%'
            )
            AND (
              yv.video_id IS NULL
              OR yv.video_title IS NULL
              OR yv.channel_name IS NULL
              OR yv.channel_thumbnail_url IS NULL
            )
            AND (
              yv.fetched_at_ms IS NULL
              OR yv.fetched_at_ms <= ?
            )
          ORDER BY lm.last_watched_ms DESC, v.video_id DESC
          LIMIT 1
        `,
      )
      .get(SOURCE_TYPE_REMOTE, nowMs() - YOUTUBE_METADATA_REFRESH_MS) as {
      videoId: number;
      sourceUrl: string | null;
    } | null;
    if (!candidate?.sourceUrl) {
      return;
    }
    this.captureYoutubeMetadataAsync(candidate.videoId, candidate.sourceUrl);
  }

  private backfillYoutubeMetadataForVideo(videoId: number): void {
    const candidate = this.db
      .prepare(
        `
          SELECT
            v.source_url AS sourceUrl
          FROM imm_videos v
          LEFT JOIN imm_youtube_videos yv ON yv.video_id = v.video_id
          WHERE
            v.video_id = ?
            AND v.source_type = ?
            AND v.source_url IS NOT NULL
            AND (
              LOWER(v.source_url) LIKE 'https://www.youtube.com/%'
              OR LOWER(v.source_url) LIKE 'https://youtube.com/%'
              OR LOWER(v.source_url) LIKE 'https://m.youtube.com/%'
              OR LOWER(v.source_url) LIKE 'https://youtu.be/%'
            )
            AND (
              yv.video_id IS NULL
              OR yv.video_title IS NULL
              OR yv.channel_name IS NULL
              OR yv.channel_thumbnail_url IS NULL
            )
            AND (
              yv.fetched_at_ms IS NULL
              OR yv.fetched_at_ms <= ?
            )
        `,
      )
      .get(videoId, SOURCE_TYPE_REMOTE, nowMs() - YOUTUBE_METADATA_REFRESH_MS) as {
      sourceUrl: string | null;
    } | null;
    if (!candidate?.sourceUrl) {
      return;
    }
    this.captureYoutubeMetadataAsync(videoId, candidate.sourceUrl);
  }

  private youtubeRelinkPending = false;

  private scheduleYoutubeRelink(): void {
    if (this.youtubeRelinkPending) return;
    this.youtubeRelinkPending = true;
    void this.relinkYoutubeAnimeLibrary()
      .catch((error) => {
        if (!this.isDestroyed) this.logger.warn('YouTube library relink failed', error);
      })
      .finally(() => {
        this.youtubeRelinkPending = false;
      });
  }

  private async relinkYoutubeAnimeLibrary(): Promise<void> {
    const candidates = this.db.prepare(
      `
          SELECT
            v.video_id AS videoId,
            yv.youtube_video_id AS youtubeVideoId,
            yv.video_url AS videoUrl,
            yv.video_title AS videoTitle,
            yv.video_thumbnail_url AS videoThumbnailUrl,
            yv.channel_id AS channelId,
            yv.channel_name AS channelName,
            yv.channel_url AS channelUrl,
            yv.channel_thumbnail_url AS channelThumbnailUrl,
            yv.uploader_id AS uploaderId,
            yv.uploader_url AS uploaderUrl,
            yv.description AS description
          FROM imm_videos v
          JOIN imm_youtube_videos yv ON yv.video_id = v.video_id
          LEFT JOIN imm_anime a ON a.anime_id = v.anime_id
          LEFT JOIN imm_lifetime_media lm ON lm.video_id = v.video_id
          WHERE
            v.source_type = ?
            AND v.anime_assignment_locked = 0
            AND v.source_url IS NOT NULL
            AND (
              LOWER(v.source_url) LIKE 'https://www.youtube.com/%'
              OR LOWER(v.source_url) LIKE 'https://youtube.com/%'
              OR LOWER(v.source_url) LIKE 'https://m.youtube.com/%'
              OR LOWER(v.source_url) LIKE 'https://youtu.be/%'
            )
            AND yv.channel_name IS NOT NULL
            AND (
              v.anime_id IS NULL
              OR a.metadata_json IS NULL
              OR a.metadata_json NOT LIKE '%"source":"youtube-channel"%'
              OR a.canonical_title IS NULL
              OR TRIM(a.canonical_title) != TRIM(yv.channel_name)
            )
          ORDER BY lm.last_watched_ms DESC, v.video_id DESC
        `,
    );
    if (!candidates.get(SOURCE_TYPE_REMOTE)) return;
    await this.waitForWriter(() => {
      // Channel metadata and assignment locks can change while waiting.
      const current = candidates.all(SOURCE_TYPE_REMOTE) as Array<{
        videoId: number;
        youtubeVideoId: string | null;
        videoUrl: string | null;
        videoTitle: string | null;
        videoThumbnailUrl: string | null;
        channelId: string | null;
        channelName: string | null;
        channelUrl: string | null;
        channelThumbnailUrl: string | null;
        uploaderId: string | null;
        uploaderUrl: string | null;
        description: string | null;
      }>;

      for (const candidate of current) {
        if (!candidate.youtubeVideoId || !candidate.videoUrl) {
          continue;
        }
        linkYoutubeVideoToAnimeRecord(this.db, candidate.videoId, {
          youtubeVideoId: candidate.youtubeVideoId,
          videoUrl: candidate.videoUrl,
          videoTitle: candidate.videoTitle,
          videoThumbnailUrl: candidate.videoThumbnailUrl,
          channelId: candidate.channelId,
          channelName: candidate.channelName,
          channelUrl: candidate.channelUrl,
          channelThumbnailUrl: candidate.channelThumbnailUrl,
          uploaderId: candidate.uploaderId,
          uploaderUrl: candidate.uploaderUrl,
          description: candidate.description,
        });
      }
    });
  }

  recordJellyfinPlaybackMetadata(metadata: JellyfinPlaybackMetadataInput): void {
    const rawPath = normalizeMediaPath(metadata.mediaPath);
    if (!rawPath) {
      return;
    }
    const normalizedPath = buildJellyfinStatsMediaPath(rawPath, metadata.itemId);
    for (const alias of buildJellyfinMediaPathAliasCandidates(rawPath)) {
      this.mediaPathAliases.set(alias, normalizedPath);
    }

    if (this.isDestroyed) return;
    // Keep only catalog fields. The stream URL can contain credentials.
    const { itemId, displayTitle, itemTitle, seriesTitle, seasonNumber, episodeNumber } = metadata;
    const details = { itemId, displayTitle, itemTitle, seriesTitle, seasonNumber, episodeNumber };
    const playback =
      this.playback?.path === normalizedPath
        ? this.playback
        : this.finished
            .slice()
            .reverse()
            .find((entry) => entry.path === normalizedPath);
    if (playback) {
      playback.jellyfin = details;
      this.flushNow();
      return;
    }
    // Jellyfin usually reports the item before mpv reports the media path.
    // If the writer is busy, hand the update to that playback on arrival.
    this.pendingJellyfin.set(normalizedPath, details);
    void this.retryTransaction(() => {
      if (this.pendingJellyfin.get(normalizedPath) !== details) return;
      immediateTransaction(this.db, () => storeJellyfinMetadata(this.db, details, normalizedPath));
      this.pendingJellyfin.delete(normalizedPath);
    }).catch((error) => this.logger.warn('Deferred Jellyfin metadata update skipped', error));
  }

  private hasJellyfinMetadata(videoId: number): boolean {
    const row = this.db
      .prepare('SELECT parser_source AS parserSource FROM imm_videos WHERE video_id = ?')
      .get(videoId) as { parserSource: string | null } | null;
    return row?.parserSource === 'jellyfin';
  }

  handleMediaChange(mediaPath: string | null, mediaTitle: string | null): void {
    if (this.isDestroyed) return;
    const rawPath = normalizeMediaPath(mediaPath);
    const normalizedPath =
      buildJellyfinMediaPathAliasCandidates(rawPath)
        .map((alias) => this.mediaPathAliases.get(alias))
        .find((alias): alias is string => Boolean(alias)) ?? toMediaIdentityPath(rawPath);
    const normalizedTitle = normalizeText(sanitizeMediaTitle(mediaTitle));
    this.logger.info(
      `handleMediaChange called with path=${normalizedPath || '<empty>'} title=${normalizedTitle || '<empty>'}`,
    );
    if (normalizedPath === this.currentMediaPathOrUrl) {
      if (normalizedTitle && normalizedTitle !== this.currentVideoKey) {
        this.currentVideoKey = normalizedTitle;
        this.updateVideoTitleForActiveSession(normalizedTitle);
        this.captureLateAnimeMetadata(normalizedTitle);
        this.logger.debug('Media title updated for existing session');
      } else {
        this.logger.debug('Media change ignored; path unchanged');
      }
      return;
    }
    this.compaction.pause();
    this.finalizeActiveSession();
    this.currentMediaPathOrUrl = '';
    this.currentVideoKey = '';
    if (!normalizedPath) {
      this.compaction.schedule();
      this.logger.info('Media path cleared; immersion session tracking paused');
      return;
    }

    // Capture events immediately, including when the first transaction has
    // to wait for another process. IDs are assigned only after commit.
    this.currentMediaPathOrUrl = normalizedPath;
    this.currentVideoKey = normalizedTitle;
    const state = createInitialSessionState(0, 0, nowMs());
    this.playback = {
      uuid: randomUUID(),
      path: normalizedPath,
      title: normalizedTitle,
      state,
      jellyfin: this.pendingJellyfin.get(normalizedPath),
    };
    this.pendingJellyfin.delete(normalizedPath);
    this.activateSession(state);
    this.flushNow();
    // A queued delete checks the active video even before the session can be inserted.
    if (!state.sessionId) {
      const key = buildVideoKey(
        normalizedPath,
        isRemoteSource(normalizedPath) ? SOURCE_TYPE_REMOTE : SOURCE_TYPE_LOCAL,
      );
      const video = this.db
        .prepare('SELECT video_id FROM imm_videos WHERE video_key=?')
        .get(key) as { video_id: number } | undefined;
      state.videoId = video?.video_id ?? 0;
    }
  }

  private linkRecoveredVideos(): void {
    const rows = this.db
      .prepare(
        `SELECT r.state_key AS key,v.video_id AS videoId,
      coalesce(v.source_path,v.source_url) AS path,v.canonical_title AS title,v.anime_id AS animeId
      FROM imm_rollup_state r LEFT JOIN imm_videos v ON v.video_key=r.state_value
        AND r.state_key='recovered_video:'||v.video_id WHERE r.state_key GLOB 'recovered_video:*'`,
      )
      .all() as {
      key: string;
      videoId: number | null;
      path: string | null;
      title: string;
      animeId: number | null;
    }[];
    for (const row of rows) {
      if (row.videoId && row.path && !row.animeId) {
        this.captureSessionMetadata(
          { state: { videoId: row.videoId }, path: row.path, title: row.title },
          true,
        );
      }
      const pending = row.videoId
        ? (this.pendingAnimeMetadataUpdates.get(row.videoId) ??
          this.pendingYoutubeMetadataFetches.get(row.videoId))
        : undefined;
      void Promise.resolve(pending)
        .then(() =>
          this.waitForWriter(() => {
            this.db
              .prepare(
                `DELETE FROM imm_rollup_state WHERE state_key=? AND NOT EXISTS
          (SELECT 1 FROM imm_videos WHERE video_id=? AND anime_id IS NULL)`,
              )
              .run(row.key, row.videoId);
          }),
        )
        .catch((error) => {
          if (!this.isDestroyed)
            this.logger.warn('Could not finish recovered video linking', error);
        });
    }
  }

  private captureSessionMetadata(
    {
      path: normalizedPath,
      title: normalizedTitle,
      state: { videoId },
    }: { path: string; title: string; state: { videoId: number } },
    ended = false,
  ): void {
    const sourceType = isRemoteSource(normalizedPath) ? SOURCE_TYPE_REMOTE : SOURCE_TYPE_LOCAL;
    this.logger.info(`Started immersion session for path=${normalizedPath} videoId=${videoId}`);
    const youtubeVideoId =
      sourceType === SOURCE_TYPE_REMOTE ? extractYouTubeVideoId(normalizedPath) : null;
    if (youtubeVideoId) {
      void this.ensureYouTubeCoverArt(videoId, normalizedPath, youtubeVideoId);
      this.captureYoutubeMetadataAsync(videoId, normalizedPath);
    } else if (!this.hasJellyfinMetadata(videoId)) {
      this.captureAnimeMetadataAsync(videoId, normalizedPath, normalizedTitle || null, {
        onlyIfUnlinked: ended,
      });
    }
    if (!youtubeVideoId) {
      this.prefetchCoverArtAsync(videoId);
    }
    this.captureVideoMetadataAsync(videoId, sourceType, normalizedPath);
  }

  handleMediaTitleUpdate(mediaTitle: string | null): void {
    if (!this.sessionState) return;
    const normalizedTitle = normalizeText(sanitizeMediaTitle(mediaTitle));
    if (!normalizedTitle) return;
    this.currentVideoKey = normalizedTitle;
    this.updateVideoTitleForActiveSession(normalizedTitle);
    this.captureLateAnimeMetadata(normalizedTitle);
  }

  recordSubtitleLine(
    text: string,
    startSec: number,
    endSec: number,
    tokens?: MergedToken[] | null,
    secondaryText?: string | null,
  ): void {
    if (!this.sessionState || !text.trim()) return;
    const cleaned = normalizeText(text);
    if (!cleaned) return;

    if (!Number.isFinite(startSec) || !Number.isFinite(endSec) || endSec <= startSec) {
      return;
    }

    const startMs = secToMs(startSec);
    const endMs = secToMs(endSec);
    const subtitleKey = `${startMs}:${cleaned}`;
    if (this.recordedSubtitleKeys.has(subtitleKey)) {
      return;
    }
    this.recordedSubtitleKeys.add(subtitleKey);

    const currentTimeMs = nowMs();
    const nowSec = currentTimeMs / 1000;

    const tokenCount = tokens?.length ?? 0;
    this.sessionState.currentLineIndex += 1;
    this.sessionState.linesSeen += 1;
    this.sessionState.tokensSeen += tokenCount;
    // Line ends only stand in for progress until mpv reports a position. After that, moving
    // lastMediaMs ahead of playback would make the next position look like a backward seek.
    const hasPlaybackPosition = this.sessionState.lastWallClockMs > 0;
    if (
      !hasPlaybackPosition &&
      (this.sessionState.lastMediaMs === null || endMs > this.sessionState.lastMediaMs)
    ) {
      this.sessionState.lastMediaMs = endMs;
    }
    this.sessionState.pendingTelemetry = true;

    const wordOccurrences = new Map<string, CountedWordOccurrence>();
    for (const token of tokens ?? []) {
      if (shouldExcludeTokenFromVocabularyPersistence(token)) {
        continue;
      }
      const headword = normalizeText(token.headword || token.surface);
      const word = normalizeText(token.surface || token.headword);
      const reading = normalizeText(token.reading);
      if (!headword || !word) {
        continue;
      }
      const isName = token.isNameMatch === true || isProperNoun(token.pos2);
      const wordKey = [headword, word, reading, isName].join('\u0000');
      const storedPartOfSpeech = deriveStoredPartOfSpeech({
        partOfSpeech: token.partOfSpeech,
        pos1: token.pos1 ?? '',
      });
      const existing = wordOccurrences.get(wordKey);
      if (existing) {
        existing.occurrenceCount += 1;
        continue;
      }
      wordOccurrences.set(wordKey, {
        headword,
        word,
        reading,
        headwordReading: normalizeText(token.headwordReading),
        isName,
        partOfSpeech: storedPartOfSpeech,
        pos1: token.pos1 ?? '',
        pos2: token.pos2 ?? '',
        pos3: token.pos3 ?? '',
        occurrenceCount: 1,
        frequencyRank: token.frequencyRank ?? null,
      });
    }

    const kanjiCounts = new Map<string, number>();
    for (const char of cleaned) {
      if (!isKanji(char)) {
        continue;
      }
      kanjiCounts.set(char, (kanjiCounts.get(char) ?? 0) + 1);
    }

    this.recordWrite({
      kind: 'subtitleLine',
      sessionId: this.sessionState.sessionId,
      videoId: this.sessionState.videoId,
      lineIndex: this.sessionState.currentLineIndex,
      segmentStartMs: startMs,
      segmentEndMs: endMs,
      text: cleaned,
      secondaryText: secondaryText ?? null,
      wordOccurrences: Array.from(wordOccurrences.values()),
      kanjiOccurrences: Array.from(kanjiCounts.entries()).map(([kanji, occurrenceCount]) => ({
        kanji,
        occurrenceCount,
      })),
      firstSeen: nowSec,
      lastSeen: nowSec,
    });

    this.recordWrite({
      kind: 'event',
      sessionId: this.sessionState.sessionId,
      sampleMs: currentTimeMs,
      lineIndex: this.sessionState.currentLineIndex,
      segmentStartMs: secToMs(startSec),
      segmentEndMs: secToMs(endSec),
      tokensDelta: tokenCount,
      cardsDelta: 0,
      eventType: EVENT_SUBTITLE_LINE,
      payloadJson: sanitizePayload(
        {
          event: 'subtitle-line',
          tokens: tokenCount,
        },
        this.maxPayloadBytes,
      ),
    });
  }

  recordMediaDuration(durationSec: number): void {
    if (!this.sessionState || !Number.isFinite(durationSec) || durationSec <= 0) return;
    const durationMs = Math.round(durationSec * 1000);
    const current =
      this.playback?.durationMs ?? getVideoDurationMs(this.db, this.sessionState.videoId);
    if (this.playback && (current === 0 || Math.abs(current - durationMs) > 1000)) {
      this.playback.durationMs = durationMs;
      this.flushNow();
    }
  }

  recordPlaybackPosition(mediaTimeSec: number | null): void {
    if (!this.sessionState || mediaTimeSec === null || !Number.isFinite(mediaTimeSec)) {
      return;
    }
    const currentTimeMs = nowMs();
    const mediaMs = Math.round(mediaTimeSec * 1000);
    if (this.sessionState.lastWallClockMs <= 0) {
      this.sessionState.lastWallClockMs = currentTimeMs;
      this.sessionState.lastMediaMs = mediaMs;
      return;
    }

    const wallDeltaMs = currentTimeMs - this.sessionState.lastWallClockMs;
    if (wallDeltaMs > 0 && wallDeltaMs < 60_000) {
      this.sessionState.totalWatchedMs += wallDeltaMs;
      if (!this.sessionState.isPaused) {
        this.sessionState.activeWatchedMs += wallDeltaMs;
      }
    }

    if (this.sessionState.lastMediaMs !== null) {
      const mediaDeltaMs = mediaMs - this.sessionState.lastMediaMs;
      if (Math.abs(mediaDeltaMs) >= 1_000) {
        if (mediaDeltaMs > 0) {
          this.sessionState.seekForwardCount += 1;
          this.sessionState.pendingTelemetry = true;
          this.recordWrite({
            kind: 'event',
            sessionId: this.sessionState.sessionId,
            sampleMs: currentTimeMs,
            eventType: EVENT_SEEK_FORWARD,
            tokensDelta: 0,
            cardsDelta: 0,
            segmentStartMs: this.sessionState.lastMediaMs,
            segmentEndMs: mediaMs,
            payloadJson: sanitizePayload(
              {
                fromMs: this.sessionState.lastMediaMs,
                toMs: mediaMs,
              },
              this.maxPayloadBytes,
            ),
          });
        } else if (mediaDeltaMs < 0) {
          this.sessionState.seekBackwardCount += 1;
          this.sessionState.pendingTelemetry = true;
          this.recordWrite({
            kind: 'event',
            sessionId: this.sessionState.sessionId,
            sampleMs: currentTimeMs,
            eventType: EVENT_SEEK_BACKWARD,
            tokensDelta: 0,
            cardsDelta: 0,
            segmentStartMs: this.sessionState.lastMediaMs,
            segmentEndMs: mediaMs,
            payloadJson: sanitizePayload(
              {
                fromMs: this.sessionState.lastMediaMs,
                toMs: mediaMs,
              },
              this.maxPayloadBytes,
            ),
          });
        }
      }
    }

    this.sessionState.lastWallClockMs = currentTimeMs;
    this.sessionState.lastMediaMs = mediaMs;
    this.sessionState.pendingTelemetry = true;

    if (!this.sessionState.markedWatched) {
      const durationMs =
        this.playback?.durationMs ?? getVideoDurationMs(this.db, this.sessionState.videoId);
      if (durationMs > 0 && mediaMs >= durationMs * DEFAULT_MIN_WATCH_RATIO) {
        this.sessionState.markedWatched = true;
        if (this.playback) this.playback.watchedAtMs = currentTimeMs;
        this.flushNow();
      }
    }
  }

  recordPauseState(isPaused: boolean): void {
    if (!this.sessionState) return;
    if (this.sessionState.isPaused === isPaused) return;

    const currentTimeMs = nowMs();
    this.sessionState.isPaused = isPaused;
    if (isPaused) {
      this.sessionState.lastPauseStartMs = currentTimeMs;
      this.sessionState.pauseCount += 1;
      this.recordWrite({
        kind: 'event',
        sessionId: this.sessionState.sessionId,
        sampleMs: currentTimeMs,
        eventType: EVENT_PAUSE_START,
        cardsDelta: 0,
        tokensDelta: 0,
        payloadJson: sanitizePayload({ paused: true }, this.maxPayloadBytes),
      });
    } else {
      if (this.sessionState.lastPauseStartMs) {
        const pauseMs = Math.max(0, currentTimeMs - this.sessionState.lastPauseStartMs);
        this.sessionState.pauseMs += pauseMs;
        this.sessionState.lastPauseStartMs = null;
      }
      this.recordWrite({
        kind: 'event',
        sessionId: this.sessionState.sessionId,
        sampleMs: currentTimeMs,
        eventType: EVENT_PAUSE_END,
        cardsDelta: 0,
        tokensDelta: 0,
        payloadJson: sanitizePayload({ paused: false }, this.maxPayloadBytes),
      });
    }

    this.sessionState.pendingTelemetry = true;
  }

  recordLookup(hit: boolean): void {
    if (!this.sessionState) return;
    this.sessionState.lookupCount += 1;
    if (hit) {
      this.sessionState.lookupHits += 1;
    }
    this.sessionState.pendingTelemetry = true;
    // Coalesce tokenizer probes into telemetry, including lookup-only batches.
    this.scheduleFlush();
  }

  recordYomitanLookup(): void {
    if (!this.sessionState) return;
    this.sessionState.yomitanLookupCount += 1;
    this.sessionState.pendingTelemetry = true;
    this.recordWrite({
      kind: 'event',
      sessionId: this.sessionState.sessionId,
      sampleMs: nowMs(),
      eventType: EVENT_YOMITAN_LOOKUP,
      cardsDelta: 0,
      tokensDelta: 0,
      payloadJson: null,
    });
  }

  recordCardsMined(count = 1, noteIds?: number[]): void {
    if (!this.sessionState) return;
    this.sessionState.cardsMined += count;
    this.sessionState.pendingTelemetry = true;
    this.recordWrite({
      kind: 'event',
      sessionId: this.sessionState.sessionId,
      sampleMs: nowMs(),
      eventType: EVENT_CARD_MINED,
      tokensDelta: 0,
      cardsDelta: count,
      payloadJson: sanitizePayload(
        { cardsMined: count, ...(noteIds?.length ? { noteIds } : {}) },
        this.maxPayloadBytes,
      ),
    });
  }

  recordMediaBufferEvent(): void {
    if (!this.sessionState) return;
    this.sessionState.mediaBufferEvents += 1;
    this.sessionState.pendingTelemetry = true;
    this.recordWrite({
      kind: 'event',
      sessionId: this.sessionState.sessionId,
      sampleMs: nowMs(),
      eventType: EVENT_MEDIA_BUFFER,
      cardsDelta: 0,
      tokensDelta: 0,
      payloadJson: sanitizePayload(
        {
          buffer: true,
        },
        this.maxPayloadBytes,
      ),
    });
  }

  private recordWrite(write: QueuedWrite): void {
    if (this.isDestroyed) return;
    // While another writer owns the database, keep events until we can drain the backlog.
    const { dropped } =
      this.preserveWriteQueueUntilDrained || !this.sessionState?.sessionId
        ? (this.queue.push(write), { dropped: 0 })
        : enqueueWrite(this.queue, write, this.queueCap);
    if (dropped > 0) {
      this.droppedWriteCount += dropped;
      this.logger.warn(`Immersion tracker queue overflow; dropped ${dropped} oldest writes`);
    }
    if (write.kind === 'event' || this.queue.length >= this.batchSize) {
      this.scheduleFlush(0);
    }
  }

  private flushTelemetry(force = false): void {
    if (!this.sessionState || (!force && !this.sessionState.pendingTelemetry)) {
      return;
    }
    this.recordWrite({
      kind: 'telemetry',
      sessionId: this.sessionState.sessionId,
      sampleMs: nowMs(),
      lastMediaMs: this.sessionState.lastMediaMs,
      totalWatchedMs: this.sessionState.totalWatchedMs,
      activeWatchedMs: this.sessionState.activeWatchedMs,
      linesSeen: this.sessionState.linesSeen,
      tokensSeen: this.sessionState.tokensSeen,
      cardsMined: this.sessionState.cardsMined,
      lookupCount: this.sessionState.lookupCount,
      lookupHits: this.sessionState.lookupHits,
      yomitanLookupCount: this.sessionState.yomitanLookupCount,
      pauseCount: this.sessionState.pauseCount,
      pauseMs: this.sessionState.pauseMs,
      seekForwardCount: this.sessionState.seekForwardCount,
      seekBackwardCount: this.sessionState.seekBackwardCount,
      mediaBufferEvents: this.sessionState.mediaBufferEvents,
    });
    this.sessionState.pendingTelemetry = false;
  }

  private scheduleFlush(delayMs = this.flushIntervalMs): void {
    if (this.flushScheduled || this.writeLock.locked) return;
    this.flushScheduled = true;
    this.flushTimer = setTimeout(() => {
      this.flushScheduled = false;
      this.flushNow();
    }, delayMs);
  }

  private hasPendingPlayback(): boolean {
    const playback = this.playback;
    return Boolean(
      this.finished.length ||
      this.queue.length ||
      this.sessionState?.pendingTelemetry ||
      (playback &&
        (!playback.state.sessionId ||
          playback.jellyfin ||
          playback.rename ||
          playback.watchedAtMs !== undefined ||
          playback.durationMs !== undefined)),
    );
  }

  private flushNow(): void {
    if (this.writeLock.locked || this.isDestroyed) return;
    if (this.flushTimer) clearTimeout(this.flushTimer);
    this.flushScheduled = true;
    let retryMs = 100;
    let flushed = false;
    this.flushTelemetry();
    let started: Playback | undefined;
    this.setWriteLock('flush', true);
    try {
      while (this.finished.length) {
        const session = this.finished[0]!;
        const deferredStart = !session.state.sessionId;
        if (!this.writer.tryWrite(session, session.writes, session.endedAt)) return;
        this.finished.shift();
        if (deferredStart) this.captureSessionMetadata(session, true);
      }
      const playback = this.playback;
      const starting = playback && !playback.state.sessionId;
      if (!this.hasPendingPlayback()) return;
      const batch = this.queue.slice(0, this.batchSize);
      if (!this.writer.tryWrite(playback, batch)) return;
      this.queue.splice(0, batch.length);
      flushed = true;
      if (starting) started = playback;
    } catch (error) {
      retryMs = 5000;
      this.logger.warn('Immersion tracker flush failed, retrying later', error);
    } finally {
      this.setWriteLock('flush', false);
      this.flushScheduled = false;
      if (this.hasPendingPlayback()) {
        if (!flushed) this.preserveWriteQueueUntilDrained = true;
        this.scheduleFlush(retryMs);
      } else {
        this.preserveWriteQueueUntilDrained = false;
      }
    }
    if (started) this.captureSessionMetadata(started);
  }

  private scheduleMaintenance(): void {
    this.maintenanceTimer = setInterval(() => {
      this.runMaintenance();
    }, this.maintenanceIntervalMs);
    this.runMaintenance(true);
  }

  private runMaintenance(startup = false): void {
    if (this.isDestroyed || this.writeLock.locked) return;
    try {
      this.flushTelemetry(true);
      this.flushNow();
      const maintenanceNowMs = nowMs();
      if (startup) discardYoutubeProbeCache(this.db);
      this.runRollupMaintenance(false);
      immediateTransaction(this.db, () => {
        if (
          (Number.isFinite(this.eventsRetentionMs) ||
            Number.isFinite(this.telemetryRetentionMs) ||
            Number.isFinite(this.sessionsRetentionMs)) &&
          // Let the idle migration batch old checks before retention can delete them
          // in a single startup transaction (including via session cascades).
          !hasLegacyLookupEvents(this.db)
        ) {
          pruneRawRetention(this.db, maintenanceNowMs, {
            eventsRetentionMs: this.eventsRetentionMs,
            telemetryRetentionMs: this.telemetryRetentionMs,
            sessionsRetentionMs: this.sessionsRetentionMs,
            eventsRetentionDays: this.eventsRetentionDays ?? undefined,
            telemetryRetentionDays: this.telemetryRetentionDays ?? undefined,
            sessionsRetentionDays: this.sessionsRetentionDays ?? undefined,
          });
        }
        if (
          Number.isFinite(this.dailyRollupRetentionMs) ||
          Number.isFinite(this.monthlyRollupRetentionMs)
        ) {
          pruneRollupRetention(this.db, maintenanceNowMs, {
            dailyRollupRetentionMs: this.dailyRollupRetentionMs,
            monthlyRollupRetentionMs: this.monthlyRollupRetentionMs,
          });
        }

        runOptimizeMaintenance(this.db);
      });
    } catch (error) {
      this.logger.warn(
        'Immersion tracker maintenance failed, will retry later',
        (error as Error).message,
      );
    } finally {
      if (!this.sessionState) this.compaction.schedule();
    }
  }

  private runRollupMaintenance(forceRebuild = false): void {
    if (!forceRebuild && this.dbPath !== ':memory:' && rollupZoneChanged(this.db)) {
      this.compaction.schedule(0);
      return;
    }
    runRollupMaintenance(this.db, forceRebuild);
  }

  private activateSession(state: SessionState): void {
    const { sessionId } = state;
    this.sessionState = state;
    this.recordedSubtitleKeys.clear();
    this.recordWrite({
      kind: 'telemetry',
      sessionId,
      sampleMs: state.startedAtMs,
      totalWatchedMs: 0,
      activeWatchedMs: 0,
      linesSeen: 0,
      tokensSeen: 0,
      cardsMined: 0,
      lookupCount: 0,
      lookupHits: 0,
      yomitanLookupCount: 0,
      pauseCount: 0,
      pauseMs: 0,
      seekForwardCount: 0,
      seekBackwardCount: 0,
      mediaBufferEvents: 0,
    });
    this.scheduleFlush(0);
  }

  private finalizeActiveSession(): void {
    if (!this.sessionState) return;
    const endedAt = nowMs();
    if (this.sessionState.lastPauseStartMs) {
      this.sessionState.pauseMs += Math.max(0, endedAt - this.sessionState.lastPauseStartMs);
      this.sessionState.lastPauseStartMs = null;
    }
    const finalWallNow = endedAt;
    if (this.sessionState.lastWallClockMs > 0) {
      const wallDelta = finalWallNow - this.sessionState.lastWallClockMs;
      if (wallDelta > 0 && wallDelta < 60_000) {
        this.sessionState.totalWatchedMs += wallDelta;
        if (!this.sessionState.isPaused) {
          this.sessionState.activeWatchedMs += wallDelta;
        }
      }
    }
    if (this.playback) {
      this.preserveWriteQueueUntilDrained = true;
      this.flushTelemetry(true);
      this.finished.push({ ...this.playback, endedAt, writes: this.queue.splice(0) });
    }
    this.playback = undefined;
    this.sessionState = null;
    this.flushNow();
  }

  private captureVideoMetadataAsync(videoId: number, sourceType: number, mediaPath: string): void {
    if (sourceType !== SOURCE_TYPE_LOCAL) return;
    void (async () => {
      try {
        const metadata = await getLocalVideoMetadata(mediaPath);
        if (this.isDestroyed) return;
        await this.waitForWriter(() => updateVideoMetadataRecord(this.db, videoId, metadata));
      } catch (error) {
        this.logger.warn('Unable to capture local video metadata', (error as Error).message);
      }
    })();
  }

  // URL streams (yt-dlp) report their path before media-title, so the parse at
  // session start can have nothing to read and leave the video out of the library.
  private captureLateAnimeMetadata(mediaTitle: string): void {
    const videoId = this.sessionState?.videoId;
    const mediaPath = this.currentMediaPathOrUrl;
    if (!videoId || !mediaPath || !isRemoteSource(mediaPath)) return;
    if (extractYouTubeVideoId(mediaPath) || this.hasJellyfinMetadata(videoId)) return;
    this.captureAnimeMetadataAsync(videoId, mediaPath, mediaTitle, { onlyIfUnlinked: true });
    this.prefetchCoverArtAsync(videoId);
  }

  private captureAnimeMetadataAsync(
    videoId: number,
    mediaPath: string | null,
    mediaTitle: string | null,
    options: { onlyIfUnlinked?: boolean } = {},
  ): void {
    // Chain behind an in-flight parse so the map always holds the latest one.
    const previousUpdate = this.pendingAnimeMetadataUpdates.get(videoId);
    const isLinked = (): boolean => {
      const row = this.db
        .prepare('SELECT anime_id AS animeId FROM imm_videos WHERE video_id = ?')
        .get(videoId) as { animeId: number | null } | null;
      return row?.animeId != null;
    };
    const updatePromise = (async () => {
      await previousUpdate;
      if (this.isDestroyed) return;
      if (options.onlyIfUnlinked && isLinked()) return;
      const indexed =
        mediaPath && !isRemoteSource(mediaPath) ? findLibraryFile(this.db, mediaPath) : null;
      const parsed =
        indexed && mediaPath
          ? {
              parsedTitle: indexed.title,
              parsedBasename: path.basename(mediaPath),
              parsedSeason: indexed.season,
              parsedEpisode: indexed.episode,
              parserSource: 'fallback' as const,
              parserConfidence: 1,
              parseMetadataJson: null,
            }
          : await guessAnimeVideoMetadata(mediaPath, mediaTitle);
      if (this.isDestroyed || !parsed?.parsedTitle.trim()) {
        return;
      }
      await this.waitForWriter(() => {
        // A link made while the parse ran (a Jellyfin playback of the same item) wins.
        if (this.hasJellyfinMetadata(videoId) || (options.onlyIfUnlinked && isLinked())) return;

        const animeId =
          getManualAnimeAssignment(this.db, videoId) ??
          (mediaPath && !isRemoteSource(mediaPath)
            ? findManualDirectoryAnimeAssignment(
                this.db,
                videoId,
                mediaPath,
                parsed.parsedTitle,
                parsed.parsedSeason,
              )
            : null) ??
          (indexed ? existingLibraryAnime(this.db, indexed.key, indexed.season) : null) ??
          getOrCreateAnimeRecord(this.db, {
            parsedTitle: parsed.parsedTitle,
            canonicalTitle: parsed.parsedTitle,
            seasonScope: parsed.parsedSeason,
            anilistId: null,
            titleRomaji: null,
            titleEnglish: null,
            titleNative: null,
            metadataJson: parsed.parseMetadataJson,
          });
        linkVideoToAnimeRecord(this.db, videoId, {
          animeId,
          parsedBasename: parsed.parsedBasename,
          parsedTitle: parsed.parsedTitle,
          parsedSeason: parsed.parsedSeason,
          parsedEpisode: parsed.parsedEpisode,
          parserSource: parsed.parserSource,
          parserConfidence: parsed.parserConfidence,
          parseMetadataJson: parsed.parseMetadataJson,
        });
        bindWatched(this.db, animeId);
      });
    })().catch((error: unknown) => {
      if (this.isDestroyed) return;
      this.logger.warn('Unable to capture anime metadata', (error as Error).message);
    });

    this.pendingAnimeMetadataUpdates.set(videoId, updatePromise);
    void updatePromise.finally(() => {
      if (this.pendingAnimeMetadataUpdates.get(videoId) === updatePromise) {
        this.pendingAnimeMetadataUpdates.delete(videoId);
      }
    });
  }

  // Fetch cover art eagerly at session start (after anime metadata parsing
  // settles) so new series show art on the stats timeline without requiring a
  // visit to the series detail page first.
  private prefetchCoverArtAsync(videoId: number): void {
    const pendingMetadata = this.pendingAnimeMetadataUpdates.get(videoId);
    void (async () => {
      try {
        await pendingMetadata;
        if (this.isDestroyed) {
          return;
        }
        await this.ensureCoverArt(videoId);
      } catch (error) {
        this.logger.warn('Unable to prefetch cover art', (error as Error).message);
      }
    })();
  }

  private updateVideoTitleForActiveSession(canonicalTitle: string): void {
    if (!this.sessionState) return;
    // Jellyfin's title is authoritative. mpv's media-title can still name the previous playlist
    // entry while it switches files, so it must not overwrite a Jellyfin video's title.
    if (this.playback?.jellyfin || this.hasJellyfinMetadata(this.sessionState.videoId)) return;
    if (!this.playback) return;
    this.playback.title = canonicalTitle;
    this.playback.rename = true;
    this.flushNow();
  }
}
