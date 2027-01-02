import type { MediaKind, TmdbMediaType } from '../../../shared/media-kind';

// 26: live-action entries (TMDB link) and YouTube channels share the media_kind column.
// 27: AniList relation cache and imm_anime.group_override for franchise grouping.
// 28: shared Home and Stats catalog, season links, episode titles, poster references and synced dismissals.
// 29: sync the time of the last watched or unwatched decision for Home playback.
// 30: automatic known-word checks are counters only. Retire legacy events off-thread.
// 31: words store their dictionary-form reading, and a character name is a separate row from
//     the ordinary word it is spelled like.
export const SCHEMA_VERSION = 31;
export const DEFAULT_QUEUE_CAP = 1_000;
export const DEFAULT_BATCH_SIZE = 25;
export const DEFAULT_FLUSH_INTERVAL_MS = 500;
export const DEFAULT_MAINTENANCE_INTERVAL_MS = 24 * 60 * 60 * 1000;
const ONE_WEEK_MS = 7 * 24 * 60 * 60 * 1000;
export const DEFAULT_EVENTS_RETENTION_MS = ONE_WEEK_MS;
export const DEFAULT_VACUUM_INTERVAL_MS = ONE_WEEK_MS;
export const DEFAULT_TELEMETRY_RETENTION_MS = 30 * 24 * 60 * 60 * 1000;
export const DEFAULT_SESSIONS_RETENTION_MS = 30 * 24 * 60 * 60 * 1000;
export const DEFAULT_DAILY_ROLLUP_RETENTION_MS = 365 * 24 * 60 * 60 * 1000;
export const DEFAULT_MONTHLY_ROLLUP_RETENTION_MS = 5 * 365 * 24 * 60 * 60 * 1000;
export const DEFAULT_MAX_PAYLOAD_BYTES = 256;

export const SOURCE_TYPE_LOCAL = 1;
export const SOURCE_TYPE_REMOTE = 2;

export const SESSION_STATUS_ACTIVE = 1;
export const SESSION_STATUS_ENDED = 2;

export const EVENT_SUBTITLE_LINE = 1;
export const EVENT_MEDIA_BUFFER = 2;
export const EVENT_LOOKUP = 3;
export const EVENT_CARD_MINED = 4;
export const EVENT_SEEK_FORWARD = 5;
export const EVENT_SEEK_BACKWARD = 6;
export const EVENT_PAUSE_START = 7;
export const EVENT_PAUSE_END = 8;
export const EVENT_YOMITAN_LOOKUP = 9;

export interface ImmersionTrackerOptions {
  dbPath: string;
  legacyHomePath?: string;
  policy?: ImmersionTrackerPolicy;
  resolveLegacyVocabularyPos?: (
    row: LegacyVocabularyPosRow,
  ) => Promise<LegacyVocabularyPosResolution | null>;
}

export interface ImmersionTrackerPolicy {
  queueCap?: number;
  batchSize?: number;
  flushIntervalMs?: number;
  maintenanceIntervalMs?: number;
  payloadCapBytes?: number;
  retention?: {
    eventsDays?: number;
    telemetryDays?: number;
    sessionsDays?: number;
    dailyRollupsDays?: number;
    monthlyRollupsDays?: number;
    vacuumIntervalDays?: number;
  };
}

export interface JellyfinLinkRepairSummary {
  scanned: number;
  repaired: number;
}

export interface TelemetryAccumulator {
  totalWatchedMs: number;
  activeWatchedMs: number;
  linesSeen: number;
  tokensSeen: number;
  cardsMined: number;
  lookupCount: number;
  lookupHits: number;
  yomitanLookupCount: number;
  pauseCount: number;
  pauseMs: number;
  seekForwardCount: number;
  seekBackwardCount: number;
  mediaBufferEvents: number;
}

export interface SessionState extends TelemetryAccumulator {
  sessionId: number;
  videoId: number;
  startedAtMs: number;
  currentLineIndex: number;
  lastWallClockMs: number;
  lastMediaMs: number | null;
  lastPauseStartMs: number | null;
  isPaused: boolean;
  pendingTelemetry: boolean;
  markedWatched: boolean;
}

interface QueuedTelemetryWrite {
  kind: 'telemetry';
  sessionId: number;
  sampleMs?: number;
  lastMediaMs?: number | null;
  totalWatchedMs?: number;
  activeWatchedMs?: number;
  linesSeen?: number;
  tokensSeen?: number;
  cardsMined?: number;
  lookupCount?: number;
  lookupHits?: number;
  yomitanLookupCount?: number;
  pauseCount?: number;
  pauseMs?: number;
  seekForwardCount?: number;
  seekBackwardCount?: number;
  mediaBufferEvents?: number;
  eventType?: number;
  lineIndex?: number | null;
  segmentStartMs?: number | null;
  segmentEndMs?: number | null;
  tokensDelta?: number;
  cardsDelta?: number;
  payloadJson?: string | null;
}

interface QueuedEventWrite {
  kind: 'event';
  sessionId: number;
  sampleMs?: number;
  eventType?: number;
  lineIndex?: number | null;
  segmentStartMs?: number | null;
  segmentEndMs?: number | null;
  tokensDelta?: number;
  cardsDelta?: number;
  payloadJson?: string | null;
}

interface QueuedWordWrite {
  kind: 'word';
  headword: string;
  word: string;
  reading: string;
  headwordReading: string;
  /** Matched the character dictionary. */
  isName: boolean;
  partOfSpeech: string;
  pos1: string;
  pos2: string;
  pos3: string;
  firstSeen: number;
  lastSeen: number;
  frequencyRank: number | null;
}

interface QueuedKanjiWrite {
  kind: 'kanji';
  kanji: string;
  firstSeen: number;
  lastSeen: number;
}

export interface CountedWordOccurrence {
  headword: string;
  word: string;
  reading: string;
  headwordReading: string;
  /** Matched the character dictionary. */
  isName: boolean;
  partOfSpeech: string;
  pos1: string;
  pos2: string;
  pos3: string;
  occurrenceCount: number;
  frequencyRank: number | null;
}

export interface CountedKanjiOccurrence {
  kanji: string;
  occurrenceCount: number;
}

interface QueuedSubtitleLineWrite {
  kind: 'subtitleLine';
  sessionId: number;
  videoId: number;
  lineIndex: number;
  segmentStartMs: number | null;
  segmentEndMs: number | null;
  text: string;
  secondaryText?: string | null;
  wordOccurrences: CountedWordOccurrence[];
  kanjiOccurrences: CountedKanjiOccurrence[];
  firstSeen: number;
  lastSeen: number;
}

export type QueuedWrite =
  | QueuedTelemetryWrite
  | QueuedEventWrite
  | QueuedWordWrite
  | QueuedKanjiWrite
  | QueuedSubtitleLineWrite;

export interface VideoMetadata {
  sourceType: number;
  canonicalTitle: string;
  durationMs: number;
  fileSizeBytes: number | null;
  codecId: number | null;
  containerId: number | null;
  widthPx: number | null;
  heightPx: number | null;
  fpsX100: number | null;
  bitrateKbps: number | null;
  audioCodecId: number | null;
  hashSha256: string | null;
  screenshotPath: string | null;
  metadataJson: string | null;
}

export interface ParsedAnimeVideoMetadata {
  animeId: number | null;
  parsedBasename: string | null;
  parsedTitle: string | null;
  parsedSeason: number | null;
  parsedEpisode: number | null;
  parserSource: string | null;
  parserConfidence: number | null;
  parseMetadataJson: string | null;
}

export interface ParsedAnimeVideoGuess {
  parsedBasename: string | null;
  parsedTitle: string;
  parsedSeason: number | null;
  parsedEpisode: number | null;
  parserSource: 'guessit' | 'fallback';
  parserConfidence: number;
  parseMetadataJson: string;
}

export interface SessionSummaryQueryRow {
  sessionId: number;
  videoId: number | null;
  canonicalTitle: string | null;
  animeId: number | null;
  animeTitle: string | null;
  startedAtMs: number;
  endedAtMs: number | null;
  totalWatchedMs: number;
  activeWatchedMs: number;
  linesSeen: number;
  tokensSeen: number;
  wordsSeen: number;
  cardsMined: number;
  lookupCount: number;
  lookupHits: number;
  yomitanLookupCount: number;
  knownWordsSeen?: number;
  knownWordRate?: number | null;
}

export interface LifetimeGlobalRow {
  totalSessions: number;
  totalActiveMs: number;
  totalCards: number;
  activeDays: number;
  episodesStarted: number;
  episodesCompleted: number;
  animeCompleted: number;
  lastRebuiltMs: number | null;
}

export interface LifetimeAnimeRow {
  animeId: number;
  totalSessions: number;
  totalActiveMs: number;
  totalCards: number;
  totalLinesSeen: number;
  totalTokensSeen: number;
  episodesStarted: number;
  episodesCompleted: number;
  firstWatchedMs: number | null;
  lastWatchedMs: number | null;
}

export interface LifetimeMediaRow {
  videoId: number;
  totalSessions: number;
  totalActiveMs: number;
  totalCards: number;
  totalLinesSeen: number;
  totalTokensSeen: number;
  completed: number;
  firstWatchedMs: number | null;
  lastWatchedMs: number | null;
}

export interface AppliedSessionRow {
  sessionId: number;
  appliedAtMs: number;
}

export interface LifetimeRebuildSummary {
  appliedSessions: number;
  rebuiltAtMs: number;
}

export interface VocabularyStatsRow {
  wordId: number;
  headword: string;
  word: string;
  reading: string;
  partOfSpeech: string | null;
  pos1: string | null;
  pos2: string | null;
  pos3: string | null;
  frequency: number;
  frequencyRank: number | null;
  animeCount: number;
  firstSeen: number;
  lastSeen: number;
}

export interface VocabularyStatsSummary {
  uniqueWords: number;
  uniqueWordsWithoutNames: number;
  uniqueKanji: number;
  newThisWeek: number;
  newThisWeekWithoutNames: number;
  /** Known words out of `uniqueWordsWithoutNames`; null when there is no known-word data. */
  knownWordCount: number | null;
  /** The same two totals counting every time a word appeared. */
  totalWordsSeen: number;
  knownWordsSeen: number | null;
}

export interface StatsExcludedWordRow {
  headword: string;
  word: string;
  reading: string;
}

export interface VocabularyCleanupSummary {
  scanned: number;
  kept: number;
  deleted: number;
  repaired: number;
}

export interface LegacyVocabularyPosRow {
  headword: string;
  word: string;
  reading: string | null;
}

export interface LegacyVocabularyPosResolution {
  headword: string;
  reading: string;
  partOfSpeech: string;
  pos1: string;
  pos2: string;
  pos3: string;
}

export interface KanjiStatsRow {
  kanjiId: number;
  kanji: string;
  frequency: number;
  firstSeen: number;
  lastSeen: number;
}

export interface WordOccurrenceRow {
  animeId: number | null;
  animeTitle: string | null;
  videoId: number;
  videoTitle: string;
  sourcePath: string | null;
  secondaryText: string | null;
  sessionId: number;
  lineIndex: number;
  segmentStartMs: number | null;
  segmentEndMs: number | null;
  text: string;
  occurrenceCount: number;
}

export interface KanjiOccurrenceRow {
  animeId: number | null;
  animeTitle: string | null;
  videoId: number;
  videoTitle: string;
  sourcePath: string | null;
  secondaryText: string | null;
  sessionId: number;
  lineIndex: number;
  segmentStartMs: number | null;
  segmentEndMs: number | null;
  text: string;
  occurrenceCount: number;
}

export interface SentenceSearchResultRow {
  animeId: number | null;
  animeTitle: string | null;
  videoId: number;
  videoTitle: string;
  sourcePath: string | null;
  secondaryText: string | null;
  sessionId: number;
  lineIndex: number;
  segmentStartMs: number | null;
  segmentEndMs: number | null;
  text: string;
}

export interface SentenceSearchHeadwordTerm {
  term: string;
  headwords: string[];
}

export interface SentenceSearchOptions {
  headwordTerms?: SentenceSearchHeadwordTerm[];
}

export interface SessionEventRow {
  eventType: number;
  tsMs: number;
  payload: string | null;
}

export interface SessionTimelineRow {
  sampleMs: number;
  totalWatchedMs: number;
  activeWatchedMs: number;
  linesSeen: number;
  tokensSeen: number;
  cardsMined: number;
}

export interface ImmersionSessionRollupRow {
  rollupDayOrMonth: number;
  videoId: number | null;
  totalSessions: number;
  totalActiveMin: number;
  totalLinesSeen: number;
  totalTokensSeen: number;
  totalCards: number;
  cardsPerHour: number | null;
  tokensPerMin: number | null;
  lookupHitRate: number | null;
}

export interface ProbeMetadata {
  durationMs: number | null;
  codecId: number | null;
  containerId: number | null;
  widthPx: number | null;
  heightPx: number | null;
  fpsX100: number | null;
  bitrateKbps: number | null;
  audioCodecId: number | null;
}

export interface MediaArtRow {
  videoId: number;
  anilistId: number | null;
  coverUrl: string | null;
  coverBlob: Buffer | null;
  titleRomaji: string | null;
  titleEnglish: string | null;
  episodesTotal: number | null;
  fetchedAtMs: number;
}

export interface MediaLibraryRow {
  videoId: number;
  canonicalTitle: string;
  totalSessions: number;
  totalActiveMs: number;
  totalCards: number;
  totalTokensSeen: number;
  lastWatchedMs: number;
  hasCoverArt: number;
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
}

export interface MediaDetailRow {
  videoId: number;
  canonicalTitle: string;
  animeId: number | null;
  totalSessions: number;
  totalActiveMs: number;
  totalCards: number;
  totalTokensSeen: number;
  totalWordsSeen: number;
  totalLinesSeen: number;
  totalLookupCount: number;
  totalLookupHits: number;
  totalYomitanLookupCount: number;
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
}

export interface YoutubeVideoMetadata {
  youtubeVideoId: string;
  videoUrl: string;
  videoTitle: string | null;
  videoThumbnailUrl: string | null;
  channelId: string | null;
  channelName: string | null;
  channelUrl: string | null;
  channelThumbnailUrl: string | null;
  uploaderId: string | null;
  uploaderUrl: string | null;
  description: string | null;
}

export interface AnimeLibraryRow {
  mediaKind: MediaKind;
  animeId: number;
  canonicalTitle: string;
  anilistId: number | null;
  tmdbId: number | null;
  tmdbType: TmdbMediaType | null;
  totalSessions: number;
  totalActiveMs: number;
  totalCards: number;
  totalTokensSeen: number;
  episodeCount: number;
  episodesTotal: number | null;
  lastWatchedMs: number;
}

export interface AnimeDetailRow {
  mediaKind: MediaKind;
  animeId: number;
  canonicalTitle: string;
  anilistId: number | null;
  tmdbId: number | null;
  tmdbType: TmdbMediaType | null;
  titleRomaji: string | null;
  titleEnglish: string | null;
  titleNative: string | null;
  description: string | null;
  totalSessions: number;
  totalActiveMs: number;
  totalCards: number;
  totalTokensSeen: number;
  totalWordsSeen: number;
  totalLinesSeen: number;
  totalLookupCount: number;
  totalLookupHits: number;
  totalYomitanLookupCount: number;
  episodeCount: number;
  lastWatchedMs: number;
}

export interface AnimeAnilistEntryRow {
  anilistId: number;
  titleRomaji: string | null;
  titleEnglish: string | null;
  season: number | null;
}

export interface AnimeEpisodeRow {
  episodeTitle?: string | null;
  animeId: number;
  videoId: number;
  canonicalTitle: string;
  parsedTitle: string | null;
  season: number | null;
  episode: number | null;
  durationMs: number;
  endedMediaMs: number | null;
  watched: number;
  totalSessions: number;
  totalActiveMs: number;
  totalCards: number;
  totalTokensSeen: number;
  totalWordsSeen: number;
  totalYomitanLookupCount: number;
  lastWatchedMs: number;
}

export interface StreakCalendarRow {
  epochDay: number;
  totalActiveMin: number;
}

export interface AnimeWordRow {
  wordId: number;
  headword: string;
  word: string;
  reading: string;
  partOfSpeech: string | null;
  frequency: number;
}

export interface EpisodesPerDayRow {
  epochDay: number;
  episodeCount: number;
}

export interface NewAnimePerDayRow {
  epochDay: number;
  newAnimeCount: number;
}

export interface WatchTimePerAnimeRow {
  epochDay: number;
  animeId: number;
  animeTitle: string;
  totalActiveMin: number;
}

export interface WordDetailRow {
  wordId: number;
  headword: string;
  word: string;
  reading: string;
  partOfSpeech: string | null;
  pos1: string | null;
  pos2: string | null;
  pos3: string | null;
  /** A character-dictionary name, so totals leave out an ordinary word spelled the same. */
  isName: boolean;
  /** Times seen across every form of this dictionary word. */
  frequency: number;
  frequencyRank: number | null;
  dictionaryReading: string;
  formCount: number;
  forms: Array<{ wordId: number; word: string; reading: string; seen: number }>;
  lineCount: number;
  streamLineCount: number;
  firstSeen: number;
  lastSeen: number;
}

export interface WordAnimeAppearanceRow {
  animeId: number;
  animeTitle: string;
  occurrenceCount: number;
}

export interface SimilarWordRow {
  wordId: number;
  headword: string;
  word: string;
  reading: string;
  frequency: number;
}

export interface KanjiDetailRow {
  kanjiId: number;
  kanji: string;
  frequency: number;
  firstSeen: number;
  lastSeen: number;
}

export interface KanjiAnimeAppearanceRow {
  animeId: number;
  animeTitle: string;
  occurrenceCount: number;
}

export interface KanjiWordRow {
  wordId: number;
  headword: string;
  word: string;
  reading: string;
  frequency: number;
}

export interface EpisodeCardEventRow {
  eventId: number;
  sessionId: number;
  tsMs: number;
  cardsDelta: number;
  noteIds: number[];
}
