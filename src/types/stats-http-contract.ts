import type {
  AnimeDetailData,
  AnimeLibraryGroup,
  AnimeLibraryItem,
  AnimeWord,
  DailyRollup,
  DictionaryWordPage,
  EpisodeDetailData,
  EpisodesPerDay,
  KanjiDetailData,
  KanjiEntry,
  MediaDetailData,
  MediaLibraryItem,
  MonthlyRollup,
  NewAnimePerDay,
  OverviewData,
  SentenceSearchResult,
  SessionEvent,
  SessionSummary,
  SessionTimelinePoint,
  StatsAnkiNoteInfo,
  StatsCoverImagesData,
  StatsDuplicateLineCleanupResult,
  StatsExcludedWord,
  StreakCalendarDay,
  TrendsDashboardData,
  VocabularyCoverageBand,
  VocabularyEntry,
  VocabularyOccurrenceEntry,
  WatchTimePerAnime,
  WordDetailData,
} from './stats-wire';
import type { TmdbMediaType } from '../shared/media-kind';

export type StatsTrendPresetRange = '7d' | '30d' | '90d' | '365d' | 'all';
/** Inclusive local calendar days since the Unix epoch. */
export interface StatsDayRange {
  startDay: number;
  endDay: number;
}
export type StatsTrendRange = StatsTrendPresetRange | StatsDayRange;
export type StatsTrendGroupBy = 'day' | 'week' | 'month';
export type StatsMineMode = 'word' | 'sentence' | 'audio';

/** Body of `POST /api/stats/maintenance/duplicate-lines`. */
export interface StatsDuplicateLineCleanupRequest {
  dryRun?: boolean;
  /** Null means every recorded line, whatever its age. */
  lookbackDays?: number | null;
}

export interface StatsSessionKnownWordsTimelinePoint {
  linesSeen: number;
  /** Null when there is no known-word data. */
  knownWordsSeen: number | null;
  totalWordsSeen: number;
}

/**
 * Known words out of the different dictionary words seen, and out of every time a word
 * appeared, where frequent words weigh more. Names, grammar and hidden words are left out.
 * All zero when there is no known-word data.
 */
export interface StatsKnownWordsSummary {
  totalUniqueWords: number;
  knownWordCount: number;
  totalWordsSeen: number;
  knownWordsSeen: number;
}

/** Which stored forms to look up: one exact form, or every form of a word or of a name. */
export type StatsWordOccurrenceForms = 'exact' | 'word' | 'name';

export interface StatsVocabularySummary {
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

export interface StatsVocabularyCharts {
  ready: boolean;
  newWordsTimeline: Array<{ epochDay: number; wordCount: number }>;
  newWordsTimelineWithoutNames: Array<{ epochDay: number; wordCount: number }>;
}

export type StatsDictionaryWordSort =
  | 'seen'
  | 'rank'
  | 'titles'
  | 'firstSeen'
  | 'lastSeen'
  | 'headword';
export type StatsDictionaryWordPos = 'noun' | 'verb' | 'adjective';

/** Query for `GET /api/stats/vocabulary/words`. */
export interface StatsDictionaryWordQuery {
  /** Matches any form or reading, treating katakana and hiragana alike. */
  search?: string;
  sort: StatsDictionaryWordSort;
  descending: boolean;
  hideKnown: boolean;
  hideNames: boolean;
  hideKana: boolean;
  partOfSpeech?: StatsDictionaryWordPos;
  /** Keep only ranked words at or better than this frequency rank. */
  maxRank?: number;
  /** Keep only words seen in at least this many titles. */
  minTitles?: number;
  limit: number;
  offset: number;
}

export interface StatsAnilistSearchResult {
  format?: string | null;
  id: number;
  episodes: number | null;
  season: string | null;
  seasonYear: number | null;
  description: string | null;
  coverImage: { large: string | null; medium: string | null } | null;
  title: { romaji: string | null; english: string | null; native: string | null } | null;
}

export interface StatsTmdbSearchResult {
  tmdbId: number;
  tmdbType: TmdbMediaType;
  /** English title when TMDB has one, otherwise the original title. */
  title: string;
  originalTitle: string;
  originalLanguage: string;
  overview: string | null;
  posterUrl: string | null;
  year: number | null;
  /** True when TMDB tags the title with the Animation genre. */
  isAnimation: boolean;
}

export interface StatsTmdbAssignment {
  tmdbId: number;
  tmdbType: TmdbMediaType;
}

export interface StatsAnilistAssignment {
  format?: string | null;
  anilistId: number;
  titleRomaji?: string | null;
  titleEnglish?: string | null;
  titleNative?: string | null;
  episodesTotal?: number | null;
  description?: string | null;
  coverUrl?: string | null;
}

export interface StatsMineCardParams {
  sourcePath: string;
  startMs: number;
  endMs: number;
  sentence: string;
  word: string;
  secondaryText?: string | null;
  videoTitle: string;
  mode: StatsMineMode;
}

export interface StatsMineCardResponse {
  noteId?: number;
  error?: string;
  errors?: string[];
}

export interface StatsCoverImagesRequest {
  animeIds: number[];
  videoIds: number[];
}

export interface StatsExcludedWordsRequest {
  words: StatsExcludedWord[];
}

export interface StatsVideoWatchedRequest {
  watched: boolean;
}

export interface StatsDeleteSessionsRequest {
  sessionIds: number[];
}

export interface StatsAnkiNotesInfoRequest {
  noteIds: number[];
}

export interface StatsMergeAnimeRequest {
  sourceAnimeIds: number[];
}

export interface StatsMoveVideoRequest {
  animeId: number;
}

/**
 * Body of `PUT /api/stats/anime/:animeId/group`: list the entry with another
 * entry's franchise (`join`), on its own (`standalone`), or where AniList's
 * relations put it (`anilist`, which clears the override).
 */
export type StatsAnimeGroupOverrideRequest =
  | { mode: 'join'; targetAnimeId: number }
  | { mode: 'standalone' }
  | { mode: 'anilist' };

export interface StatsAnimeMergeRecommendation {
  recommendationId: number;
  animeIds: [number, number];
}

export interface StatsAnimeMergeRecommendationsResponse {
  recommendations: StatsAnimeMergeRecommendation[];
}

export interface StatsMergeAnimeResponse {
  ok: true;
  /** Library entry that owns every merged episode afterwards. */
  animeId: number;
  mergedAnimeIds: number[];
  movedVideos: number;
}

export interface StatsMoveVideoResponse {
  ok: true;
  animeId: number;
  previousAnimeId: number | null;
  /** True when the previous entry was emptied by the move and removed. */
  removedPreviousAnime: boolean;
}

export interface StatsOkResponse {
  ok: true;
}

export interface StatsErrorResponse {
  error: string;
}

export interface StatsAnkiBrowseResponse {
  result?: number[] | null;
  error?: string | null;
}

export interface StatsJsonResponseMap {
  error: StatsErrorResponse | null;
  overview: OverviewData;
  dailyRollups: DailyRollup[];
  monthlyRollups: MonthlyRollup[];
  sessions: SessionSummary[];
  sessionTimeline: SessionTimelinePoint[];
  sessionEvents: SessionEvent[];
  sessionKnownWordsTimeline: StatsSessionKnownWordsTimelinePoint[];
  vocabulary: VocabularyEntry[];
  vocabularySummary: StatsVocabularySummary;
  vocabularyCharts: StatsVocabularyCharts;
  dictionaryWords: DictionaryWordPage;
  vocabularyCoverage: VocabularyCoverageBand[];
  excludedWords: StatsExcludedWord[];
  setExcludedWords: StatsOkResponse;
  duplicateLineCleanup: StatsDuplicateLineCleanupResult;
  wordOccurrences: VocabularyOccurrenceEntry[];
  sentenceSearch: SentenceSearchResult[];
  kanji: KanjiEntry[];
  kanjiOccurrences: VocabularyOccurrenceEntry[];
  wordDetail: WordDetailData;
  kanjiDetail: KanjiDetailData;
  mediaLibrary: MediaLibraryItem[];
  mediaDetail: MediaDetailData;
  animeLibrary: AnimeLibraryItem[];
  animeLibraryGroups: AnimeLibraryGroup[];
  animeMergeRecommendations: StatsAnimeMergeRecommendationsResponse;
  animeDetail: AnimeDetailData;
  animeWords: AnimeWord[];
  animeRollups: DailyRollup[];
  setVideoWatched: StatsOkResponse;
  deleteSessions: StatsOkResponse;
  deleteSession: StatsOkResponse;
  deleteVideo: StatsOkResponse;
  deleteAnime: StatsOkResponse;
  mergeAnime: StatsMergeAnimeResponse;
  moveVideoToAnime: StatsMoveVideoResponse;
  setAnimeGroupOverride: StatsOkResponse;
  dismissAnimeMergeRecommendation: StatsOkResponse;
  anilistSearch: StatsAnilistSearchResult[];
  tmdbSearch: StatsTmdbSearchResult[];
  knownWords: string[];
  knownWordsSummary: StatsKnownWordsSummary;
  animeKnownWordsSummary: StatsKnownWordsSummary;
  mediaKnownWordsSummary: StatsKnownWordsSummary;
  reassignAnimeAnilist: StatsOkResponse;
  reassignAnimeTmdb: StatsOkResponse;
  coverImages: StatsCoverImagesData;
  episodeDetail: EpisodeDetailData;
  ankiBrowse: StatsAnkiBrowseResponse;
  ankiNotesInfo: StatsAnkiNoteInfo[];
  mineCard: StatsMineCardResponse;
  streakCalendar: StreakCalendarDay[];
  episodesPerDay: EpisodesPerDay[];
  newAnimePerDay: NewAnimePerDay[];
  watchTimePerAnime: WatchTimePerAnime[];
  trendsDashboard: TrendsDashboardData;
}

export function statsJson<Key extends keyof StatsJsonResponseMap>(
  _key: Key,
  payload: StatsJsonResponseMap[Key],
): StatsJsonResponseMap[Key] {
  return payload;
}

export interface StatsHttpClient {
  getOverview: () => Promise<OverviewData>;
  getDailyRollups: (limit?: number) => Promise<DailyRollup[]>;
  getMonthlyRollups: (limit?: number) => Promise<MonthlyRollup[]>;
  getSessions: (limit?: number, dayRange?: StatsDayRange) => Promise<SessionSummary[]>;
  getSessionTimeline: (id: number, limit?: number) => Promise<SessionTimelinePoint[]>;
  getSessionEvents: (id: number, limit?: number, eventTypes?: number[]) => Promise<SessionEvent[]>;
  getSessionKnownWordsTimeline: (id: number) => Promise<StatsSessionKnownWordsTimelinePoint[]>;
  getVocabulary: (limit?: number) => Promise<VocabularyEntry[]>;
  getVocabularySummary: () => Promise<StatsVocabularySummary>;
  getVocabularyCharts: () => Promise<StatsVocabularyCharts>;
  getDictionaryWords: (query: StatsDictionaryWordQuery) => Promise<DictionaryWordPage>;
  getVocabularyCoverage: () => Promise<VocabularyCoverageBand[]>;
  getExcludedWords: () => Promise<StatsExcludedWord[]>;
  setExcludedWords: (words: StatsExcludedWord[]) => Promise<void>;
  cleanupDuplicateLines: (
    options?: StatsDuplicateLineCleanupRequest,
  ) => Promise<StatsDuplicateLineCleanupResult>;
  getWordOccurrences: (
    headword: string,
    word: string,
    reading: string,
    limit?: number,
    offset?: number,
    forms?: StatsWordOccurrenceForms,
  ) => Promise<VocabularyOccurrenceEntry[]>;
  searchSentences: (
    query: string,
    limit?: number,
    searchByHeadword?: boolean,
  ) => Promise<SentenceSearchResult[]>;
  getKanji: (limit?: number) => Promise<KanjiEntry[]>;
  getKanjiOccurrences: (
    kanji: string,
    limit?: number,
    offset?: number,
  ) => Promise<VocabularyOccurrenceEntry[]>;
  getMediaLibrary: () => Promise<MediaLibraryItem[]>;
  getMediaDetail: (videoId: number) => Promise<MediaDetailData>;
  getAnimeLibrary: () => Promise<AnimeLibraryItem[]>;
  getAnimeLibraryGroups: () => Promise<AnimeLibraryGroup[]>;
  getAnimeMergeRecommendations: () => Promise<StatsAnimeMergeRecommendationsResponse>;
  getAnimeDetail: (animeId: number) => Promise<AnimeDetailData>;
  getAnimeWords: (animeId: number, limit?: number) => Promise<AnimeWord[]>;
  getAnimeRollups: (animeId: number, limit?: number) => Promise<DailyRollup[]>;
  getAnimeCoverUrl: (animeId: number, retryToken?: number) => string;
  getCoverImages: (params: StatsCoverImagesRequest) => Promise<StatsCoverImagesData>;
  getStreakCalendar: (days?: number) => Promise<StreakCalendarDay[]>;
  getEpisodesPerDay: (limit?: number) => Promise<EpisodesPerDay[]>;
  getNewAnimePerDay: (limit?: number) => Promise<NewAnimePerDay[]>;
  getWatchTimePerAnime: (limit?: number) => Promise<WatchTimePerAnime[]>;
  getTrendsDashboard: (
    range: StatsTrendRange,
    groupBy: StatsTrendGroupBy,
    fillEmpty?: boolean,
    title?: string | null,
  ) => Promise<TrendsDashboardData>;
  getWordDetail: (wordId: number) => Promise<WordDetailData>;
  getKanjiDetail: (kanjiId: number) => Promise<KanjiDetailData>;
  getEpisodeDetail: (videoId: number) => Promise<EpisodeDetailData>;
  setVideoWatched: (videoId: number, watched: boolean) => Promise<void>;
  deleteSession: (sessionId: number) => Promise<void>;
  deleteSessions: (sessionIds: number[]) => Promise<void>;
  deleteVideo: (videoId: number) => Promise<void>;
  deleteAnime: (animeId: number) => Promise<void>;
  mergeAnime: (targetAnimeId: number, sourceAnimeIds: number[]) => Promise<StatsMergeAnimeResponse>;
  moveVideoToAnime: (videoId: number, animeId: number) => Promise<StatsMoveVideoResponse>;
  setAnimeGroupOverride: (
    animeId: number,
    request: StatsAnimeGroupOverrideRequest,
  ) => Promise<void>;
  dismissAnimeMergeRecommendation: (recommendationId: number) => Promise<void>;
  getKnownWords: () => Promise<string[]>;
  getKnownWordsSummary: () => Promise<StatsKnownWordsSummary>;
  getAnimeKnownWordsSummary: (animeId: number) => Promise<StatsKnownWordsSummary>;
  getMediaKnownWordsSummary: (videoId: number) => Promise<StatsKnownWordsSummary>;
  searchAnilist: (query: string, signal?: AbortSignal) => Promise<StatsAnilistSearchResult[]>;
  reassignAnimeAnilist: (animeId: number, info: StatsAnilistAssignment) => Promise<void>;
  searchTmdb: (query: string, signal?: AbortSignal) => Promise<StatsTmdbSearchResult[]>;
  reassignAnimeTmdb: (animeId: number, info: StatsTmdbAssignment) => Promise<void>;
  mineCard: (params: StatsMineCardParams) => Promise<StatsMineCardResponse>;
  ankiBrowse: (noteId: number) => Promise<void>;
  ankiNotesInfo: (noteIds: number[]) => Promise<StatsAnkiNoteInfo[]>;
}
