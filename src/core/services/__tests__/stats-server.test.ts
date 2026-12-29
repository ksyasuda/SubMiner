import { describe, it } from 'node:test';
import assert from 'node:assert/strict';
import fs from 'node:fs';
import http from 'node:http';
import os from 'node:os';
import path from 'node:path';
import type { AddressInfo } from 'node:net';
import {
  createStatsApp,
  startNodeHttpServer,
  startStatsServerWithRuntime,
} from '../stats-server.js';
import type { ImmersionTrackerService } from '../immersion-tracker-service.js';
import { INCOMPATIBLE_PROVIDER_MERGE_MESSAGE } from '../immersion-tracker/anime-merge.js';
import type { StatsServerMediaGenerator } from '../stats-server/mining-support.js';

const SESSION_SUMMARIES = [
  {
    sessionId: 1,
    canonicalTitle: 'Test',
    videoId: 1,
    animeId: null,
    animeTitle: null,
    startedAtMs: Date.now(),
    endedAtMs: null,
    totalWatchedMs: 60_000,
    activeWatchedMs: 50_000,
    linesSeen: 10,
    tokensSeen: 80,
    cardsMined: 2,
    lookupCount: 5,
    lookupHits: 4,
    yomitanLookupCount: 5,
  },
];

const DAILY_ROLLUPS = [
  {
    rollupDayOrMonth: Math.floor(Date.now() / 86_400_000),
    videoId: 1,
    totalSessions: 1,
    totalActiveMin: 10,
    totalLinesSeen: 10,
    totalTokensSeen: 80,
    totalCards: 2,
    cardsPerHour: 12,
    tokensPerMin: 10,
    lookupHitRate: 0.8,
  },
];

const VOCABULARY_STATS = [
  {
    wordId: 1,
    headword: 'する',
    word: 'する',
    reading: 'する',
    partOfSpeech: 'verb',
    pos1: '動詞',
    pos2: '自立',
    pos3: null,
    frequency: 100,
    frequencyRank: 42,
    animeCount: 2,
    firstSeen: Date.now(),
    lastSeen: Date.now(),
  },
];

const KANJI_STATS = [
  {
    kanjiId: 1,
    kanji: '日',
    frequency: 50,
    firstSeen: Date.now(),
    lastSeen: Date.now(),
  },
];

const OCCURRENCES = [
  {
    animeId: 1,
    animeTitle: 'Little Witch Academia',
    videoId: 2,
    videoTitle: 'Episode 4',
    sourcePath: '/media/anime/lwa/ep04.mkv',
    secondaryText: null,
    sessionId: 3,
    lineIndex: 7,
    segmentStartMs: 12_000,
    segmentEndMs: 14_500,
    text: '猫 猫 日 日 は 知っている',
    occurrenceCount: 2,
  },
];

const ANIME_LIBRARY = [
  {
    animeId: 1,
    canonicalTitle: 'Little Witch Academia',
    anilistId: 21858,
    totalSessions: 3,
    totalActiveMs: 180_000,
    totalCards: 5,
    totalTokensSeen: 300,
    episodeCount: 2,
    episodesTotal: 25,
    lastWatchedMs: Date.now(),
  },
];

const ANIME_DETAIL = {
  animeId: 1,
  canonicalTitle: 'Little Witch Academia',
  anilistId: 21858,
  titleRomaji: 'Little Witch Academia',
  titleEnglish: 'Little Witch Academia',
  titleNative: 'リトルウィッチアカデミア',
  totalSessions: 3,
  totalActiveMs: 180_000,
  totalCards: 5,
  totalTokensSeen: 300,
  totalLinesSeen: 50,
  totalLookupCount: 20,
  totalLookupHits: 15,
  episodeCount: 2,
  lastWatchedMs: Date.now(),
};

const ANIME_WORDS = [
  {
    wordId: 1,
    headword: '魔法',
    word: '魔法',
    reading: 'まほう',
    partOfSpeech: 'noun',
    frequency: 42,
  },
];

const EPISODES_PER_DAY = [
  { epochDay: Math.floor(Date.now() / 86_400_000) - 1, episodeCount: 3 },
  { epochDay: Math.floor(Date.now() / 86_400_000), episodeCount: 1 },
];

const NEW_ANIME_PER_DAY = [{ epochDay: Math.floor(Date.now() / 86_400_000) - 2, newAnimeCount: 2 }];

const WATCH_TIME_PER_ANIME = [
  {
    epochDay: Math.floor(Date.now() / 86_400_000) - 1,
    animeId: 1,
    animeTitle: 'Little Witch Academia',
    totalActiveMin: 25,
  },
];

const TRENDS_DASHBOARD = {
  window: { startDay: 20_000, endDay: 20_000 },
  buckets: [{ label: 'Mar 1', startDay: 20_000, endDay: 20_000 }],
  summary: {
    current: { watchTimeMin: 25, words: 300, newWords: 12, cards: 5, episodes: 2, activeDays: 1 },
    previous: null,
  },
  activity: {
    watchTime: [{ label: 'Mar 1', value: 25 }],
    cards: [{ label: 'Mar 1', value: 5 }],
    words: [{ label: 'Mar 1', value: 300 }],
    episodes: [{ label: 'Mar 1', value: 2 }],
  },
  progress: {
    watchTime: [{ label: 'Mar 1', value: 25 }],
    words: [{ label: 'Mar 1', value: 300 }],
    newWords: [{ label: 'Mar 1', value: 12 }],
    cards: [{ label: 'Mar 1', value: 5 }],
    episodes: [{ label: 'Mar 1', value: 2 }],
    lookups: [{ label: 'Mar 1', value: 15 }],
  },
  ratios: {
    lookupsPerHundred: [{ label: 'Mar 1', value: 5 }],
    cardsPerHour: [{ label: 'Mar 1', value: 12 }],
    readingSpeed: [{ label: 'Mar 1', value: 180 }],
  },
  learning: {
    newWordsPerThousand: [{ label: 'Mar 1', value: null }],
    frequencyBands: [],
  },
  watchTimeByDayHour: [],
  librarySummary: [
    {
      title: 'Little Witch Academia',
      animeId: 1,
      videoId: 1,
      watchTimeMin: 25,
      videos: 1,
      episodesFinished: 1,
      sessions: 1,
      cards: 5,
      words: 300,
      lookups: 15,
      lookupsPerHundred: 5,
      firstWatched: 20_000,
      lastWatched: 20_000,
    },
  ],
  titleTimeline: [{ epochDay: 20_000, animeTitle: 'Little Witch Academia', value: 25 }],
};

const ANIME_EPISODES = [
  {
    animeId: 1,
    videoId: 1,
    canonicalTitle: 'Episode 1',
    parsedTitle: 'Little Witch Academia',
    season: 1,
    episode: 1,
    totalSessions: 1,
    totalActiveMs: 90_000,
    totalCards: 3,
    totalTokensSeen: 150,
    lastWatchedMs: Date.now(),
  },
];

const WORD_DETAIL = {
  wordId: 1,
  headword: '猫',
  word: '猫',
  reading: 'ねこ',
  partOfSpeech: 'noun',
  pos1: '名詞',
  pos2: '一般',
  pos3: null,
  frequency: 42,
  frequencyRank: 100,
  dictionaryReading: 'ねこ',
  formCount: 1,
  forms: [{ wordId: 1, word: '猫', reading: 'ねこ', seen: 42 }],
  lineCount: 40,
  streamLineCount: 0,
  firstSeen: Date.now() - 100_000,
  lastSeen: Date.now(),
};

const WORD_ANIME_APPEARANCES = [
  { animeId: 1, animeTitle: 'Little Witch Academia', occurrenceCount: 12 },
];

const SIMILAR_WORDS = [
  { wordId: 2, headword: '猫耳', word: '猫耳', reading: 'ねこみみ', frequency: 5 },
];

const KANJI_DETAIL = {
  kanjiId: 1,
  kanji: '日',
  frequency: 50,
  firstSeen: Date.now() - 100_000,
  lastSeen: Date.now(),
};

const KANJI_ANIME_APPEARANCES = [
  { animeId: 1, animeTitle: 'Little Witch Academia', occurrenceCount: 30 },
];

const KANJI_WORDS = [
  { wordId: 3, headword: '日本', word: '日本', reading: 'にほん', frequency: 20 },
];

const EPISODE_CARD_EVENTS = [
  { eventId: 1, sessionId: 1, tsMs: Date.now(), cardsDelta: 1, noteIds: [12345] },
];

const JPEG_BYTES = Buffer.from([0xff, 0xd8, 0xff, 0xd9]);
const PNG_BYTES = Buffer.from([0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a]);

function animeCoverArt(coverBlob: Buffer) {
  return {
    videoId: 1,
    anilistId: 21858,
    coverUrl: 'https://example.com/cover.jpg',
    coverBlob,
    titleRomaji: 'Little Witch Academia',
    titleEnglish: 'Little Witch Academia',
    episodesTotal: 25,
    fetchedAtMs: Date.now(),
  };
}

function createMockTracker(
  overrides: Partial<ImmersionTrackerService> = {},
): ImmersionTrackerService {
  return {
    getSessionSummaries: async () => SESSION_SUMMARIES,
    getDailyRollups: async () => DAILY_ROLLUPS,
    getMonthlyRollups: async () => [],
    getQueryHints: async () => ({
      totalSessions: 5,
      activeSessions: 1,
      episodesToday: 2,
      activeAnimeCount: 3,
      totalEpisodesWatched: 0,
      totalAnimeCompleted: 0,
      totalActiveMin: 120,
      totalCards: 0,
      activeDays: 7,
      totalTokensSeen: 80,
      totalLookupCount: 5,
      totalLookupHits: 4,
      totalYomitanLookupCount: 5,
      newWordsToday: 0,
      newWordsThisWeek: 0,
    }),
    getSessionTimeline: async () => [],
    getSessionWordsByLine: async () => [],
    getSessionEvents: async () => [],
    getVocabularyStats: async () => VOCABULARY_STATS,
    getVocabularySummary: async () => ({
      uniqueWords: 501,
      uniqueWordsWithoutNames: 500,
      uniqueKanji: 201,
      newThisWeek: 7,
      newThisWeekWithoutNames: 6,
      knownWordCount: 250,
      totalWordsSeen: 9000,
      knownWordsSeen: 4500,
    }),
    getVocabularyChartData: async () => ({
      ready: true,
      newWordsTimeline: [{ epochDay: 20_000, wordCount: 3 }],
      newWordsTimelineWithoutNames: [{ epochDay: 20_000, wordCount: 3 }],
    }),
    getDictionaryWords: async () => ({ rows: [], total: 0, maxSeen: 0 }),
    getVocabularyCoverage: async () => [],
    getStatsExcludedWords: async () => [],
    replaceStatsExcludedWords: async () => {},
    getKanjiStats: async () => KANJI_STATS,
    getWordOccurrences: async () => OCCURRENCES,
    getKanjiOccurrences: async () => OCCURRENCES,
    getAnimeLibrary: async () => ANIME_LIBRARY,
    getAnimeDetail: async (animeId: number) => (animeId === 1 ? ANIME_DETAIL : null),
    hasAnime: async (animeId: number) => animeId === 1,
    getAnimeEpisodes: async () => ANIME_EPISODES,
    getAnimeAnilistEntries: async () => [],
    getAnimeGroupPlacement: async () => null,
    getAnimeWords: async () => ANIME_WORDS,
    getAnimeDailyRollups: async () => DAILY_ROLLUPS,
    getEpisodesPerDay: async () => EPISODES_PER_DAY,
    getNewAnimePerDay: async () => NEW_ANIME_PER_DAY,
    getWatchTimePerAnime: async () => WATCH_TIME_PER_ANIME,
    getTrendsDashboard: async () => TRENDS_DASHBOARD,
    getStreakCalendar: async () => [
      { epochDay: Math.floor(Date.now() / 86_400_000) - 1, totalActiveMin: 30 },
      { epochDay: Math.floor(Date.now() / 86_400_000), totalActiveMin: 45 },
    ],
    ensureAnimeCoverArt: async () => false,
    getAnimeCoverArt: async (animeId: number) => (animeId === 1 ? animeCoverArt(JPEG_BYTES) : null),
    getWordDetail: async (wordId: number) => (wordId === 1 ? WORD_DETAIL : null),
    getWordAnimeAppearances: async () => WORD_ANIME_APPEARANCES,
    getSimilarWords: async () => SIMILAR_WORDS,
    getKanjiDetail: async (kanjiId: number) => (kanjiId === 1 ? KANJI_DETAIL : null),
    getKanjiAnimeAppearances: async () => KANJI_ANIME_APPEARANCES,
    getKanjiWords: async () => KANJI_WORDS,
    getEpisodeWords: async () => ANIME_WORDS,
    getEpisodeSessions: async () => SESSION_SUMMARIES,
    getEpisodeCardEvents: async () => EPISODE_CARD_EVENTS,
    ...overrides,
  } as unknown as ImmersionTrackerService;
}

function withTempDir<T>(fn: (dir: string) => Promise<T> | T): Promise<T> | T {
  const dir = fs.mkdtempSync(path.join(os.tmpdir(), 'subminer-stats-server-test-'));
  const result = fn(dir);
  if (result instanceof Promise) {
    return result.finally(() => {
      fs.rmSync(dir, { recursive: true, force: true });
    });
  }
  fs.rmSync(dir, { recursive: true, force: true });
  return result;
}

type CapturedAnkiRequest = {
  action?: string;
  params?: {
    cards?: number[];
    deck?: string;
    notes?: number[];
    query?: string;
    note?: {
      id?: number;
      deckName?: string;
      modelName?: string;
      fields?: Record<string, string>;
      tags?: string[];
    };
  };
};

async function withFakeAnkiConnect<T>(
  fn: (requests: CapturedAnkiRequest[], url: string) => Promise<T>,
  options?: {
    notesInfoFields?: Record<string, { value: string }> | null;
    onRequest?: (request: CapturedAnkiRequest) => void;
  },
): Promise<T> {
  const requests: CapturedAnkiRequest[] = [];
  const server = http.createServer((req, res) => {
    const chunks: Buffer[] = [];
    req.on('data', (chunk) => chunks.push(Buffer.from(chunk)));
    req.on('end', () => {
      const payload = JSON.parse(Buffer.concat(chunks).toString('utf8')) as CapturedAnkiRequest;
      requests.push(payload);
      options?.onRequest?.(payload);

      let body: unknown = { result: null, error: null };
      if (payload.action === 'addNote') {
        if (!payload.params?.note?.deckName) {
          body = { result: null, error: 'deck was not found: ' };
        } else {
          body = { result: 12345, error: null };
        }
      } else if (payload.action === 'notesInfo') {
        const noteIds = payload.params?.notes ?? [];
        body = {
          result:
            options?.notesInfoFields === null
              ? []
              : noteIds.map((noteId) => ({
                  noteId,
                  fields: options?.notesInfoFields ?? {
                    Expression: { value: '猫' },
                    ExpressionAudio: { value: '[sound:word.mp3]' },
                    Sentence: { value: '' },
                    SentenceAudio: { value: '' },
                    Picture: { value: '' },
                    MiscInfo: { value: '' },
                    SelectionText: { value: '' },
                  },
                })),
          error: null,
        };
      } else if (payload.action === 'findCards') {
        body = { result: [9001], error: null };
      } else if (payload.action === 'changeDeck') {
        body = { result: null, error: null };
      }

      res.writeHead(200, { 'Content-Type': 'application/json', Connection: 'close' });
      res.end(JSON.stringify(body));
    });
  });

  await new Promise<void>((resolve) => {
    server.listen(0, '127.0.0.1', resolve);
  });

  try {
    const address = server.address() as AddressInfo;
    return await fn(requests, `http://127.0.0.1:${address.port}`);
  } finally {
    await new Promise<void>((resolve, reject) => {
      server.close((err) => (err ? reject(err) : resolve()));
      server.closeAllConnections?.();
    });
  }
}

type StatsApp = ReturnType<typeof createStatsApp>;
type StatsAppOptions = NonNullable<Parameters<typeof createStatsApp>[1]>;
type AnkiConfig = NonNullable<StatsAppOptions['ankiConnectConfig']>;
type MiningMode = 'word' | 'sentence' | 'audio';

const JSON_HEADERS = { 'Content-Type': 'application/json' };

function deferred<T = void>(): { promise: Promise<T>; resolve: (value: T) => void } {
  let resolve!: (value: T) => void;
  const promise = new Promise<T>((done) => {
    resolve = done;
  });
  return { promise, resolve };
}

/** Swaps globalThis.fetch for the duration of `fn`. */
async function withFetch<T>(stub: typeof fetch, fn: () => Promise<T>): Promise<T> {
  const originalFetch = globalThis.fetch;
  globalThis.fetch = stub;
  try {
    return await fn();
  } finally {
    globalThis.fetch = originalFetch;
  }
}

/** Mock tracker that records the name of every tracker method a route calls. */
function createRecordingTracker(calls: string[]): ImmersionTrackerService {
  return new Proxy(createMockTracker(), {
    get(target, prop, receiver) {
      const value = Reflect.get(target, prop, receiver);
      if (typeof value !== 'function') return value;
      return (...args: unknown[]) => {
        calls.push(String(prop));
        return value.apply(target, args);
      };
    },
  });
}

type MiningEnv = {
  dir: string;
  sourcePath: string;
  requests: CapturedAnkiRequest[];
  ankiUrl: string;
};

/**
 * Runs `fn` with a fake episode file (plus optional sidecar `files`) in a temp dir and a fake
 * AnkiConnect server recording every request.
 */
async function withMiningEnv(
  cfg: {
    files?: Record<string, string>;
    notesInfoFields?: Record<string, { value: string }> | null;
    onAnkiRequest?: (request: CapturedAnkiRequest) => void;
  },
  fn: (env: MiningEnv) => Promise<void>,
): Promise<void> {
  await withTempDir(async (dir) => {
    const sourcePath = path.join(dir, 'episode.mkv');
    fs.writeFileSync(sourcePath, 'fake media');
    for (const [name, content] of Object.entries(cfg.files ?? {})) {
      fs.writeFileSync(path.join(dir, name), content);
    }
    await withFakeAnkiConnect((requests, ankiUrl) => fn({ dir, sourcePath, requests, ankiUrl }), {
      notesInfoFields: cfg.notesInfoFields,
      onRequest: cfg.onAnkiRequest,
    });
  });
}

const MINE_CARD_DEFAULTS = {
  startMs: 1_000,
  endMs: 2_000,
  sentence: '猫を見た',
  word: '猫',
  videoTitle: 'Episode 1',
};

type MineCardRequest = typeof MINE_CARD_DEFAULTS & { sourcePath: string; secondaryText?: string };
type MineCardResponse = { noteId?: number; errors?: string[]; error?: string };

async function mineCard(
  app: StatsApp,
  mode: MiningMode,
  overrides: Partial<MineCardRequest> & { sourcePath: string },
): Promise<{ status: number; body: MineCardResponse }> {
  const res = await app.request(`/api/stats/mine-card?mode=${mode}`, {
    method: 'POST',
    headers: JSON_HEADERS,
    body: JSON.stringify({ ...MINE_CARD_DEFAULTS, ...overrides }),
  });
  return { status: res.status, body: (await res.json()) as MineCardResponse };
}

const NO_MEDIA = { generateAudio: false, generateImage: false };
const LAPIS = { isLapis: { enabled: true, sentenceCardModel: 'Lapis Morph' } };
const SENTENCE_FIELDS = { word: 'Expression', sentence: 'Sentence', translation: 'SelectionText' };
const AUDIO = Buffer.from('audio');
const IMAGE = Buffer.from('image');

function ankiConfig(env: MiningEnv, overrides: Partial<AnkiConfig> = {}): AnkiConfig {
  return { url: env.ankiUrl, deck: 'Mining', media: NO_MEDIA, ...overrides };
}

/** The note sent with the first AnkiConnect request of `action`, with fields defaulted. */
function sentNote(requests: CapturedAnkiRequest[], action: 'addNote' | 'updateNoteFields') {
  const note = requests.find((request) => request.action === action)?.params?.note;
  return { ...note, fields: note?.fields ?? {} };
}

/** Media generator stub returning fixed outputs and recording audio ranges. */
function fakeMedia(
  outputs: { audio?: Buffer | null; image?: Buffer | null; animated?: Buffer | null } = {},
) {
  const audioCalls: Parameters<StatsServerMediaGenerator['generateAudio']>[] = [];
  let imageCalls = 0;
  const create = (): StatsServerMediaGenerator => ({
    generateAudio: async (...args) => {
      audioCalls.push(args);
      return outputs.audio ?? null;
    },
    generateScreenshot: async () => {
      imageCalls += 1;
      return outputs.image ?? null;
    },
    generateAnimatedImage: async () => {
      imageCalls += 1;
      return outputs.animated ?? null;
    },
  });
  return { create, audioCalls, callCount: () => audioCalls.length + imageCalls };
}

const seenWord = (headword: string, seen: number) => ({
  headword,
  surface: headword,
  reading: '',
  headwordReading: '',
  seen,
});

const KNOWN_WORD_CACHES = [
  {
    name: 'filtered persisted totals',
    cache: { version: 1, refreshedAtMs: 1, scope: 'deck:test', words: ['する'] },
    knownWordsSeen: 2,
  },
  {
    name: 'a v3 reading-aware cache',
    cache: {
      version: 3,
      refreshedAtMs: 1,
      scope: 'deck:test',
      notes: {
        '101': [{ word: 'する', reading: 'する' }],
        '102': [{ word: '猫', reading: null }],
      },
    },
    knownWordsSeen: 2,
  },
  {
    name: 'a v4 maturity cache',
    cache: {
      version: 4,
      refreshedAtMs: 1,
      scope: 'deck:test',
      notes: {
        '101': [{ word: 'する', reading: 'する' }],
        '102': [{ word: '猫', reading: null }],
      },
      tiers: { '101': 'mature', '102': 'young' },
    },
    knownWordsSeen: 2,
  },
  {
    name: 'an unrecognized cache format (no known words)',
    cache: { version: 99, refreshedAtMs: 1, scope: 'deck:test', notes: {} },
    knownWordsSeen: 0,
  },
];

/** Query limits each route caps (or floors) before asking the tracker. */
const CLAMPED_QUERIES: Array<{
  path: string;
  method: keyof ImmersionTrackerService;
  expectedArgs: unknown[];
}> = [
  {
    path: '/api/stats/streak-calendar?days=999999',
    method: 'getStreakCalendar',
    expectedArgs: [365],
  },
  {
    path: '/api/stats/trends/episodes-per-day?limit=999999',
    method: 'getEpisodesPerDay',
    expectedArgs: [365],
  },
  {
    path: '/api/stats/trends/new-anime-per-day?limit=999999',
    method: 'getNewAnimePerDay',
    expectedArgs: [365],
  },
  {
    path: '/api/stats/trends/watch-time-per-anime?limit=999999',
    method: 'getWatchTimePerAnime',
    expectedArgs: [365],
  },
  {
    path: '/api/stats/anime/1/words?limit=999999',
    method: 'getAnimeWords',
    expectedArgs: [1, 200],
  },
  {
    path: '/api/stats/anime/1/rollups?limit=999999',
    method: 'getAnimeDailyRollups',
    expectedArgs: [1, 365],
  },
  {
    path: '/api/stats/vocabulary?limit=999999',
    method: 'getVocabularyStats',
    expectedArgs: [500, undefined],
  },
  {
    path: '/api/stats/vocabulary?limit=12.9',
    method: 'getVocabularyStats',
    expectedArgs: [12, undefined],
  },
];

const TRENDS_DASHBOARD_QUERIES = [
  { query: 'range=90d&groupBy=month', expectedArgs: ['90d', 'month', true, null] },
  { query: 'range=90d&groupBy=week', expectedArgs: ['90d', 'week', true, null] },
  { query: 'range=weird&groupBy=year', expectedArgs: ['30d', 'day', true, null] },
  { query: 'range=30d&groupBy=day&fillEmpty=false', expectedArgs: ['30d', 'day', false, null] },
  {
    query: 'range=custom&fromDay=20000&toDay=20010',
    expectedArgs: [{ startDay: 20000, endDay: 20010 }, 'day', true, null],
  },
  { query: 'range=custom&fromDay=20010&toDay=20000', expectedArgs: ['30d', 'day', true, null] },
  { query: 'range=30d&title=Bocchi%20%26%20Co', expectedArgs: ['30d', 'day', true, 'Bocchi & Co'] },
];

const MALFORMED_IDS = [
  '0',
  '-1',
  '1.9',
  '1.0',
  '1e2',
  '9007199254740992',
  '01',
  '+1',
  '0x1',
  '1%0A',
  '%201',
];

/** Every route that takes a positive resource id; `:id` is replaced per request. */
const ID_ROUTES: Array<{
  method: 'GET' | 'DELETE' | 'PATCH' | 'POST' | 'PUT';
  path: string;
  body?: unknown;
}> = [
  { method: 'GET', path: '/api/stats/sessions/:id/timeline' },
  { method: 'GET', path: '/api/stats/sessions/:id/events' },
  { method: 'GET', path: '/api/stats/sessions/:id/known-words-timeline' },
  { method: 'GET', path: '/api/stats/vocabulary/:id/detail' },
  { method: 'GET', path: '/api/stats/kanji/:id/detail' },
  { method: 'GET', path: '/api/stats/episode/:id/detail' },
  { method: 'GET', path: '/api/stats/media/:id' },
  { method: 'GET', path: '/api/stats/media/:id/cover' },
  { method: 'GET', path: '/api/stats/media/:id/known-words-summary' },
  { method: 'GET', path: '/api/stats/anime/:id' },
  { method: 'GET', path: '/api/stats/anime/:id/words' },
  { method: 'GET', path: '/api/stats/anime/:id/rollups' },
  { method: 'GET', path: '/api/stats/anime/:id/cover' },
  { method: 'GET', path: '/api/stats/anime/:id/known-words-summary' },
  { method: 'DELETE', path: '/api/stats/sessions/:id' },
  { method: 'DELETE', path: '/api/stats/media/:id' },
  { method: 'DELETE', path: '/api/stats/anime/:id' },
  { method: 'DELETE', path: '/api/stats/anime/merge-recommendations/:id' },
  { method: 'PATCH', path: '/api/stats/media/:id/watched', body: { watched: true } },
  { method: 'PATCH', path: '/api/stats/media/:id/anime', body: { animeId: 7 } },
  { method: 'PATCH', path: '/api/stats/anime/:id/anilist', body: { anilistId: 21858 } },
  { method: 'PATCH', path: '/api/stats/anime/:id/tmdb', body: { tmdbId: 12, tmdbType: 'tv' } },
  { method: 'POST', path: '/api/stats/anime/:id/merge', body: { sourceAnimeIds: [8] } },
  { method: 'PUT', path: '/api/stats/anime/:id/group', body: { mode: 'standalone' } },
  { method: 'POST', path: '/api/stats/anki/browse?noteId=:id' },
];

describe('stats server API routes', () => {
  it('rejects untrusted mutation requests before merging anime', async () => {
    let merges = 0;
    const app = createStatsApp(
      createMockTracker({
        mergeAnime: async () => {
          merges += 1;
          return { survivingAnimeId: 1, mergedAnimeIds: [2], movedVideos: 1 };
        },
      }),
    );
    const rejectedHeaders: Record<string, string>[] = [
      { Origin: 'https://attacker.example', 'Content-Type': 'text/plain' },
      { Origin: 'https://attacker.example', 'Content-Type': 'application/json' },
      { Origin: 'null', 'Content-Type': 'application/json' },
      { Origin: 'http://localhost:4321', 'Content-Type': 'application/json' },
      { Origin: 'http://localhost/', 'Content-Type': 'application/json' },
      { 'Sec-Fetch-Site': 'cross-site', 'Content-Type': 'application/json' },
      { Host: 'attacker.example', 'Content-Type': 'application/json' },
    ];
    for (const headers of rejectedHeaders) {
      const response = await app.request('/api/stats/anime/1/merge', {
        method: 'POST',
        headers,
        body: JSON.stringify({ sourceAnimeIds: [2] }),
      });
      assert.equal(response.status, 403, JSON.stringify(headers));
    }
    assert.equal(merges, 0);
    for (const origin of [undefined, 'http://localhost']) {
      const headers = new Headers({ 'Content-Type': 'application/json; charset=utf-8' });
      if (origin) headers.set('Origin', origin);
      const response = await app.request('/api/stats/anime/1/merge', {
        method: 'POST',
        headers,
        body: JSON.stringify({ sourceAnimeIds: [2] }),
      });
      assert.equal(response.status, 200);
    }
    assert.equal(merges, 2);
  });

  it('requires JSON for mutation bodies and preserves bodyless deletion', async () => {
    let deletions = 0;
    const app = createStatsApp(
      createMockTracker({
        deleteSession: async () => {
          deletions += 1;
        },
      }),
    );
    const invalid = await app.request('/api/stats/sessions/1', {
      method: 'DELETE',
      body: '{}',
    });
    assert.equal(invalid.status, 415);
    assert.equal(deletions, 0);
    const valid = await app.request('/api/stats/sessions/1', { method: 'DELETE' });
    assert.equal(valid.status, 200);
    assert.equal(deletions, 1);
    const rebound = await app.request('http://attacker.example/api/stats/sessions/1', {
      method: 'DELETE',
      headers: { Origin: 'http://attacker.example' },
    });
    assert.equal(rebound.status, 403);
    assert.equal(deletions, 1);
  });

  it('GET /api/stats/overview returns overview data', async () => {
    const app = createStatsApp(createMockTracker());
    const res = await app.request('/api/stats/overview');
    assert.equal(res.status, 200);
    assert.equal(res.headers.get('access-control-allow-origin'), null);
    const body = await res.json();
    assert.ok(body.sessions);
    assert.ok(body.rollups);
    assert.ok(body.hints);
    assert.equal(body.hints.totalSessions, 5);
    assert.equal(body.hints.activeSessions, 1);
    assert.equal(body.hints.episodesToday, 2);
    assert.equal(body.hints.activeAnimeCount, 3);
    assert.equal(body.hints.totalEpisodesWatched, 0);
    assert.equal(body.hints.totalAnimeCompleted, 0);
    assert.equal(body.hints.totalActiveMin, 120);
    assert.equal(body.hints.activeDays, 7);
    assert.equal(body.hints.totalTokensSeen, 80);
    assert.equal(body.hints.totalYomitanLookupCount, 5);
  });

  it('GET /api/stats/sentences/search resolves headword candidates by default', async () => {
    const seen: Array<{
      query: string;
      limit: number;
      options: unknown;
    }> = [];
    const resolvedTerms: string[] = [];
    const app = createStatsApp(
      createMockTracker({
        searchSubtitleSentences: async (query: string, limit: number, options: unknown) => {
          seen.push({ query, limit, options });
          return [];
        },
      }),
      {
        resolveSentenceSearchHeadwords: async (term: string) => {
          resolvedTerms.push(term);
          return term === '知らない' ? ['知る'] : [];
        },
      },
    );

    const res = await app.request(
      '/api/stats/sentences/search?q=%E7%9F%A5%E3%82%89%E3%81%AA%E3%81%84&limit=12',
    );

    assert.equal(res.status, 200);
    assert.deepEqual(resolvedTerms, ['知らない']);
    assert.deepEqual(seen, [
      {
        query: '知らない',
        limit: 12,
        options: { headwordTerms: [{ term: '知らない', headwords: ['知る'] }] },
      },
    ]);
  });

  for (const { name, cache, knownWordsSeen } of KNOWN_WORD_CACHES) {
    it(`GET /api/stats/sessions enriches known-word metrics from ${name}`, async () => {
      await withTempDir(async (dir) => {
        const cachePath = path.join(dir, 'known-words.json');
        fs.writeFileSync(cachePath, JSON.stringify(cache));
        const app = createStatsApp(
          createMockTracker({
            getSessionWordsByLine: async (sessionId: number) =>
              sessionId === 1
                ? [
                    { lineIndex: 1, ...seenWord('する', 2) },
                    { lineIndex: 2, ...seenWord('未知', 1) },
                  ]
                : [],
          }),
          { knownWordCachePath: cachePath },
        );

        const res = await app.request('/api/stats/sessions?limit=5');
        assert.equal(res.status, 200);
        const [first] = await res.json();
        assert.equal(first.wordsSeen, 3);
        assert.equal(first.knownWordsSeen, knownWordsSeen);
        assert.equal(first.knownWordRate, knownWordsSeen > 0 ? 66.7 : null);
      });
    });
  }

  it('session word totals need no known-word data, and fall back to raw tokens', async () => {
    const app = createStatsApp(
      createMockTracker({
        getSessionSummaries: async () => [
          SESSION_SUMMARIES[0]!,
          { ...SESSION_SUMMARIES[0]!, sessionId: 2 },
        ],
        getSessionWordsByLine: async (sessionId: number) =>
          sessionId === 1 ? [{ lineIndex: 1, ...seenWord('猫', 3) }] : [],
      }),
    );
    const res = await app.request('/api/stats/sessions?limit=5');
    const sessions: Array<{ wordsSeen: number; knownWordRate: number | null }> = await res.json();
    assert.deepEqual(
      sessions.map(({ wordsSeen, knownWordRate }) => ({ wordsSeen, knownWordRate })),
      [
        { wordsSeen: 3, knownWordRate: null },
        { wordsSeen: 80, knownWordRate: null },
      ],
    );
  });

  it('the overview known-word total matches the vocabulary summary', async () => {
    await withTempDir(async (dir) => {
      const cachePath = path.join(dir, 'known-words.json');
      fs.writeFileSync(cachePath, JSON.stringify(KNOWN_WORD_CACHES[0]!.cache));
      const app = createStatsApp(createMockTracker(), { knownWordCachePath: cachePath });
      const res = await app.request('/api/stats/known-words-summary');
      assert.deepEqual(await res.json(), {
        totalUniqueWords: 500,
        knownWordCount: 250,
        totalWordsSeen: 9000,
        knownWordsSeen: 4500,
      });
    });
  });

  it('title summaries count forms of one word once and honor the match mode', async () => {
    await withTempDir(async (dir) => {
      const cachePath = path.join(dir, 'known-words.json');
      fs.writeFileSync(
        cachePath,
        JSON.stringify({ version: 1, refreshedAtMs: 1, scope: 'deck:test', words: ['食べた'] }),
      );
      const summaryFor = async (matchMode: 'headword' | 'surface') => {
        const app = createStatsApp(
          createMockTracker({
            getCountableWords: async () => [
              { ...seenWord('食べる', 3), surface: '食べた' },
              { ...seenWord('食べる', 1), surface: '食べて' },
              seenWord('猫', 6),
            ],
          }),
          {
            knownWordCachePath: cachePath,
            getAnkiConnectConfig: () => ({ knownWords: { matchMode } }),
          },
        );
        return (await app.request('/api/stats/anime/1/known-words-summary')).json();
      };
      const totals = { totalUniqueWords: 2, totalWordsSeen: 10 };
      assert.deepEqual(await summaryFor('surface'), {
        ...totals,
        knownWordCount: 1,
        knownWordsSeen: 3,
      });
      assert.deepEqual(await summaryFor('headword'), {
        ...totals,
        knownWordCount: 0,
        knownWordsSeen: 0,
      });
    });
  });

  it('GET /api/stats/sessions/:id/events forwards event type filters to the tracker', async () => {
    let seenSessionId = 0;
    let seenLimit = 0;
    let seenTypes: number[] | undefined;
    const app = createStatsApp(
      createMockTracker({
        getSessionEvents: async (sessionId: number, limit?: number, eventTypes?: number[]) => {
          seenSessionId = sessionId;
          seenLimit = limit ?? 0;
          seenTypes = eventTypes;
          return [];
        },
      }),
    );

    const res = await app.request('/api/stats/sessions/7/events?limit=12&types=4,5,9');
    assert.equal(res.status, 200);
    assert.equal(seenSessionId, 7);
    assert.equal(seenLimit, 12);
    assert.deepEqual(seenTypes, [4, 5, 9]);
  });

  it('GET /api/stats/sessions/:id/timeline requests the full session when no limit is provided', async () => {
    let seenSessionId = 0;
    let seenLimit: number | undefined;
    const app = createStatsApp(
      createMockTracker({
        getSessionTimeline: async (sessionId: number, limit?: number) => {
          seenSessionId = sessionId;
          seenLimit = limit;
          return [];
        },
      }),
    );

    const res = await app.request('/api/stats/sessions/7/timeline');
    assert.equal(res.status, 200);
    assert.equal(seenSessionId, 7);
    assert.equal(seenLimit, undefined);
  });

  it('GET /api/stats/sessions/:id/known-words-timeline preserves line positions and counts filtered totals', async () => {
    await withTempDir(async (dir) => {
      const cachePath = path.join(dir, 'known-words.json');
      fs.writeFileSync(
        cachePath,
        JSON.stringify({
          version: 1,
          refreshedAtMs: 1,
          scope: 'deck:test',
          words: ['知る', '猫'],
        }),
      );

      const app = createStatsApp(
        createMockTracker({
          getSessionWordsByLine: async () => [
            { lineIndex: 1, ...seenWord('知る', 2) },
            { lineIndex: 3, ...seenWord('猫', 1) },
            { lineIndex: 3, ...seenWord('見る', 4) },
          ],
        }),
        { knownWordCachePath: cachePath },
      );

      const res = await app.request('/api/stats/sessions/1/known-words-timeline');
      assert.equal(res.status, 200);
      assert.deepEqual(await res.json(), [
        { linesSeen: 0, knownWordsSeen: 0, totalWordsSeen: 0 },
        { linesSeen: 1, knownWordsSeen: 2, totalWordsSeen: 2 },
        { linesSeen: 2, knownWordsSeen: 2, totalWordsSeen: 2 },
        { linesSeen: 3, knownWordsSeen: 3, totalWordsSeen: 7 },
      ]);
    });
  });

  for (const { path: requestPath, method, expectedArgs } of CLAMPED_QUERIES) {
    it(`GET ${requestPath} passes a bounded integer limit to ${method}`, async () => {
      let seenArgs: unknown[] = [];
      const app = createStatsApp(
        createMockTracker({
          [method]: async (...args: unknown[]) => {
            seenArgs = args;
            return [];
          },
        }),
      );

      const res = await app.request(requestPath);
      assert.equal(res.status, 200);
      assert.deepEqual(seenArgs, expectedArgs);
    });
  }

  it('GET /api/stats/vocabulary passes excludePos to tracker', async () => {
    let seenArgs: unknown[] = [];
    const app = createStatsApp(
      createMockTracker({
        getVocabularyStats: async (...args: unknown[]) => {
          seenArgs = args;
          return VOCABULARY_STATS;
        },
      }),
    );

    const res = await app.request(
      '/api/stats/vocabulary?excludePos=particle,%20auxiliary,%20,%20noun%20',
    );
    assert.equal(res.status, 200);
    assert.deepEqual(seenArgs, [100, ['particle', 'auxiliary', 'noun']]);
  });

  for (const { query, expectedArgs } of TRENDS_DASHBOARD_QUERIES) {
    it(`GET /api/stats/trends/dashboard?${query} requests ${JSON.stringify(expectedArgs)}`, async () => {
      let seenArgs: unknown[] = [];
      const app = createStatsApp(
        createMockTracker({
          getTrendsDashboard: async (...args: unknown[]) => {
            seenArgs = args;
            return TRENDS_DASHBOARD;
          },
        }),
      );

      const res = await app.request(`/api/stats/trends/dashboard?${query}`);
      assert.equal(res.status, 200);
      assert.deepEqual(seenArgs, expectedArgs);
    });
  }

  it('GET /api/stats/vocabulary/words passes a parsed query and ignores unknown values', async () => {
    const seenQueries: unknown[] = [];
    const app = createStatsApp(
      createMockTracker({
        getDictionaryWords: async (_knownWords: unknown, query: unknown) => {
          seenQueries.push(query);
          return { rows: [], total: 0, maxSeen: 0 };
        },
      }),
    );

    await app.request(
      '/api/stats/vocabulary/words?search=%20%E7%8C%AB%20&sort=rank&order=asc&hideKnown=true&hideNames=true&pos=verb&maxRank=10000&minTitles=2&limit=25&offset=50',
    );
    await app.request('/api/stats/vocabulary/words?sort=bogus&pos=bogus&maxRank=-1&limit=99999');

    assert.deepEqual(seenQueries, [
      {
        search: '猫',
        sort: 'rank',
        descending: false,
        hideKnown: true,
        hideNames: true,
        hideKana: false,
        partOfSpeech: 'verb',
        maxRank: 10000,
        minTitles: 2,
        limit: 25,
        offset: 50,
      },
      {
        search: undefined,
        sort: 'seen',
        descending: true,
        hideKnown: false,
        hideNames: false,
        hideKana: false,
        partOfSpeech: undefined,
        maxRank: undefined,
        minTitles: undefined,
        limit: 200,
        offset: 0,
      },
    ]);
  });

  it('GET /api/stats/sessions narrows to a valid day range and ignores a reversed one', async () => {
    const seenRanges: unknown[] = [];
    const app = createStatsApp(
      createMockTracker({
        getSessionSummaries: async (_limit?: number, dayRange?: unknown) => {
          seenRanges.push(dayRange);
          return SESSION_SUMMARIES;
        },
      }),
    );

    await app.request('/api/stats/sessions?limit=500&fromDay=20000&toDay=20006');
    await app.request('/api/stats/sessions?fromDay=20006&toDay=20000');

    assert.deepEqual(seenRanges, [{ startDay: 20000, endDay: 20006 }, undefined]);
  });

  it('GET /api/stats/vocabulary/occurrences returns recent occurrence rows for a word', async () => {
    let seenArgs: unknown[] = [];
    const app = createStatsApp(
      createMockTracker({
        getWordOccurrences: async (...args: unknown[]) => {
          seenArgs = args;
          return OCCURRENCES;
        },
      }),
    );

    const res = await app.request(
      '/api/stats/vocabulary/occurrences?headword=%E7%8C%AB&word=%E7%8C%AB&reading=%E3%81%AD%E3%81%93&limit=999999&offset=25',
    );
    assert.equal(res.status, 200);
    const body = await res.json();
    assert.ok(Array.isArray(body));
    assert.equal(body[0].animeTitle, 'Little Witch Academia');
    assert.deepEqual(seenArgs, ['猫', '猫', 'ねこ', 500, 25, 'exact']);
  });

  it('GET /api/stats/kanji/occurrences returns recent occurrence rows for a kanji', async () => {
    let seenArgs: unknown[] = [];
    const app = createStatsApp(
      createMockTracker({
        getKanjiOccurrences: async (...args: unknown[]) => {
          seenArgs = args;
          return OCCURRENCES;
        },
      }),
    );

    const res = await app.request(
      '/api/stats/kanji/occurrences?kanji=%E6%97%A5&limit=999999&offset=10',
    );
    assert.equal(res.status, 200);
    const body = await res.json();
    assert.ok(Array.isArray(body));
    assert.equal(body[0].occurrenceCount, 2);
    assert.deepEqual(seenArgs, ['日', 500, 10]);
  });

  it('GET /api/stats/vocabulary/occurrences rejects missing required params', async () => {
    const app = createStatsApp(createMockTracker());
    const res = await app.request('/api/stats/vocabulary/occurrences?headword=%E7%8C%AB');
    assert.equal(res.status, 400);
  });

  it('GET /api/stats/vocabulary/occurrences finds all forms of legacy words missing text', async () => {
    const seenHeadwords: unknown[] = [];
    const app = createStatsApp(
      createMockTracker({
        getWordOccurrences: async (...args: unknown[]) => {
          seenHeadwords.push(args[0]);
          return OCCURRENCES;
        },
      }),
    );
    const request = (params: string) =>
      app.request(`/api/stats/vocabulary/occurrences?forms=word&${params}`);

    assert.equal((await request('headword=&word=%E7%8C%AB&reading=')).status, 200);
    assert.equal((await request('headword=%E7%8A%AC&word=&reading=')).status, 200);
    assert.equal((await request('headword=&word=&reading=%E3%81%AD%E3%81%93')).status, 200);
    assert.deepEqual(seenHeadwords, ['猫', '犬', 'ねこ']);

    assert.equal((await request('headword=%20&word=&reading=')).status, 400);
  });

  it('GET /api/stats/vocabulary/occurrences needs a headword and form for an exact lookup', async () => {
    const app = createStatsApp(createMockTracker());
    const res = await app.request('/api/stats/vocabulary/occurrences?headword=&word=%E7%8C%AB');
    assert.equal(res.status, 400);
  });

  it('PUT /api/stats/excluded-words replaces tracker exclusion rows', async () => {
    let seenWords: unknown = null;
    const app = createStatsApp(
      createMockTracker({
        replaceStatsExcludedWords: async (words: unknown) => {
          seenWords = words;
        },
      }),
    );

    const res = await app.request('/api/stats/excluded-words', {
      method: 'PUT',
      headers: JSON_HEADERS,
      body: JSON.stringify({
        words: [
          { headword: '猫', word: '猫', reading: 'ねこ' },
          { headword: 'する', word: 'する', reading: 'する' },
        ],
      }),
    });

    assert.equal(res.status, 200);
    assert.deepEqual(await res.json(), { ok: true });
    assert.deepEqual(seenWords, [
      { headword: '猫', word: '猫', reading: 'ねこ' },
      { headword: 'する', word: 'する', reading: 'する' },
    ]);
  });

  it('PUT /api/stats/excluded-words rejects malformed rows', async () => {
    const app = createStatsApp(createMockTracker());

    const res = await app.request('/api/stats/excluded-words', {
      method: 'PUT',
      headers: JSON_HEADERS,
      body: JSON.stringify({ words: [{ headword: '猫', word: 7, reading: 'ねこ' }] }),
    });

    assert.equal(res.status, 400);
  });

  it('POST /api/stats/maintenance/duplicate-lines forwards the window and dry-run flag', async () => {
    let seenOptions: unknown = null;
    const summary = {
      dryRun: true,
      lookbackDays: 30,
      scannedLines: 900,
      burstGroups: 2,
      removedLines: 180,
      removedWordOccurrences: 540,
      removedKanjiOccurrences: 120,
      samples: [],
    };
    const app = createStatsApp(
      createMockTracker({
        cleanupDuplicateSubtitleLines: async (options: unknown) => {
          seenOptions = options;
          return summary;
        },
      }),
    );

    const res = await app.request('/api/stats/maintenance/duplicate-lines', {
      method: 'POST',
      headers: JSON_HEADERS,
      body: JSON.stringify({ dryRun: true, lookbackDays: 30 }),
    });

    assert.equal(res.status, 200);
    assert.deepEqual(await res.json(), summary);
    assert.deepEqual(seenOptions, { dryRun: true, lookbackDays: 30 });
  });

  it('POST /api/stats/maintenance/duplicate-lines rejects cross-origin simple requests', async () => {
    let cleanupCalls = 0;
    const app = createStatsApp(
      createMockTracker({
        cleanupDuplicateSubtitleLines: async () => {
          cleanupCalls += 1;
          throw new Error('cleanup must not run');
        },
      }),
    );

    const res = await app.request('/api/stats/maintenance/duplicate-lines', {
      method: 'POST',
      headers: {
        'Content-Type': 'text/plain',
        Origin: 'https://attacker.example',
      },
      body: JSON.stringify({ dryRun: false, lookbackDays: null }),
    });

    assert.equal(res.status, 403);
    assert.equal(cleanupCalls, 0);
  });

  // `expected: null` means the body is rejected with 400 before cleanup runs.
  for (const { name, body, expected } of [
    {
      name: 'floors a fractional multi-day window',
      body: '{"dryRun":true,"lookbackDays":1.5}',
      expected: { dryRun: true, lookbackDays: 1 },
    },
    {
      name: 'accepts an explicit empty object for all history',
      body: '{}',
      expected: { dryRun: false, lookbackDays: null },
    },
    {
      name: 'rejects a window shorter than a day',
      body: '{"dryRun":true,"lookbackDays":0.5}',
      expected: null,
    },
    { name: 'rejects a missing body', body: undefined, expected: null },
    { name: 'rejects malformed JSON', body: '{', expected: null },
    { name: 'rejects JSON null', body: 'null', expected: null },
    { name: 'rejects a JSON array', body: '[]', expected: null },
  ]) {
    it(`POST /api/stats/maintenance/duplicate-lines ${name}`, async () => {
      const seenOptions: unknown[] = [];
      const app = createStatsApp(
        createMockTracker({
          cleanupDuplicateSubtitleLines: async (options: {
            dryRun: boolean;
            lookbackDays: number | null;
          }) => {
            seenOptions.push(options);
            return {
              ...options,
              scannedLines: 0,
              burstGroups: 0,
              removedLines: 0,
              removedWordOccurrences: 0,
              removedKanjiOccurrences: 0,
              samples: [],
            };
          },
        }),
      );

      const res = await app.request('/api/stats/maintenance/duplicate-lines', {
        method: 'POST',
        headers: JSON_HEADERS,
        body,
      });

      assert.equal(res.status, expected ? 200 : 400);
      assert.deepEqual(seenOptions, expected ? [expected] : []);
    });
  }

  it('DELETE /api/stats/anime/merge-recommendations/:id dismisses a pending pair', async () => {
    let dismissedId: number | null = null;
    const app = createStatsApp(
      createMockTracker({
        dismissAnimeMergeRecommendation: async (recommendationId: number) => {
          dismissedId = recommendationId;
          return true;
        },
      }),
    );

    const res = await app.request('/api/stats/anime/merge-recommendations/4', {
      method: 'DELETE',
    });

    assert.equal(res.status, 200);
    assert.equal(dismissedId, 4);
    assert.deepEqual(await res.json(), { ok: true });
  });

  it('DELETE /api/stats/anime/merge-recommendations/:id reports missing recommendations', async () => {
    const app = createStatsApp(
      createMockTracker({
        dismissAnimeMergeRecommendation: async () => false,
      }),
    );

    const res = await app.request('/api/stats/anime/merge-recommendations/99', {
      method: 'DELETE',
    });

    assert.equal(res.status, 404);
  });

  it('GET /api/stats/anime/:animeId returns anime detail with episodes', async () => {
    const app = createStatsApp(createMockTracker());
    const res = await app.request('/api/stats/anime/1');
    assert.equal(res.status, 200);
    const body = await res.json();
    assert.ok(body.detail);
    assert.equal(body.detail.canonicalTitle, 'Little Witch Academia');
    assert.ok(Array.isArray(body.episodes));
    assert.equal(body.episodes[0].videoId, 1);
  });

  it('GET /api/stats/anime/:animeId returns 404 for missing anime', async () => {
    const app = createStatsApp(createMockTracker());
    const res = await app.request('/api/stats/anime/99999');
    assert.equal(res.status, 404);
  });

  it('PATCH /api/stats/anime/:animeId/anilist accepts only positive integer AniList ids', async () => {
    const assignments: Array<{ animeId: number; body: unknown }> = [];
    const app = createStatsApp(
      createMockTracker({
        reassignAnimeAnilist: async (animeId: number, body: unknown) => {
          assignments.push({ animeId, body });
        },
      }),
    );

    for (const anilistId of [-1, 0, 1.5, 9_007_199_254_740_992, '12', true, undefined]) {
      const res = await app.request('/api/stats/anime/1/anilist', {
        method: 'PATCH',
        headers: JSON_HEADERS,
        body: JSON.stringify({ anilistId }),
      });
      assert.equal(res.status, 400, `accepted invalid AniList id: ${String(anilistId)}`);
    }
    for (const extra of [
      { coverUrl: 'http://127.0.0.1/' },
      { coverUrl: 'https://s4.anilist.co.example.com/' },
      { coverUrl: 1 },
      { titleEnglish: {} },
      { episodesTotal: -1 },
    ]) {
      const response = await app.request('/api/stats/anime/1/anilist', {
        method: 'PATCH',
        headers: JSON_HEADERS,
        body: JSON.stringify({ anilistId: 42, ...extra }),
      });
      assert.equal(response.status, 400);
    }
    assert.deepEqual(assignments, []);

    const body = { anilistId: 21_802, titleRomaji: 'Little Witch Academia' };
    const res = await app.request('/api/stats/anime/1/anilist', {
      method: 'PATCH',
      headers: JSON_HEADERS,
      body: JSON.stringify(body),
    });
    assert.equal(res.status, 200);
    assert.deepEqual(assignments, [{ animeId: 1, body }]);
  });

  it('GET /api/stats/anime/:animeId/cover returns revalidated cover art', async () => {
    const app = createStatsApp(createMockTracker());
    const res = await app.request('/api/stats/anime/1/cover');
    assert.equal(res.status, 200);
    assert.equal(res.headers.get('content-type'), 'image/jpeg');
    assert.equal(res.headers.get('cache-control'), 'no-cache');
    assert.equal(res.headers.get('x-content-type-options'), 'nosniff');
    assert.ok(res.headers.get('etag'));
  });

  it('coalesces concurrent cover backfills across batch and single requests', async () => {
    let calls = 0;
    let release!: () => void;
    const wait = new Promise<void>((resolve) => {
      release = resolve;
    });
    const app = createStatsApp(
      createMockTracker({
        getAnimeCoverArt: async () => ({ ...animeCoverArt(JPEG_BYTES), coverUrl: 'local:poster' }),
        ensureAnimeCoverArt: async () => {
          calls++;
          await wait;
          return true;
        },
      }),
    );
    try {
      await app.request('/api/stats/anime/1/cover');
      await app.request('/api/stats/covers', {
        method: 'POST',
        headers: JSON_HEADERS,
        body: JSON.stringify({ animeIds: [1] }),
      });
      assert.equal(calls, 1);
    } finally {
      release();
    }
  });

  it('GET /api/stats/anime/:animeId/cover answers 304 for a matching ETag', async () => {
    const app = createStatsApp(createMockTracker());
    const first = await app.request('/api/stats/anime/1/cover');
    const etag = first.headers.get('etag');
    assert.ok(etag);

    const cached = await app.request('/api/stats/anime/1/cover', {
      headers: { 'If-None-Match': `W/${etag}, "other"` },
    });
    assert.equal(cached.status, 304);
    assert.equal(cached.headers.get('etag'), etag);
  });

  it('GET /api/stats/anime/:animeId/cover resends art when the ETag no longer matches', async () => {
    // A relinked AniList entry swaps the bytes behind the same cover URL.
    let coverBlob = JPEG_BYTES;
    const app = createStatsApp(
      createMockTracker({ getAnimeCoverArt: async () => animeCoverArt(coverBlob) }),
    );
    const first = await app.request('/api/stats/anime/1/cover');
    const staleEtag = first.headers.get('etag');
    assert.ok(staleEtag);

    coverBlob = PNG_BYTES;
    const res = await app.request('/api/stats/anime/1/cover', {
      headers: { 'If-None-Match': staleEtag },
    });
    assert.equal(res.status, 200);
    assert.equal(res.headers.get('content-type'), 'image/png');
    assert.notEqual(res.headers.get('etag'), staleEtag);
  });

  it('GET /api/stats/anime/:animeId/cover serves detected cover MIME type', async () => {
    const app = createStatsApp(
      createMockTracker({ getAnimeCoverArt: async () => animeCoverArt(PNG_BYTES) }),
    );
    const res = await app.request('/api/stats/anime/1/cover');
    assert.equal(res.status, 200);
    assert.equal(res.headers.get('content-type'), 'image/png');
  });

  it('GET /api/stats/anime/:animeId/cover returns 404 for missing anime', async () => {
    const app = createStatsApp(createMockTracker());
    const res = await app.request('/api/stats/anime/99999/cover');
    assert.equal(res.status, 404);
  });

  it('GET /api/stats/anime/:animeId/cover fetches missing art before serving', async () => {
    let fetched = false;
    const app = createStatsApp(
      createMockTracker({
        getAnimeCoverArt: async () => (fetched ? animeCoverArt(JPEG_BYTES) : null),
        ensureAnimeCoverArt: async () => {
          fetched = true;
          return true;
        },
      }),
    );

    const res = await app.request('/api/stats/anime/1/cover');
    assert.equal(res.status, 200);
    assert.equal(res.headers.get('content-type'), 'image/jpeg');
  });

  it('POST /api/stats/covers batches stored cover art and backfills missing anime art in the background', async () => {
    let ensureCoverArtCalls = 0;
    const ensureAnimeCoverArtCalls: number[] = [];
    const app = createStatsApp(
      createMockTracker({
        getCoverArt: async (videoId: number) =>
          videoId === 7
            ? {
                videoId,
                anilistId: null,
                coverUrl: null,
                coverBlob: PNG_BYTES,
                titleRomaji: null,
                titleEnglish: null,
                episodesTotal: null,
                fetchedAtMs: Date.now(),
              }
            : null,
        ensureCoverArt: async () => {
          ensureCoverArtCalls += 1;
          return true;
        },
        ensureAnimeCoverArt: async (animeId: number) => {
          ensureAnimeCoverArtCalls.push(animeId);
          return false;
        },
      }),
    );

    const res = await app.request('/api/stats/covers', {
      method: 'POST',
      headers: JSON_HEADERS,
      body: JSON.stringify({ animeIds: [1, 99999], videoIds: [7, 99999] }),
    });

    assert.equal(res.status, 200);
    assert.deepEqual(await res.json(), {
      anime: {
        1: {
          contentType: 'image/jpeg',
          dataUrl: 'data:image/jpeg;base64,/9j/2Q==',
        },
        99999: null,
      },
      media: {
        7: {
          contentType: 'image/png',
          dataUrl: 'data:image/png;base64,iVBORw0KGgo=',
        },
        99999: null,
      },
    });
    assert.equal(ensureCoverArtCalls, 0);
    assert.deepEqual(ensureAnimeCoverArtCalls, [99999]);
  });

  it('POST /api/stats/covers limits concurrent missing anime cover backfills', async () => {
    let activeBackfills = 0;
    let maxActiveBackfills = 0;
    const pendingBackfills: Array<() => void> = [];
    const app = createStatsApp(
      createMockTracker({
        getAnimeCoverArt: async () => null,
        ensureAnimeCoverArt: async () => {
          activeBackfills += 1;
          maxActiveBackfills = Math.max(maxActiveBackfills, activeBackfills);
          await new Promise<void>((resolve) => {
            pendingBackfills.push(resolve);
          });
          activeBackfills -= 1;
          return false;
        },
      }),
    );

    const res = await app.request('/api/stats/covers', {
      method: 'POST',
      headers: JSON_HEADERS,
      body: JSON.stringify({ animeIds: [101, 102, 103, 104, 105] }),
    });

    assert.equal(res.status, 200);
    assert.equal(maxActiveBackfills, 3);
    for (const resolveBackfill of pendingBackfills) {
      resolveBackfill();
    }
  });

  for (const route of ID_ROUTES) {
    it(`${route.method} ${route.path} rejects malformed ids before calling dependencies`, async () => {
      const dependencyCalls: string[] = [];
      const app = createStatsApp(createRecordingTracker(dependencyCalls));
      await withFetch(
        async () => {
          dependencyCalls.push('fetch');
          return new Response('{}', { status: 200 });
        },
        async () => {
          for (const id of MALFORMED_IDS) {
            const res = await app.request(route.path.replace(':id', id), {
              method: route.method,
              ...(route.body === undefined
                ? {}
                : { headers: JSON_HEADERS, body: JSON.stringify(route.body) }),
            });
            assert.equal(res.status, 400, `accepted malformed id: ${id}`);
          }
        },
      );
      assert.deepEqual(dependencyCalls, []);
    });
  }

  it('JSON id lists reject malformed members before side effects', async () => {
    const dependencyCalls: string[] = [];
    const app = createStatsApp(createRecordingTracker(dependencyCalls));
    const request = async (path: string, body: string, method = 'POST'): Promise<Response> =>
      await app.request(path, { method, headers: JSON_HEADERS, body });

    const statuses = await withFetch(
      async () => {
        dependencyCalls.push('fetch');
        return new Response('{}', { status: 200 });
      },
      async () =>
        (
          await Promise.all([
            request('/api/stats/sessions', '{"sessionIds":[4,1.9,7]}', 'DELETE'),
            request('/api/stats/sessions', '{"sessionIds":[1.5,1e309,9007199254740992]}', 'DELETE'),
            request('/api/stats/anime/7/merge', '{"sourceAnimeIds":[8,"9"]}'),
            request('/api/stats/covers', '{"animeIds":[1,1.9]}'),
            request('/api/stats/anki/notesInfo', '{"noteIds":[1,1.9]}'),
          ])
        ).map((response) => response.status),
    );

    assert.deepEqual(statuses, [400, 400, 400, 400, 400]);
    assert.deepEqual(dependencyCalls, []);
  });

  it('GET /api/stats/anime/:animeId/words returns top words for an anime', async () => {
    let seenArgs: unknown[] = [];
    const app = createStatsApp(
      createMockTracker({
        getAnimeWords: async (...args: unknown[]) => {
          seenArgs = args;
          return ANIME_WORDS;
        },
      }),
    );

    const res = await app.request('/api/stats/anime/1/words?limit=25');
    assert.equal(res.status, 200);
    const body = await res.json();
    assert.ok(Array.isArray(body));
    assert.equal(body[0].headword, '魔法');
    assert.deepEqual(seenArgs, [1, 25]);
  });

  it('GET /api/stats/anime/:animeId/rollups returns daily rollups for an anime', async () => {
    let seenArgs: unknown[] = [];
    const app = createStatsApp(
      createMockTracker({
        getAnimeDailyRollups: async (...args: unknown[]) => {
          seenArgs = args;
          return DAILY_ROLLUPS;
        },
      }),
    );

    const res = await app.request('/api/stats/anime/1/rollups?limit=30');
    assert.equal(res.status, 200);
    const body = await res.json();
    assert.ok(Array.isArray(body));
    assert.equal(body[0].totalSessions, 1);
    assert.deepEqual(seenArgs, [1, 30]);
  });

  it('GET /api/stats/vocabulary/:wordId/detail returns word detail', async () => {
    const app = createStatsApp(createMockTracker());
    const res = await app.request('/api/stats/vocabulary/1/detail');
    assert.equal(res.status, 200);
    const body = await res.json();
    assert.ok(body.detail);
    assert.equal(body.detail.headword, '猫');
    assert.equal(body.detail.wordId, 1);
    assert.ok(Array.isArray(body.animeAppearances));
    assert.equal(body.animeAppearances[0].animeTitle, 'Little Witch Academia');
    assert.ok(Array.isArray(body.similarWords));
    assert.equal(body.similarWords[0].headword, '猫耳');
  });

  it('GET /api/stats/vocabulary/:wordId/detail returns 404 for missing word', async () => {
    const app = createStatsApp(createMockTracker());
    const res = await app.request('/api/stats/vocabulary/99999/detail');
    assert.equal(res.status, 404);
  });

  it('GET /api/stats/kanji/:kanjiId/detail returns kanji detail', async () => {
    const app = createStatsApp(createMockTracker());
    const res = await app.request('/api/stats/kanji/1/detail');
    assert.equal(res.status, 200);
    const body = await res.json();
    assert.ok(body.detail);
    assert.equal(body.detail.kanji, '日');
    assert.equal(body.detail.kanjiId, 1);
    assert.ok(Array.isArray(body.animeAppearances));
    assert.equal(body.animeAppearances[0].animeTitle, 'Little Witch Academia');
    assert.ok(Array.isArray(body.words));
    assert.equal(body.words[0].headword, '日本');
  });

  it('GET /api/stats/kanji/:kanjiId/detail returns 404 for missing kanji', async () => {
    const app = createStatsApp(createMockTracker());
    const res = await app.request('/api/stats/kanji/99999/detail');
    assert.equal(res.status, 404);
  });

  it('POST /api/stats/mine-card rejects non-positive source timing before media generation', async () => {
    await withMiningEnv({}, async ({ sourcePath }) => {
      const media = fakeMedia({ audio: AUDIO, image: IMAGE });
      const app = createStatsApp(createMockTracker(), {
        createMediaGenerator: media.create,
        ankiConnectConfig: { deck: 'Mining', media: { generateAudio: true, generateImage: true } },
      });

      const { status, body } = await mineCard(app, 'sentence', {
        sourcePath,
        startMs: 953_991,
        endMs: 953_891,
      });

      assert.equal(status, 400, JSON.stringify(body));
      assert.deepEqual(body, { error: 'endMs must be greater than startMs' });
      assert.equal(media.callCount(), 0);
    });
  });

  it('POST /api/stats/mine-card treats a zero media duration cap as unlimited', async () => {
    await withMiningEnv({}, async ({ sourcePath }) => {
      for (const { maxMediaDuration, expectedEnd } of [
        { maxMediaDuration: 0, expectedEnd: 12 },
        { maxMediaDuration: 1, expectedEnd: 11 },
      ]) {
        const media = fakeMedia({ audio: AUDIO });
        const app = createStatsApp(createMockTracker(), {
          addYomitanNote: async () => null,
          createMediaGenerator: media.create,
          ankiConnectConfig: {
            deck: 'Mining',
            media: {
              generateAudio: true,
              generateImage: false,
              audioPadding: 0.25,
              maxMediaDuration,
            },
          },
        });

        const { status } = await mineCard(app, 'word', {
          sourcePath,
          startMs: 10_000,
          endMs: 12_000,
        });

        assert.equal(status, 502);
        const [, start, end, padding] = media.audioCalls.at(-1) ?? [];
        assert.deepEqual({ start, end, padding }, { start: 10, end: expectedEnd, padding: 0.25 });
      }
    });
  });

  it('POST /api/stats/mine-card requires a non-empty word in word mode', async () => {
    await withMiningEnv({}, async ({ sourcePath }) => {
      let yomitanCalls = 0;
      const media = fakeMedia({ audio: AUDIO, image: IMAGE });
      const app = createStatsApp(createMockTracker(), {
        addYomitanNote: async () => {
          yomitanCalls += 1;
          return 777;
        },
        createMediaGenerator: media.create,
        ankiConnectConfig: { media: { generateAudio: true, generateImage: true } },
      });

      const { status } = await mineCard(app, 'word', { sourcePath, word: '   ' });

      assert.equal(status, 400);
      assert.equal(yomitanCalls, 0);
      assert.equal(media.callCount(), 0);
    });
  });

  it('POST /api/stats/mine-card does not start word media without a Yomitan bridge', async () => {
    await withMiningEnv({}, async ({ sourcePath }) => {
      const media = fakeMedia({ audio: AUDIO, image: IMAGE });
      const app = createStatsApp(createMockTracker(), {
        createMediaGenerator: media.create,
        ankiConnectConfig: { media: { generateAudio: true, generateImage: true } },
      });

      const { status } = await mineCard(app, 'word', { sourcePath });

      assert.equal(status, 500);
      assert.equal(media.callCount(), 0);
    });
  });

  // Direct sentence cards resolve their deck: configured deck, then Yomitan's deck, then Default.
  for (const { name, options, expectedDeck } of [
    {
      name: 'falls back to Default deck for empty deck config',
      options: (env: MiningEnv): StatsAppOptions => ({
        ankiConnectConfig: ankiConfig(env, { deck: '', fields: SENTENCE_FIELDS, ...LAPIS }),
      }),
      expectedDeck: 'Default',
    },
    {
      name: 'uses Yomitan deck for direct sentence cards when config deck is empty',
      options: (env: MiningEnv): StatsAppOptions => ({
        getYomitanAnkiDeckName: async () => 'Minecraft',
        ankiConnectConfig: ankiConfig(env, { deck: '', fields: SENTENCE_FIELDS, ...LAPIS }),
      }),
      expectedDeck: 'Minecraft',
    },
    {
      name: 'resolves Anki config at request time',
      options: (env: MiningEnv): StatsAppOptions => ({
        getAnkiConnectConfig: () => ankiConfig(env, { fields: SENTENCE_FIELDS, ...LAPIS }),
      }),
      expectedDeck: 'Mining',
    },
  ]) {
    it(`POST /api/stats/mine-card ${name}`, async () => {
      await withMiningEnv({}, async (env) => {
        const app = createStatsApp(createMockTracker(), options(env));

        const { status, body } = await mineCard(app, 'sentence', {
          sourcePath: env.sourcePath,
          secondaryText: 'I saw a cat',
        });

        assert.equal(status, 200, JSON.stringify(body));
        assert.equal(body.noteId, 12345);
        const note = sentNote(env.requests, 'addNote');
        assert.equal(note.deckName, expectedDeck);
        assert.equal(note.modelName, 'Lapis Morph');
        assert.equal(note.fields.SelectionText, 'I saw a cat');
      });
    });
  }

  it('POST /api/stats/mine-card uses the full sentence as sentence-card expression', async () => {
    await withMiningEnv({}, async (env) => {
      const app = createStatsApp(createMockTracker(), {
        ankiConnectConfig: ankiConfig(env, { fields: SENTENCE_FIELDS, ...LAPIS }),
      });

      const { status, body } = await mineCard(app, 'sentence', {
        sourcePath: env.sourcePath,
        secondaryText: 'I saw a cat',
      });

      assert.equal(status, 200, JSON.stringify(body));
      assert.deepEqual(sentNote(env.requests, 'addNote').fields, {
        Expression: '猫を見た',
        Sentence: '猫を見た',
        SelectionText: 'I saw a cat',
        IsSentenceCard: 'x',
      });
    });
  });

  it('POST /api/stats/mine-card prefers request secondary text over retimed fallback', async () => {
    await withMiningEnv({}, async (env) => {
      let retimedCalls = 0;
      const app = createStatsApp(createMockTracker(), {
        resolveRetimedSecondarySubtitleText: async () => {
          retimedCalls += 1;
          return 'Aligned English subtitle';
        },
        ankiConnectConfig: ankiConfig(env, { fields: SENTENCE_FIELDS, ...LAPIS }),
      });

      const { status, body } = await mineCard(app, 'sentence', {
        sourcePath: env.sourcePath,
        secondaryText: 'Stale stored English subtitle',
      });

      assert.equal(status, 200, JSON.stringify(body));
      assert.equal(
        sentNote(env.requests, 'addNote').fields.SelectionText,
        'Stale stored English subtitle',
      );
      assert.equal(retimedCalls, 0);
    });
  });

  for (const { name, cues, sentence, expected } of [
    {
      name: 'fills selection text from a matching secondary sidecar subtitle',
      cues: [
        ['00:00:00,800 --> 00:00:02,500', 'I saw a cat.'],
        ['00:00:03,000 --> 00:00:04,000', 'Not this line.'],
      ],
      sentence: '猫を見た',
      expected: 'I saw a cat.',
    },
    {
      name: 'does not append the next sidecar cue near a timing boundary',
      cues: [
        ['00:00:00,800 --> 00:00:01,500', "I don't give a damn what family she's from."],
        ['00:00:01,700 --> 00:00:03,000', 'That snobby attitude just pisses me off!'],
      ],
      sentence: '名門か何だか知らねえが',
      expected: "I don't give a damn what family she's from.",
    },
  ]) {
    it(`POST /api/stats/mine-card ${name}`, async () => {
      const srt = cues
        .map(([timing, text], index) => `${index + 1}\n${timing}\n${text}\n`)
        .join('\n');
      await withMiningEnv({ files: { 'episode.en.srt': srt } }, async (env) => {
        const app = createStatsApp(createMockTracker(), {
          ankiConnectConfig: ankiConfig(env, { fields: SENTENCE_FIELDS, ...LAPIS }),
          secondarySubtitleLanguages: ['en'],
        });

        const { status, body } = await mineCard(app, 'sentence', {
          sourcePath: env.sourcePath,
          sentence,
        });

        assert.equal(status, 200, JSON.stringify(body));
        assert.equal(sentNote(env.requests, 'addNote').fields.SelectionText, expected);
      });
    });
  }

  it('POST /api/stats/mine-card adds direct sentence cards before slow media finishes', async () => {
    const addNoteSent = deferred();
    await withMiningEnv(
      { onAnkiRequest: (request) => request.action === 'addNote' && addNoteSent.resolve() },
      async (env) => {
        // Media only finishes once the note exists, so the request deadlocks (and the
        // test times out) if mining ever waits for media before adding the note.
        const app = createStatsApp(createMockTracker(), {
          createMediaGenerator: () => ({
            generateAudio: async () => addNoteSent.promise.then(() => AUDIO),
            generateScreenshot: async () => addNoteSent.promise.then(() => IMAGE),
            generateAnimatedImage: async () => null,
          }),
          ankiConnectConfig: ankiConfig(env, {
            fields: {
              ...SENTENCE_FIELDS,
              audio: 'ExpressionAudio',
              image: 'Picture',
            },
            media: { generateAudio: true, generateImage: true, imageType: 'static' },
            ...LAPIS,
          }),
        });

        const { status, body } = await mineCard(app, 'sentence', {
          sourcePath: env.sourcePath,
          secondaryText: 'I saw a cat',
        });

        assert.equal(status, 200, JSON.stringify(body));
        assert.deepEqual(sentNote(env.requests, 'addNote').tags, ['SubMiner', 'SubMiner::Stats']);
        assert.match(
          sentNote(env.requests, 'updateNoteFields').fields.Picture ?? '',
          /^<img src="subminer_image_\d+_12345\.jpg">$/,
        );
      },
    );
  });

  it('POST /api/stats/mine-card records timing for slow sentence mining phases', async () => {
    await withMiningEnv({}, async (env) => {
      let now = 0;
      const timings: Array<{ mode: string; phase: string; elapsedMs: number; noteId?: number }> =
        [];
      const app = createStatsApp(createMockTracker(), {
        nowMs: () => {
          now += 10;
          return now;
        },
        onMiningTiming: (event) => {
          timings.push(event);
        },
        createMediaGenerator: fakeMedia({ audio: AUDIO, image: IMAGE, animated: IMAGE }).create,
        ankiConnectConfig: ankiConfig(env, {
          tags: ['SubMiner'],
          fields: {
            ...SENTENCE_FIELDS,
            audio: 'ExpressionAudio',
            image: 'Picture',
            miscInfo: 'MiscInfo',
          },
          media: { generateAudio: true, generateImage: true, imageType: 'static' },
          ...LAPIS,
        }),
      });

      const { status, body } = await mineCard(app, 'sentence', {
        sourcePath: env.sourcePath,
        secondaryText: 'I saw a cat',
      });

      assert.equal(status, 200, JSON.stringify(body));
      assert.deepEqual(
        timings.map((entry) => entry.phase),
        [
          'generateAudio',
          'generateScreenshot',
          'addNote',
          'findCards',
          'changeDeck',
          'uploadAudio',
          'uploadImage',
          'updateNoteFields',
        ],
      );
      assert.ok(timings.every((entry) => entry.mode === 'sentence' && entry.elapsedMs >= 0));
      assert.equal(timings.find((entry) => entry.phase === 'addNote')?.noteId, 12345);

      const { fields } = sentNote(env.requests, 'updateNoteFields');
      assert.match(fields.SentenceAudio ?? '', /^\[sound:subminer_audio_\d+_12345\.mp3\]$/);
      assert.match(fields.Picture ?? '', /^<img src="subminer_image_\d+_12345\.jpg">$/);
      assert.equal(fields.ExpressionAudio, undefined);
    });
  });

  it('POST /api/stats/mine-card only writes selection text for sentence cards', async () => {
    await withMiningEnv({}, async (env) => {
      const app = createStatsApp(createMockTracker(), {
        ankiConnectConfig: ankiConfig(env, { fields: SENTENCE_FIELDS, ...LAPIS }),
      });

      const { status, body } = await mineCard(app, 'audio', {
        sourcePath: env.sourcePath,
        secondaryText: 'I saw a cat',
      });

      assert.equal(status, 200, JSON.stringify(body));
      const { fields } = sentNote(env.requests, 'addNote');
      assert.equal(fields.SelectionText, undefined);
      assert.equal(fields.IsAudioCard, 'x');
    });
  });

  it('POST /api/stats/mine-card writes audio cards to configured audio field when note info is missing', async () => {
    await withMiningEnv({ notesInfoFields: null }, async (env) => {
      const app = createStatsApp(createMockTracker(), {
        createMediaGenerator: fakeMedia({ audio: AUDIO }).create,
        ankiConnectConfig: ankiConfig(env, {
          fields: { audio: 'Voice', image: 'Picture', sentence: 'Sentence' },
          media: { generateAudio: true, generateImage: false },
          ...LAPIS,
        }),
      });

      const { status, body } = await mineCard(app, 'audio', { sourcePath: env.sourcePath });

      assert.equal(status, 200, JSON.stringify(body));
      assert.match(
        sentNote(env.requests, 'updateNoteFields').fields.Voice ?? '',
        /^\[sound:subminer_audio_\d+_12345\.mp3\]$/,
      );
    });
  });

  it('POST /api/stats/mine-card widens halfwidth katakana from older stats lines', async () => {
    await withMiningEnv({}, async (env) => {
      const app = createStatsApp(createMockTracker(), {
        addYomitanNote: async () => 777,
        ankiConnectConfig: ankiConfig(env, { fields: { sentence: 'Sentence' } }),
      });

      const { status, body } = await mineCard(app, 'word', {
        sourcePath: env.sourcePath,
        sentence: 'ｱﾝﾀがｱｰﾀﾙたん？',
        word: 'ｱﾝﾀ',
      });

      assert.equal(status, 200, JSON.stringify(body));
      assert.equal(
        sentNote(env.requests, 'updateNoteFields').fields.Sentence,
        '<b>アンタ</b>がアータルたん？',
      );
    });
  });

  it('POST /api/stats/mine-card leaves word card selection text to Yomitan glossary', async () => {
    await withMiningEnv({}, async (env) => {
      const app = createStatsApp(createMockTracker(), {
        addYomitanNote: async () => 777,
        ankiConnectConfig: ankiConfig(env, {
          fields: {
            audio: 'ExpressionAudio',
            image: 'Picture',
            sentence: 'Sentence',
            miscInfo: 'MiscInfo',
            translation: 'SelectionText',
          },
        }),
      });

      const { status, body } = await mineCard(app, 'word', {
        sourcePath: env.sourcePath,
        secondaryText: 'I saw a cat',
      });

      assert.equal(status, 200, JSON.stringify(body));
      assert.equal(body.noteId, 777);
      const note = sentNote(env.requests, 'updateNoteFields');
      assert.equal(note.id, 777);
      assert.equal(note.fields.Sentence, '<b>猫</b>を見た');
      assert.equal(note.fields.SelectionText, undefined);
    });
  });

  for (const { name, deck, yomitanDeck, expectedDeck } of [
    { name: 'the configured deck', deck: 'Mining', yomitanDeck: undefined, expectedDeck: 'Mining' },
    {
      name: 'Yomitan deck when config deck is empty',
      deck: '',
      yomitanDeck: 'Minecraft',
      expectedDeck: 'Minecraft',
    },
  ]) {
    it(`POST /api/stats/mine-card moves Yomitan-created word notes to ${name}`, async () => {
      await withMiningEnv({}, async (env) => {
        const app = createStatsApp(createMockTracker(), {
          getYomitanAnkiDeckName: yomitanDeck ? async () => yomitanDeck : undefined,
          addYomitanNote: async () => 777,
          ankiConnectConfig: ankiConfig(env, {
            deck,
            fields: { sentence: 'Sentence', translation: 'SelectionText' },
          }),
        });

        const { status, body } = await mineCard(app, 'word', { sourcePath: env.sourcePath });

        assert.equal(status, 200, JSON.stringify(body));
        const findCards = env.requests.find((request) => request.action === 'findCards');
        assert.equal(findCards?.params?.query, 'nid:777');
        const changeDeck = env.requests.find((request) => request.action === 'changeDeck');
        assert.deepEqual(changeDeck?.params?.cards, [9001]);
        assert.equal(changeDeck?.params?.deck, expectedDeck);
      });
    });
  }

  it('POST /api/stats/mine-card writes word mining audio to SentenceAudio when present', async () => {
    await withMiningEnv({}, async (env) => {
      const app = createStatsApp(createMockTracker(), {
        addYomitanNote: async () => 777,
        createMediaGenerator: fakeMedia({ audio: AUDIO }).create,
        ankiConnectConfig: ankiConfig(env, {
          fields: {
            audio: 'ExpressionAudio',
            image: 'Picture',
            sentence: 'Sentence',
            miscInfo: 'MiscInfo',
          },
          media: { generateAudio: true, generateImage: false },
        }),
      });

      const { status, body } = await mineCard(app, 'word', { sourcePath: env.sourcePath });

      assert.equal(status, 200, JSON.stringify(body));
      const { fields } = sentNote(env.requests, 'updateNoteFields');
      assert.match(fields.SentenceAudio ?? '', /^\[sound:subminer_audio_\d+_777\.mp3\]$/);
      assert.equal(fields.ExpressionAudio, undefined);
    });
  });

  for (const { name, lapisKiku, expectedFlags } of [
    {
      name: 'marks Kiku word mining notes as word-and-sentence cards when enabled',
      lapisKiku: undefined,
      expectedFlags: { IsWordAndSentenceCard: 'x', IsSentenceCard: '', IsAudioCard: '' },
    },
    {
      name: 'marks the configured Kiku word card kind',
      lapisKiku: { wordCardKind: 'click' as const },
      expectedFlags: {
        IsClickCard: 'x',
        IsWordAndSentenceCard: '',
        IsSentenceCard: '',
        IsAudioCard: '',
      },
    },
  ]) {
    it(`POST /api/stats/mine-card ${name}`, async () => {
      const notesInfoFields = {
        Expression: { value: '猫' },
        Sentence: { value: '' },
        Picture: { value: '' },
        IsWordAndSentenceCard: { value: '' },
        IsClickCard: { value: '' },
        IsSentenceCard: { value: '' },
        IsAudioCard: { value: '' },
      };
      await withMiningEnv({ notesInfoFields }, async (env) => {
        const app = createStatsApp(createMockTracker(), {
          addYomitanNote: async () => 777,
          createMediaGenerator: fakeMedia().create,
          ankiConnectConfig: ankiConfig(env, {
            fields: { image: 'Picture', sentence: 'Sentence' },
            isKiku: { enabled: true, fieldGrouping: 'disabled', deleteDuplicateInAuto: true },
            ...(lapisKiku ? { lapisKiku } : {}),
          }),
        });

        const { status, body } = await mineCard(app, 'word', { sourcePath: env.sourcePath });

        assert.equal(status, 200, JSON.stringify(body));
        const { fields } = sentNote(env.requests, 'updateNoteFields');
        assert.equal(fields.Sentence, '<b>猫</b>を見た');
        for (const [field, value] of Object.entries(expectedFlags)) {
          assert.equal(fields[field], value, field);
        }
      });
    });
  }

  for (const { imageType, media, extension } of [
    { imageType: 'static' as const, media: { audio: AUDIO, image: IMAGE }, extension: 'jpg' },
    { imageType: 'avif' as const, media: { audio: AUDIO, animated: IMAGE }, extension: 'avif' },
  ]) {
    it(`POST /api/stats/mine-card writes word mining sentence audio and ${imageType} image together`, async () => {
      await withMiningEnv({}, async (env) => {
        const app = createStatsApp(createMockTracker(), {
          addYomitanNote: async () => 777,
          createMediaGenerator: fakeMedia(media).create,
          ankiConnectConfig: ankiConfig(env, {
            fields: { audio: 'ExpressionAudio', image: 'Picture', sentence: 'Sentence' },
            media: { generateAudio: true, generateImage: true, imageType },
          }),
        });

        const { status, body } = await mineCard(app, 'word', { sourcePath: env.sourcePath });

        assert.equal(status, 200, JSON.stringify(body));
        assert.equal(body.errors, undefined);
        const { fields } = sentNote(env.requests, 'updateNoteFields');
        assert.match(fields.SentenceAudio ?? '', /^\[sound:subminer_audio_\d+_777\.mp3\]$/);
        assert.match(
          fields.Picture ?? '',
          new RegExp(`^<img src="subminer_image_\\d+_777\\.${extension}">$`),
        );
        assert.equal(fields.ExpressionAudio, undefined);
        assert.equal(fields.SelectionText, undefined);
      });
    });
  }

  for (const { missing, media, expectedError } of [
    { missing: 'image', media: { audio: AUDIO }, expectedError: 'image: no image generated' },
    { missing: 'audio', media: { image: IMAGE }, expectedError: 'audio: no audio generated' },
  ]) {
    it(`POST /api/stats/mine-card reports an error when requested word ${missing} generation returns nothing`, async () => {
      await withMiningEnv({}, async (env) => {
        const app = createStatsApp(createMockTracker(), {
          addYomitanNote: async () => 777,
          createMediaGenerator: fakeMedia(media).create,
          ankiConnectConfig: ankiConfig(env, {
            fields: { audio: 'ExpressionAudio', image: 'Picture', sentence: 'Sentence' },
            media: { generateAudio: true, generateImage: true, imageType: 'static' },
          }),
        });

        const { status, body } = await mineCard(app, 'word', { sourcePath: env.sourcePath });

        assert.equal(status, 200, JSON.stringify(body));
        assert.deepEqual(body.errors, [expectedError]);
      });
    });
  }

  for (const outcome of ['success', 'unavailable', 'throws', 'no-field'] as const) {
    it(`POST /api/stats/mine-card updates full sentence furigana for word cards without media (${outcome})`, async () => {
      const notesInfoFields = {
        Sentence: { value: '猫' },
        ...(outcome === 'no-field' ? {} : { sentencefurigana: { value: ' 猫[ねこ]' } }),
      };
      await withMiningEnv({ notesInfoFields }, async (env) => {
        let calls = 0;
        const app = createStatsApp(createMockTracker(), {
          ankiConnectConfig: ankiConfig(env),
          addYomitanNote: async () => 12345,
          generateSentenceFurigana: async (text, word) => {
            calls++;
            assert.equal(text, '猫を見た。');
            assert.equal(word, '猫');
            if (outcome === 'throws') throw new Error('parser unavailable');
            return outcome === 'success' ? '<b> 猫[ねこ]</b>を 見[み]た。' : null;
          },
        });

        const { status } = await mineCard(app, 'word', {
          sourcePath: env.sourcePath,
          sentence: '猫を見た。',
        });

        assert.equal(status, 200);
        const { fields } = sentNote(env.requests, 'updateNoteFields');
        assert.equal(fields.Sentence, '<b>猫</b>を見た。');
        assert.equal(
          fields.sentencefurigana,
          outcome === 'no-field'
            ? undefined
            : outcome === 'success'
              ? '<b> 猫[ねこ]</b>を 見[み]た。'
              : '',
        );
        assert.equal(calls, outcome === 'no-field' ? 0 : 1);
      });
    });
  }

  it('POST /api/stats/mine-card skips furigana highlighting when highlightWord is disabled', async () => {
    const notesInfoFields = { Sentence: { value: '猫' }, SentenceFurigana: { value: ' 猫[ねこ]' } };
    await withMiningEnv({ notesInfoFields }, async (env) => {
      const highlights: Array<string | undefined> = [];
      const app = createStatsApp(createMockTracker(), {
        ankiConnectConfig: ankiConfig(env, { behavior: { highlightWord: false } }),
        addYomitanNote: async () => 12345,
        generateSentenceFurigana: async (_text, highlightedText) => {
          highlights.push(highlightedText);
          return ' 猫[ねこ]を 見[み]た。';
        },
      });

      const { status } = await mineCard(app, 'word', {
        sourcePath: env.sourcePath,
        sentence: '猫を見た。',
      });

      assert.equal(status, 200);
      assert.deepEqual(highlights, [undefined]);
    });
  });

  it('DELETE /api/stats/sessions/:sessionId deletes a session', async () => {
    let deletedSessionId = 0;
    const app = createStatsApp(
      createMockTracker({
        deleteSession: async (sessionId: number) => {
          deletedSessionId = sessionId;
        },
      }),
    );

    const res = await app.request('/api/stats/sessions/42', { method: 'DELETE' });

    assert.equal(res.status, 200);
    assert.equal(deletedSessionId, 42);
    assert.deepEqual(await res.json(), { ok: true });
  });

  it('DELETE /api/stats/sessions deduplicates valid ids', async () => {
    let deletedSessionIds: number[] = [];
    const app = createStatsApp(
      createMockTracker({
        deleteSessions: async (sessionIds: number[]) => {
          deletedSessionIds = sessionIds;
        },
      }),
    );

    const res = await app.request('/api/stats/sessions', {
      method: 'DELETE',
      headers: JSON_HEADERS,
      body: '{"sessionIds":[4,4,7]}',
    });

    assert.equal(res.status, 200);
    assert.deepEqual(deletedSessionIds, [4, 7]);
  });

  it('DELETE /api/stats/anime/:animeId deletes the whole library entry', async () => {
    let deletedAnimeId: number | null = null;
    const app = createStatsApp(
      createMockTracker({
        deleteAnime: async (animeId: number) => {
          deletedAnimeId = animeId;
        },
      }),
    );

    const res = await app.request('/api/stats/anime/7', { method: 'DELETE' });

    assert.equal(res.status, 200);
    assert.equal(deletedAnimeId, 7);
    assert.deepEqual(await res.json(), { ok: true });
  });

  it('POST /api/stats/anime/:animeId/merge folds the given entries into the target', async () => {
    let merged: { targetAnimeId: number; sourceAnimeIds: number[] } | null = null;
    const app = createStatsApp(
      createMockTracker({
        mergeAnime: async (targetAnimeId: number, sourceAnimeIds: number[]) => {
          merged = { targetAnimeId, sourceAnimeIds };
          return {
            survivingAnimeId: targetAnimeId,
            mergedAnimeIds: sourceAnimeIds,
            movedVideos: 3,
          };
        },
      }),
    );

    const res = await app.request('/api/stats/anime/7/merge', {
      method: 'POST',
      headers: JSON_HEADERS,
      // The target repeated in the sources must not delete the entry we keep.
      body: '{"sourceAnimeIds":[8,9,8,7]}',
    });

    assert.equal(res.status, 200);
    assert.deepEqual(merged, { targetAnimeId: 7, sourceAnimeIds: [8, 9] });
    assert.deepEqual(await res.json(), {
      ok: true,
      animeId: 7,
      mergedAnimeIds: [8, 9],
      movedVideos: 3,
    });
  });

  it('POST /api/stats/anime/:animeId/merge rejects an empty or malformed source list', async () => {
    let mergeCalls = 0;
    const app = createStatsApp(
      createMockTracker({
        mergeAnime: async () => {
          mergeCalls += 1;
          return { survivingAnimeId: 7, mergedAnimeIds: [], movedVideos: 0 };
        },
      }),
    );

    for (const body of [
      '{"sourceAnimeIds":[]}',
      '{"sourceAnimeIds":[7]}',
      '{"sourceAnimeIds":0}',
    ]) {
      const res = await app.request('/api/stats/anime/7/merge', {
        method: 'POST',
        headers: JSON_HEADERS,
        body,
      });
      assert.equal(res.status, 400);
    }
    assert.equal(mergeCalls, 0);
  });

  it('PUT /api/stats/anime/:animeId/group validates the body and maps refusals', async () => {
    const calls: unknown[] = [];
    const app = createStatsApp(
      createMockTracker({
        setAnimeGroupOverride: async (animeId, target) => {
          calls.push([animeId, target]);
          if (target.mode === 'join' && target.targetAnimeId === 9) {
            return { ok: false, reason: 'target-not-grouped' };
          }
          if (animeId === 404) return { ok: false, reason: 'not-found' };
          return { ok: true };
        },
      }),
    );
    const put = (path: string, body: unknown) =>
      app.request(path, { method: 'PUT', headers: JSON_HEADERS, body: JSON.stringify(body) });

    for (const body of [
      {},
      { mode: 'join' },
      { mode: 'join', targetAnimeId: 0 },
      { mode: 'join', targetAnimeId: '8' },
      { mode: 'join', targetAnimeId: 3 },
      { mode: 'reset' },
    ]) {
      assert.equal((await put('/api/stats/anime/3/group', body)).status, 400, JSON.stringify(body));
    }
    assert.deepEqual(calls, []);

    assert.equal(
      (await put('/api/stats/anime/3/group', { mode: 'join', targetAnimeId: 8 })).status,
      200,
    );
    assert.equal((await put('/api/stats/anime/3/group', { mode: 'anilist' })).status, 200);
    assert.equal((await put('/api/stats/anime/404/group', { mode: 'standalone' })).status, 404);
    const refused = await put('/api/stats/anime/3/group', { mode: 'join', targetAnimeId: 9 });
    assert.equal(refused.status, 409);
    assert.match((await refused.json()).error, /no AniList entry/);
    assert.deepEqual(calls.slice(0, 2), [
      [3, { mode: 'join', targetAnimeId: 8 }],
      [3, { mode: 'anilist' }],
    ]);
  });

  it('PATCH /api/stats/media/:videoId/anime moves the episode to another entry', async () => {
    let moved: { videoId: number; animeId: number } | null = null;
    const app = createStatsApp(
      createMockTracker({
        moveVideoToAnime: async (videoId: number, animeId: number) => {
          moved = { videoId, animeId };
          return { targetAnimeId: animeId, previousAnimeId: 4, removedPreviousAnime: true };
        },
      }),
    );

    const res = await app.request('/api/stats/media/12/anime', {
      method: 'PATCH',
      headers: JSON_HEADERS,
      body: '{"animeId":7}',
    });

    assert.equal(res.status, 200);
    assert.deepEqual(moved, { videoId: 12, animeId: 7 });
    assert.deepEqual(await res.json(), {
      ok: true,
      animeId: 7,
      previousAnimeId: 4,
      removedPreviousAnime: true,
    });
  });

  it('POST /api/stats/anime/:animeId/merge reports a merge that folded nothing as 404', async () => {
    const app = createStatsApp(
      createMockTracker({
        mergeAnime: async (targetAnimeId: number) => ({
          survivingAnimeId: targetAnimeId,
          mergedAnimeIds: [],
          movedVideos: 0,
        }),
      }),
    );

    const res = await app.request('/api/stats/anime/7/merge', {
      method: 'POST',
      headers: JSON_HEADERS,
      body: '{"sourceAnimeIds":[8]}',
    });

    assert.equal(res.status, 404);
  });

  it('POST /api/stats/anime/:animeId/merge rejects mixed AniList and TMDB entries as 409', async () => {
    const app = createStatsApp(
      createMockTracker({
        mergeAnime: async () => {
          throw new Error(INCOMPATIBLE_PROVIDER_MERGE_MESSAGE);
        },
      }),
    );

    const res = await app.request('/api/stats/anime/7/merge', {
      method: 'POST',
      headers: JSON_HEADERS,
      body: '{"sourceAnimeIds":[8]}',
    });

    assert.equal(res.status, 409);
    assert.deepEqual(await res.json(), { error: INCOMPATIBLE_PROVIDER_MERGE_MESSAGE });
  });

  it('PATCH /api/stats/media/:videoId/anime reports an unknown target as 404', async () => {
    const app = createStatsApp(
      createMockTracker({
        moveVideoToAnime: async () => {
          throw new Error('Unknown episode or target library entry');
        },
      }),
    );

    const res = await app.request('/api/stats/media/12/anime', {
      method: 'PATCH',
      headers: JSON_HEADERS,
      body: '{"animeId":99}',
    });

    assert.equal(res.status, 404);
  });

  it('PATCH /api/stats/media/:videoId/anime does not disguise storage failures as 404', async () => {
    const app = createStatsApp(
      createMockTracker({
        moveVideoToAnime: async () => {
          throw new Error('database is locked');
        },
      }),
    );

    const res = await app.request('/api/stats/media/12/anime', {
      method: 'PATCH',
      headers: JSON_HEADERS,
      body: '{"animeId":7}',
    });

    assert.notEqual(res.status, 404);
    assert.equal(res.status >= 500, true);
  });

  it('POST /api/stats/anki/browse returns 400 for missing noteId', async () => {
    const app = createStatsApp(createMockTracker());
    const res = await app.request('/api/stats/anki/browse', { method: 'POST' });
    assert.equal(res.status, 400);
  });

  it('POST /api/stats/anki/browse uses configured AnkiConnect URL', async () => {
    await withFakeAnkiConnect(async (requests, url) => {
      const app = createStatsApp(createMockTracker(), {
        ankiConnectConfig: { url },
      });

      const res = await app.request('/api/stats/anki/browse?noteId=12345', { method: 'POST' });

      assert.equal(res.status, 200);
      assert.equal(requests[0]?.action, 'guiBrowse');
      assert.deepEqual(requests[0]?.params, { query: 'nid:12345' });
    });
  });

  it('GET /api/stats/anilist/search uses the configured AniList rate limiter', async () => {
    const originalFetch = globalThis.fetch;
    let acquireCalls = 0;
    let recordCalls = 0;
    let requestSignal: AbortSignal | null | undefined;
    globalThis.fetch = (async (_input: RequestInfo | URL, init?: RequestInit) => {
      requestSignal = init?.signal;
      return new Response(
        JSON.stringify({
          data: {
            Page: {
              media: [{ id: 21858, title: { romaji: 'Little Witch Academia' } }],
            },
          },
        }),
        {
          status: 200,
          headers: { 'Content-Type': 'application/json', 'X-RateLimit-Remaining': '29' },
        },
      );
    }) as typeof fetch;

    try {
      const app = createStatsApp(createMockTracker(), {
        anilistRateLimiter: {
          acquire: async () => {
            acquireCalls += 1;
          },
          recordResponse: () => {
            recordCalls += 1;
          },
        },
      });
      const res = await app.request('/api/stats/anilist/search?q=Little%20Witch%20Academia');

      assert.equal(res.status, 200);
      assert.equal(acquireCalls, 1);
      assert.equal(recordCalls, 1);
      assert.ok(requestSignal instanceof AbortSignal);
    } finally {
      globalThis.fetch = originalFetch;
    }
  });

  it('POST /api/stats/anki/notesInfo resolves stale note ids through the configured alias resolver', async () => {
    const originalFetch = globalThis.fetch;
    const requests: Array<{ input: string; body: unknown }> = [];
    globalThis.fetch = (async (input: RequestInfo | URL, init?: RequestInit) => {
      requests.push({
        input: String(input),
        body: init?.body ? JSON.parse(String(init.body)) : null,
      });
      return new Response(
        JSON.stringify({
          result: [
            {
              noteId: 222,
              fields: {
                Expression: { value: '呪い' },
              },
            },
          ],
        }),
        {
          status: 200,
          headers: JSON_HEADERS,
        },
      );
    }) as typeof fetch;

    try {
      const app = createStatsApp(createMockTracker(), {
        ankiConnectConfig: { url: 'http://127.0.0.1:9876' },
        resolveAnkiNoteId: (noteId) => (noteId === 111 ? 222 : noteId),
      });
      const res = await app.request('/api/stats/anki/notesInfo', {
        method: 'POST',
        headers: JSON_HEADERS,
        body: JSON.stringify({ noteIds: [111] }),
      });

      assert.equal(res.status, 200);
      assert.deepEqual(requests, [
        {
          input: 'http://127.0.0.1:9876',
          body: {
            action: 'notesInfo',
            version: 6,
            params: { notes: [222] },
          },
        },
      ]);
      assert.deepEqual(await res.json(), [
        {
          noteId: 222,
          fields: {
            Expression: { value: '呪い' },
          },
          preview: {
            word: '呪い',
            sentence: '',
            translation: '',
          },
        },
      ]);
    } finally {
      globalThis.fetch = originalFetch;
    }
  });

  it('POST /api/stats/anki/notesInfo returns preview fields using configured word and sentence field names', async () => {
    const originalFetch = globalThis.fetch;
    globalThis.fetch = (async () =>
      new Response(
        JSON.stringify({
          result: [
            {
              noteId: 333,
              fields: {
                TargetWord: { value: '<span>連れる</span>' },
                Quote: { value: '<div>このまま<b>連れてって</b></div>' },
                SelectionText: { value: 'to take along' },
              },
            },
          ],
        }),
        {
          status: 200,
          headers: JSON_HEADERS,
        },
      )) as typeof fetch;

    try {
      const app = createStatsApp(createMockTracker(), {
        ankiConnectConfig: {
          fields: {
            word: 'TargetWord',
            sentence: 'Quote',
            translation: 'SelectionText',
          },
        },
      });
      const res = await app.request('/api/stats/anki/notesInfo', {
        method: 'POST',
        headers: JSON_HEADERS,
        body: JSON.stringify({ noteIds: [333] }),
      });

      assert.equal(res.status, 200);
      assert.deepEqual(await res.json(), [
        {
          noteId: 333,
          fields: {
            TargetWord: { value: '<span>連れる</span>' },
            Quote: { value: '<div>このまま<b>連れてって</b></div>' },
            SelectionText: { value: 'to take along' },
          },
          preview: {
            word: '連れる',
            sentence: 'このまま 連れてって',
            translation: 'to take along',
          },
        },
      ]);
    } finally {
      globalThis.fetch = originalFetch;
    }
  });

  it('POST /api/stats/anki/notesInfo builds previews with the same config used for fetch', async () => {
    const originalFetch = globalThis.fetch;
    globalThis.fetch = (async () =>
      new Response(
        JSON.stringify({
          result: [
            {
              noteId: 444,
              fields: {
                TargetWord: { value: '一致' },
                OtherWord: { value: '不一致' },
              },
            },
          ],
        }),
        {
          status: 200,
          headers: JSON_HEADERS,
        },
      )) as typeof fetch;

    try {
      let configCalls = 0;
      const app = createStatsApp(createMockTracker(), {
        getAnkiConnectConfig: () => {
          configCalls += 1;
          return {
            url: 'http://127.0.0.1:8765',
            fields: { word: configCalls === 1 ? 'TargetWord' : 'OtherWord' },
          };
        },
      });
      const res = await app.request('/api/stats/anki/notesInfo', {
        method: 'POST',
        headers: JSON_HEADERS,
        body: JSON.stringify({ noteIds: [444] }),
      });

      assert.equal(res.status, 200);
      assert.equal(configCalls, 1);
      assert.equal((await res.json())[0].preview.word, '一致');
    } finally {
      globalThis.fetch = originalFetch;
    }
  });

  it('serves stats index and asset files from absolute static dir paths', async () => {
    await withTempDir(async (dir) => {
      const assetDir = path.join(dir, 'assets');
      fs.mkdirSync(assetDir, { recursive: true });
      fs.writeFileSync(
        path.join(dir, 'index.html'),
        '<!doctype html><html><body><div id="root"></div><script src="./assets/app.js"></script></body></html>',
      );
      fs.writeFileSync(path.join(assetDir, 'app.js'), 'console.log("stats ok");');

      const app = createStatsApp(createMockTracker(), { staticDir: dir });
      const indexRes = await app.request('/');
      assert.equal(indexRes.status, 200);
      assert.match(await indexRes.text(), /assets\/app\.js/);

      const assetRes = await app.request('/assets/app.js');
      assert.equal(assetRes.status, 200);
      assert.equal(assetRes.headers.get('content-type'), 'text/javascript; charset=utf-8');
      assert.match(await assetRes.text(), /stats ok/);
    });
  });

  it('returns not found for malformed percent-encoded asset paths', async () => {
    await withTempDir(async (dir) => {
      const app = createStatsApp(createMockTracker(), { staticDir: dir });
      const res = await app.request('/assets/%');

      assert.equal(res.status, 404);
    });
  });

  it('fetches and serves missing cover art on demand', async () => {
    let ensureCalls = 0;
    let hasCover = false;
    const app = createStatsApp(
      createMockTracker({
        getCoverArt: async () =>
          hasCover
            ? {
                videoId: 1,
                anilistId: 1,
                coverUrl: 'https://example.com/cover.jpg',
                coverBlob: Buffer.from([
                  0x52, 0x49, 0x46, 0x46, 0x00, 0x00, 0x00, 0x00, 0x57, 0x45, 0x42, 0x50,
                ]),
                titleRomaji: 'Test',
                titleEnglish: 'Test',
                episodesTotal: 12,
                fetchedAtMs: Date.now(),
              }
            : null,
        ensureCoverArt: async () => {
          ensureCalls += 1;
          hasCover = true;
          return true;
        },
      }),
    );

    const res = await app.request('/api/stats/media/1/cover');
    assert.equal(res.status, 200);
    assert.equal(res.headers.get('content-type'), 'image/webp');
    assert.equal(ensureCalls, 1);
  });

  it('starts and stops the stats server with Bun.serve', async () => {
    const servedOptions: Array<{ fetch: unknown; port: number; hostname: string }> = [];
    let stopCalls = 0;
    const server = await startStatsServerWithRuntime(
      {
        port: 3210,
        staticDir: fs.mkdtempSync(path.join(os.tmpdir(), 'subminer-stats-server-start-')),
        tracker: createMockTracker(),
      },
      {
        bunServe: (options) => {
          servedOptions.push(options);
          return {
            stop: () => {
              stopCalls += 1;
            },
          };
        },
      },
    );

    const servedWith = servedOptions[0];
    if (!servedWith) {
      throw new Error('expected Bun.serve to be called');
    }

    assert.equal(servedWith.port, 3210);
    assert.equal(servedWith.hostname, '127.0.0.1');
    assert.equal(typeof servedWith.fetch, 'function');

    await Promise.all([server.close(), server.close()]);
    assert.equal(stopCalls, 1);
  });

  it('waits for node:http listening and converts startup errors into rejections', async () => {
    const app = createStatsApp(createMockTracker());
    const listeningServer = http.createServer();
    let closeCalls = 0;
    Object.defineProperties(listeningServer, {
      listen: {
        value: () => listeningServer,
      },
      close: {
        value: (callback?: (error?: Error) => void) => {
          closeCalls += 1;
          callback?.();
          return listeningServer;
        },
      },
    });

    let startupSettled = false;
    const startup = startNodeHttpServer(
      app,
      {
        port: 3210,
        staticDir: fs.mkdtempSync(path.join(os.tmpdir(), 'subminer-stats-server-node-events-')),
        tracker: createMockTracker(),
      },
      () => listeningServer,
    );
    void startup.finally(() => {
      startupSettled = true;
    });
    await Promise.resolve();
    assert.equal(startupSettled, false);

    listeningServer.emit('listening');
    const handle = await startup;
    await Promise.all([handle.close(), handle.close()]);
    assert.equal(closeCalls, 1);

    const failingServer = http.createServer();
    Object.defineProperty(failingServer, 'listen', {
      value: () => failingServer,
    });
    const failedStartup = startNodeHttpServer(
      app,
      {
        port: 3210,
        staticDir: fs.mkdtempSync(path.join(os.tmpdir(), 'subminer-stats-server-node-error-')),
        tracker: createMockTracker(),
      },
      () => failingServer,
    );
    failingServer.emit('error', Object.assign(new Error('address in use'), { code: 'EADDRINUSE' }));
    await assert.rejects(
      failedStartup,
      (error: NodeJS.ErrnoException) => error.code === 'EADDRINUSE',
    );
  });

  it('starts, rejects address conflicts, and stops through real node:http sockets', async () => {
    const app = createStatsApp(createMockTracker());
    const server = await startNodeHttpServer(app, {
      port: 0,
      staticDir: fs.mkdtempSync(path.join(os.tmpdir(), 'subminer-stats-server-node-')),
      tracker: createMockTracker(),
    });
    await Promise.all([server.close(), server.close()]);

    const blocker = http.createServer();
    await new Promise<void>((resolve, reject) => {
      blocker.once('error', reject);
      blocker.listen(0, '127.0.0.1', resolve);
    });
    const address = blocker.address();
    if (!address || typeof address === 'string') {
      throw new Error('expected blocker to listen on a TCP port');
    }

    try {
      await assert.rejects(
        startNodeHttpServer(app, {
          port: address.port,
          staticDir: fs.mkdtempSync(path.join(os.tmpdir(), 'subminer-stats-server-node-error-')),
          tracker: createMockTracker(),
        }),
        (error: NodeJS.ErrnoException) => error.code === 'EADDRINUSE',
      );
    } finally {
      await new Promise<void>((resolve, reject) => {
        blocker.close((error) => {
          if (error) reject(error);
          else resolve();
        });
      });
    }
  });

  it('enforces request safety through node:http without rejecting bodyless DELETEs', async () => {
    await withTempDir(async (staticDir) => {
      let deletions = 0;
      const tracker = createMockTracker({
        deleteSession: async () => {
          deletions += 1;
        },
      });
      const listener = http.createServer();
      const server = await startNodeHttpServer(
        createStatsApp(tracker),
        { port: 0, staticDir, tracker },
        (handler) => {
          listener.on('request', handler);
          return listener;
        },
      );
      try {
        const address = listener.address();
        assert.ok(address && typeof address !== 'string');
        const origin = `http://127.0.0.1:${address.port}`;
        const url = `${origin}/api/stats/sessions/1`;
        for (const headers of [undefined, { 'Content-Length': '0' }]) {
          const response = await fetch(url, { method: 'DELETE', headers });
          assert.equal(response.status, 200);
          await response.arrayBuffer();
        }
        assert.equal(deletions, 2);
        for (const headers of [
          new Headers({ Origin: 'https://attacker.example' }),
          new Headers({ Origin: 'null' }),
          new Headers({ Host: 'attacker.example' }),
          new Headers({ 'Sec-Fetch-Site': 'same-site' }),
        ]) {
          const response = await fetch(url, { method: 'DELETE', headers });
          assert.equal(response.status, 403, JSON.stringify(headers));
          await response.arrayBuffer();
        }
        const invalid = await fetch(url, { method: 'DELETE', body: '{}' });
        assert.equal(invalid.status, 415);
        await invalid.arrayBuffer();
        assert.equal(deletions, 2);
        const valid = await fetch(url, {
          method: 'DELETE',
          headers: { Origin: origin, 'Content-Type': 'application/json' },
          body: '{}',
        });
        assert.equal(valid.status, 200);
        await valid.arrayBuffer();
        assert.equal(deletions, 3);
      } finally {
        await server.close();
      }
    });
  });
});

it('TMDB reassignment returns 404 for a missing library entry before fetching details', async () => {
  const assignments: number[] = [];
  let fetches = 0;
  const app = createStatsApp(
    createMockTracker({
      reassignAnimeTmdb: async (animeId: number) => {
        assignments.push(animeId);
        return { animeId, mergedAnimeIds: [] };
      },
    }),
    {
      tmdbClient: {
        search: async () => [],
        getDetails: async () => {
          fetches += 1;
          return {
            tmdbId: 12,
            tmdbType: 'tv',
            titleEnglish: 'Drama',
            titleNative: null,
            description: null,
            posterUrl: null,
            episodesTotal: 10,
            year: null,
            originalLanguage: 'ja',
            isAnimation: false,
            allTitles: ['Drama'],
          };
        },
      },
    },
  );
  const request = (animeId: number) =>
    app.request(`/api/stats/anime/${animeId}/tmdb`, {
      method: 'PATCH',
      headers: JSON_HEADERS,
      body: JSON.stringify({ tmdbId: 12, tmdbType: 'tv' }),
    });
  assert.equal((await request(99999)).status, 404);
  assert.equal(fetches, 0);
  assert.deepEqual(assignments, []);
  const response = await request(1);
  assert.equal(response.status, 200);
  assert.deepEqual(await response.json(), { ok: true });
  assert.equal(fetches, 1);
  assert.deepEqual(assignments, [1]);
});
