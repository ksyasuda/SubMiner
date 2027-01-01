import assert from 'node:assert/strict';
import test from 'node:test';
import {
  getAnimeDailyRollups,
  getAnimeDetail,
  getAnimeEpisodes,
  getAnimeWords,
  getEpisodeSessions,
  getEpisodeWords,
  getMediaDailyRollups,
  getMediaDetail,
  getMediaSessions,
} from './query-library';
import {
  getVocabularyChartData,
  getVocabularyStats,
  getVocabularySummary,
  getWordAnimeAppearances,
  getWordDetail,
  getWordOccurrences,
  replaceStatsExcludedWords,
} from './query-lexical';
import { deleteSession } from './query-maintenance';
import {
  getCountableWords,
  getDailyRollups,
  getMonthlyRollups,
  getQueryHints,
  getSessionSummaries,
  getSessionWordsByLine,
} from './query-sessions';
import { getLocalEpochDay, getShiftedLocalDaySec } from './query-shared';
import { getTrendsDashboard } from './query-trends';
import { getDictionaryWordPage } from './query-vocabulary-words';
import { rebuildLexicalDailyRollups } from './lexical-rollups';
import { createKnownWordMatcher } from './known-word-matcher';
import { startSessionRecord } from './session';
import { Database, type DatabaseSync } from './sqlite';
import {
  createTrackerPreparedStatements,
  ensureSchema,
  executeQueuedWrite,
  getOrCreateAnimeRecord,
  getOrCreateVideoRecord,
  linkVideoToAnimeRecord,
} from './storage';
import { SCHEMA_VERSION, SOURCE_TYPE_LOCAL, type CountedWordOccurrence } from './types';
import { createHeadwordReadingResolver } from './headword-readings';
import { moveCharacterNames } from './name-backfill';
import { isVocabularyStatsRowVisible } from './vocabulary-visibility';
import { knownWordMatcher, recordWord } from './words-test-support';

function withDb(run: (db: DatabaseSync) => void): void {
  const db = new Database(':memory:');
  try {
    ensureSchema(db);
    rebuildLexicalDailyRollups(db);
    run(db);
  } finally {
    db.close();
  }
}

const NOUN = { partOfSpeech: 'noun', pos1: '名詞', pos2: '一般', pos3: '' };

function seen(
  headword: string,
  reading: string,
  occurrenceCount: number,
  extra: Partial<CountedWordOccurrence> = {},
): CountedWordOccurrence {
  return {
    ...NOUN,
    headword,
    word: headword,
    reading,
    headwordReading: reading,
    isName: false,
    frequencyRank: null,
    occurrenceCount,
    ...extra,
  };
}

/** Records one session of `title` with one line holding `words`. */
function recordLine(db: DatabaseSync, title: string, words: CountedWordOccurrence[]) {
  const animeId = getOrCreateAnimeRecord(db, {
    parsedTitle: title,
    canonicalTitle: title,
    anilistId: null,
    titleRomaji: null,
    titleEnglish: null,
    titleNative: null,
    metadataJson: null,
  });
  const videoId = getOrCreateVideoRecord(db, `local:/tmp/${title}.mkv`, {
    canonicalTitle: title,
    sourcePath: `/tmp/${title}.mkv`,
    sourceUrl: null,
    sourceType: SOURCE_TYPE_LOCAL,
  });
  linkVideoToAnimeRecord(db, videoId, {
    animeId,
    parsedBasename: null,
    parsedTitle: title,
    parsedSeason: null,
    parsedEpisode: null,
    parserSource: null,
    parserConfidence: null,
    parseMetadataJson: null,
  });
  const nowMs = Date.now();
  const { sessionId } = startSessionRecord(db, videoId, nowMs);
  executeQueuedWrite(
    {
      kind: 'subtitleLine',
      sessionId,
      videoId,
      lineIndex: 0,
      segmentStartMs: 0,
      segmentEndMs: 1_000,
      text: title,
      wordOccurrences: words,
      kanjiOccurrences: [],
      firstSeen: nowMs / 1000,
      lastSeen: nowMs / 1000,
    },
    createTrackerPreparedStatements(db),
  );
  return { animeId, videoId, sessionId };
}

const wordQuery = {
  sort: 'seen' as const,
  descending: true,
  hideKnown: false,
  hideNames: false,
  hideKana: false,
  limit: 25,
  offset: 0,
};

test('every page counts the same words', () => {
  withDb((db) => {
    const { animeId, videoId, sessionId } = recordLine(db, 'Show', [
      seen('猫', 'ねこ', 2),
      seen('犬', 'いぬ', 3),
      seen('隠す', 'かくす', 5),
      seen('唯', 'ゆい', 7, { isName: true }),
      seen('田中', 'たなか', 11, { isName: true, pos2: '固有名詞|一般' }),
      seen('それは', 'それは', 13, {
        partOfSpeech: 'other',
        pos1: '名詞|助詞',
        pos2: '代名詞|係助詞',
      }),
    ]);
    replaceStatsExcludedWords(db, [{ headword: '隠す', word: '隠す', reading: '' }]);

    const expected = ['犬', '猫'];
    const headwords = (rows: Array<{ headword: string }>) => rows.map((row) => row.headword).sort();
    assert.deepEqual(headwords(getCountableWords(db, { animeId })), expected);
    assert.deepEqual(headwords(getCountableWords(db, { videoId })), expected);
    assert.deepEqual(headwords(getSessionWordsByLine(db, sessionId)), expected);
    assert.deepEqual(headwords(getAnimeWords(db, animeId)), expected);
    assert.deepEqual(headwords(getEpisodeWords(db, videoId)), expected);
    assert.deepEqual(
      headwords(getDictionaryWordPage(db, null, { ...wordQuery, hideNames: true }).rows),
      expected,
    );

    const summary = getVocabularySummary(db, knownWordMatcher('猫', '唯', '隠す', '田中'));
    assert.equal(summary.uniqueWords, getDictionaryWordPage(db, null, wordQuery).total);
    assert.equal(summary.uniqueWordsWithoutNames, 2);
    assert.equal(summary.newThisWeekWithoutNames, 2);
    assert.equal(summary.knownWordCount, 1);
    assert.equal(summary.totalWordsSeen, 5);
    assert.equal(summary.knownWordsSeen, 2);
    assert.equal(getQueryHints(db).newWordsThisWeek, 2);
    assert.equal(getVocabularyChartData(db).newWordsTimelineWithoutNames[0]?.wordCount, 2);
  });
});

test('every page shows the same word total and the same vocabulary count behind the rates', () => {
  withDb((db) => {
    const { animeId, videoId, sessionId } = recordLine(db, 'Show', [
      seen('猫', 'ねこ', 2),
      seen('犬', 'いぬ', 3),
      seen('唯', 'ゆい', 7, { isName: true }),
    ]);
    const rawTokens = 40;
    const expiredTokens = 100;
    const saved = rawTokens + expiredTokens;
    const nowMs = Date.now();
    const day = getLocalEpochDay(db, nowMs);
    const month = Number(new Date(day * 86_400_000).toISOString().slice(0, 7).replace('-', ''));
    db.prepare(
      'UPDATE imm_sessions SET ended_at_ms = ?, status = 2, tokens_seen = ? WHERE session_id = ?',
    ).run(nowMs, rawTokens, sessionId);
    for (const [table, column, id] of [
      ['imm_lifetime_anime', 'anime_id', animeId],
      ['imm_lifetime_media', 'video_id', videoId],
    ] as const) {
      db.prepare(
        `INSERT INTO ${table}(${column}, total_sessions, total_tokens_seen) VALUES (?, 2, ?)`,
      ).run(id, saved);
    }
    for (const [table, column, bucket] of [
      ['imm_daily_rollups', 'rollup_day', day],
      ['imm_monthly_rollups', 'rollup_month', month],
    ] as const) {
      db.prepare(
        `INSERT INTO ${table}(${column}, video_id, total_sessions, total_active_min, total_lines_seen, total_tokens_seen, total_cards)
         VALUES (?, ?, 2, 10, 2, ?, 0)`,
      ).run(bucket, videoId, saved);
    }

    const vocabularySeen = () => [
      getSessionSummaries(db)[0]?.wordsSeen,
      getMediaSessions(db, videoId)[0]?.wordsSeen,
      getEpisodeSessions(db, videoId)[0]?.wordsSeen,
      getAnimeEpisodes(db, animeId)[0]?.totalWordsSeen,
      getAnimeDetail(db, animeId)?.totalWordsSeen,
      getMediaDetail(db, videoId)?.totalWordsSeen,
      getQueryHints(db).totalWordsSeen,
    ];
    const storedTotals = () => [
      getSessionSummaries(db)[0]?.tokensSeen,
      getMediaSessions(db, videoId)[0]?.tokensSeen,
      getEpisodeSessions(db, videoId)[0]?.tokensSeen,
      getAnimeEpisodes(db, animeId)[0]?.totalTokensSeen,
      getQueryHints(db).wordsToday,
    ];
    // These outlive their sessions, so they still include the expired one.
    const savedTotals = () => [
      getAnimeDetail(db, animeId)?.totalTokensSeen,
      getMediaDetail(db, videoId)?.totalTokensSeen,
      getDailyRollups(db)[0]?.totalTokensSeen,
      getMonthlyRollups(db)[0]?.totalTokensSeen,
      getAnimeDailyRollups(db, animeId)[0]?.totalTokensSeen,
      getMediaDailyRollups(db, videoId)[0]?.totalTokensSeen,
      getTrendsDashboard(db, '7d', 'day').summary.current.words,
      getTrendsDashboard(db, 'all', 'month').summary.current.words,
    ];
    const assertWordTotals = () => {
      assert.deepEqual(storedTotals(), Array(5).fill(rawTokens));
      assert.deepEqual(savedTotals(), Array(8).fill(saved));
    };
    assert.deepEqual(vocabularySeen(), Array(7).fill(5));
    assertWordTotals();

    // Hiding every word leaves no vocabulary, not the raw tokens, and the totals don't move.
    replaceStatsExcludedWords(db, [
      { headword: '猫', word: '猫', reading: '' },
      { headword: '犬', word: '犬', reading: '' },
    ]);
    assert.deepEqual(vocabularySeen(), Array(7).fill(0));
    assertWordTotals();
  });
});

test('a character name and the word it is spelled like are counted separately', () => {
  withDb((db) => {
    const name = seen('唯', 'ゆい', 4, { isName: true });
    const word = seen('唯', 'ゆい', 1);
    const both = recordLine(db, 'K-ON', [name, word]);
    recordLine(db, 'Other', [word]);

    assert.deepEqual(
      getCountableWords(db, { animeId: both.animeId }).map((row) => row.seen),
      [1],
    );

    const rows = getDictionaryWordPage(db, null, wordQuery).rows;
    assert.deepEqual(
      rows.map((row) => [row.isName, row.seen, row.titles]),
      [
        [true, 4, 1],
        [false, 2, 2],
      ],
    );
    assert.equal(getVocabularySummary(db, null).uniqueWords, 2);
    assert.equal(getVocabularyChartData(db).newWordsTimeline[0]?.wordCount, 2);
    assert.deepEqual(
      getDictionaryWordPage(db, knownWordMatcher('唯'), wordQuery).rows.map((row) => row.known),
      [false, true],
    );
    const [nameRow, wordRow] = rows;
    assert.equal(getWordDetail(db, nameRow!.wordId)?.lineCount, 1);
    assert.equal(getWordDetail(db, wordRow!.wordId)?.lineCount, 2);
    assert.equal(getWordOccurrences(db, '唯', '', '', 10, 0, 'name').length, 1);
    assert.equal(getWordOccurrences(db, '唯', '', '', 10, 0, 'word').length, 2);

    deleteSession(db, both.sessionId);
    assert.deepEqual(
      getDictionaryWordPage(db, null, wordQuery).rows.map((row) => [row.isName, row.seen]),
      [[false, 1]],
    );
  });
});

test('older sessions get their character names once the dictionary is ready', () => {
  withDb((db) => {
    const show = recordLine(db, 'K-ON', [
      seen('唯', 'ゆい', 4),
      seen('唯', 'ただ', 1),
      seen('子', 'こ', 2),
      seen('猫', 'ねこ', 1),
      seen('かぐや', 'かぐや', 3, { partOfSpeech: 'verb', pos1: '動詞|助詞', headwordReading: '' }),
    ]);
    // A later session already matched the name on its own.
    recordLine(db, 'K-ON', [seen('唯', 'ゆい', 5, { isName: true })]);
    const other = recordLine(db, 'Other', [seen('唯', 'ゆい', 7)]);
    db.prepare('UPDATE imm_anime SET anilist_id = 7791 WHERE anime_id = ?').run(show.animeId);
    const totals = () =>
      db
        .prepare(
          `SELECT (SELECT SUM(frequency) FROM imm_words) AS words,
             (SELECT SUM(occurrence_count) FROM imm_word_line_occurrences) AS sightings`,
        )
        .all();
    const before = totals();
    const names = [
      { term: '唯', reading: 'ユイ' },
      { term: '子', reading: '' },
      { term: 'かぐや', reading: 'かぐや' },
    ];

    assert.equal(moveCharacterNames(db, 7791, names), 7);

    assert.deepEqual(totals(), before);
    const countable = (animeId: number) =>
      getCountableWords(db, { animeId })
        .map((row) => `${row.headword}/${row.reading}:${row.seen}`)
        .sort();
    assert.deepEqual(countable(show.animeId), ['唯/ただ:1', '子/こ:2', '猫/ねこ:1'].sort());
    assert.deepEqual(countable(other.animeId), ['唯/ゆい:7']);
    assert.deepEqual(
      getDictionaryWordPage(db, null, wordQuery)
        .rows.filter((row) => row.isName)
        .map((row) => [row.headword, row.seen]),
      [
        ['唯', 9],
        ['かぐや', 3],
      ],
    );
    assert.equal(moveCharacterNames(db, 7791, names), 0);
  });
});

test('a name fix covers the replayed season and nothing else in a title that holds several', () => {
  withDb((db) => {
    const word = [seen('空', 'そら', 1)];
    const season = (video: string, parsedSeason: number, storedId: number | null) => {
      const { videoId } = recordLine(db, video, word);
      db.prepare('UPDATE imm_videos SET anime_id = 1, parsed_season = ? WHERE video_id = ?').run(
        parsedSeason,
        videoId,
      );
      if (storedId !== null) {
        db.prepare(
          "INSERT INTO imm_media_art(video_id, anilist_id, fetched_at_ms) VALUES (?, ?, '1')",
        ).run(videoId, storedId);
      }
      return videoId;
    };
    const first = season('S1', 1, null);
    const second = season('S2', 2, 102);
    // Stats filed season 3 under season 1's id, while its dictionary is for 103.
    const third = [season('S3E1', 3, 101), season('S3E2', 3, 101)];
    db.exec('UPDATE imm_anime SET anilist_id = 101 WHERE anime_id = 1');
    const names = [{ term: '空', reading: 'そら' }];
    const left = () =>
      [first, second, ...third].filter((videoId) => getCountableWords(db, { videoId }).length > 0);

    // Seasons 1 and 3 share an id, so without a playing episode it could mean either.
    assert.equal(moveCharacterNames(db, 101, names), 0);
    assert.equal(moveCharacterNames(db, 101, names, first), 1);
    assert.deepEqual(left(), [second, ...third]);
    assert.equal(moveCharacterNames(db, 102, names, second), 1);
    assert.deepEqual(left(), third);
    assert.equal(moveCharacterNames(db, 103, names), 0);
    assert.equal(moveCharacterNames(db, 103, names, third[1]), 2);
    assert.deepEqual(left(), []);
  });
});

test('a name fix matches either kana and keeps the dates of an undated sighting', () => {
  withDb((db) => {
    const { animeId } = recordLine(db, 'Show', [
      seen('ゆい', 'ゆい', 1, { isName: true }),
      seen('ゆい', 'ゆい', 2),
      seen('かぐや', 'かぐや', 1),
    ]);
    db.prepare('UPDATE imm_anime SET anilist_id = 1 WHERE anime_id = ?').run(animeId);
    db.exec(`
      UPDATE imm_word_line_occurrences SET seen_ms = NULL;
      UPDATE imm_subtitle_lines SET CREATED_DATE = NULL, LAST_UPDATE_DATE = NULL;
      UPDATE imm_words SET first_seen = 10, last_seen = 20;
    `);

    const names = [
      { term: 'ユイ', reading: 'ゆい' },
      { term: 'かぐや', reading: 'かぐや' },
    ];
    assert.equal(moveCharacterNames(db, 1, names), 3);

    assert.deepEqual(
      db
        .prepare(
          'SELECT word, first_seen AS first, last_seen AS last, frequency FROM imm_words ORDER BY frequency',
        )
        .all(),
      [
        { word: 'かぐや', first: 10, last: 20, frequency: 1 },
        { word: 'ゆい', first: 10, last: 20, frequency: 3 },
      ],
    );
  });
});

test('a hidden form stays out of its word everywhere', () => {
  withDb((db) => {
    recordLine(db, 'Show', [
      seen('食べる', 'たべる', 1),
      seen('食べる', 'たべた', 2, { word: '食べた' }),
      seen('食べる', 'べる', 4, { word: 'べる', pos1: '助詞', partOfSpeech: 'particle' }),
    ]);
    const row = getDictionaryWordPage(db, null, wordQuery).rows[0]!;
    assert.equal(row.seen, 3);
    assert.equal(getWordDetail(db, row.wordId)?.frequency, 3);
    assert.equal(getWordAnimeAppearances(db, row.wordId)[0]?.occurrenceCount, 3);
    assert.equal(getWordOccurrences(db, '食べる', '', '', 10, 0, 'word').length, 2);

    replaceStatsExcludedWords(db, [{ headword: '食べる', word: '食べる', reading: '' }]);
    assert.deepEqual(getVocabularyStats(db), []);
  });
});

test('new words this week use the same cutoff on Overview and Vocabulary', () => {
  withDb((db) => {
    recordLine(db, 'Show', [seen('猫', 'ねこ', 1), seen('犬', 'いぬ', 1)]);
    const weekStartSec = getShiftedLocalDaySec(db, String(Date.now()), -7);
    const setFirstSeen = db.prepare('UPDATE imm_words SET first_seen = ? WHERE headword = ?');
    setFirstSeen.run(weekStartSec + 60, '猫');
    setFirstSeen.run(weekStartSec - 60, '犬');
    assert.equal(getVocabularySummary(db, null).newThisWeek, 1);
    assert.equal(getQueryHints(db).newWordsThisWeek, 1);
  });
});

test('a word first seen as a suffix becomes vocabulary once it is seen as a noun', () => {
  withDb((db) => {
    const stmts = createTrackerPreparedStatements(db);
    const sight = (pos2: string) =>
      recordWord(stmts, ['声', '声', 'こえ', 'noun', '名詞', pos2, '', 1, 1]);
    const visible = () =>
      (
        db.prepare('SELECT vocabulary_visible AS visible, pos2 FROM imm_words').all() as Array<{
          visible: number;
          pos2: string;
        }>
      )[0];

    sight('接尾');
    assert.deepEqual({ ...visible() }, { visible: 0, pos2: '接尾' });
    sight('一般');
    assert.deepEqual({ ...visible() }, { visible: 1, pos2: '一般' });
    sight('接尾');
    assert.deepEqual({ ...visible() }, { visible: 1, pos2: '一般' });
  });
});

for (const { name, row, visible } of [
  {
    name: 'a pronoun with a particle',
    row: ['それは', 'それは', 'それは', '名詞|助詞', '代名詞|係助詞'],
    visible: false,
  },
  {
    name: 'particles read as a rare word',
    row: ['がい', '害', 'がい', '助詞|動詞', '格助詞|自立'],
    visible: false,
  },
  {
    name: 'an adverb with a particle in the dictionary',
    row: ['すぐに', 'すぐに', 'すぐに', '副詞|助詞', '助詞類接続|格助詞'],
    visible: true,
  },
  {
    name: 'a kana noun with an honorific prefix',
    row: ['おばあちゃん', 'おばあちゃん', 'おばあちゃん', '接頭詞|名詞', '名詞接続|一般'],
    visible: true,
  },
  {
    name: 'a phrase written with kanji',
    row: ['気になる', '気になる', 'きになる', '名詞|助詞|動詞', '一般|格助詞|自立'],
    visible: true,
  },
] as const) {
  test(`${name} is ${visible ? '' : 'not '}vocabulary`, () => {
    const [word, headword, reading, pos1, pos2] = row;
    assert.equal(
      isVocabularyStatsRowVisible({
        word,
        headword,
        reading,
        headwordReading: reading,
        partOfSpeech: 'other',
        pos1,
        pos2,
      }),
      visible,
    );
  });
}

test('a word moved into a hidden name row stays listed', () => {
  withDb((db) => {
    const { animeId } = recordLine(db, 'Show', [
      seen('ああ', 'ああ', 1, { isName: true, pos2: '固有名詞|一般' }),
      seen('ああ', 'ああ', 2),
    ]);
    db.prepare('UPDATE imm_anime SET anilist_id = 1 WHERE anime_id = ?').run(animeId);
    const names = () =>
      getDictionaryWordPage(db, null, wordQuery)
        .rows.filter((row) => row.isName)
        .map((row) => row.seen);
    assert.deepEqual(names(), []);

    moveCharacterNames(db, 1, [{ term: 'ああ', reading: 'ああ' }]);

    assert.deepEqual(names(), [3]);
  });
});

test('a character name is vocabulary whatever MeCab tagged it as', () => {
  const kaguya = { word: 'かぐや', headword: 'かぐや', reading: 'かぐや', pos1: '動詞|助詞' };
  assert.equal(isVocabularyStatsRowVisible({ ...kaguya, isName: 1 }), true);
  assert.equal(isVocabularyStatsRowVisible(kaguya), false);
});

test('stored words match Anki by the overlay rules', () => {
  const state = {
    version: 3 as const,
    refreshedAtMs: 1,
    scope: 'deck:test',
    notes: {
      '1': [{ word: '床', reading: 'ゆか' }],
      '2': [{ word: 'たべる', reading: null }],
      '3': [{ word: '猫', reading: 'ねこ' }],
      '4': [{ word: '警告', reading: 'けいこく' }],
      '5': [{ word: 'かえって', reading: 'かえって' }],
      '6': [{ word: 'ください', reading: 'ください' }],
    },
  };
  const word = (surface: string, headword: string, reading: string, headwordReading: string) => ({
    surface,
    headword,
    reading,
    headwordReading,
  });
  const isKnown = createKnownWordMatcher({ state, matchMode: 'headword' });

  assert.equal(isKnown(word('床', '床', 'ゆか', 'ゆか')), true);
  assert.equal(isKnown(word('とこ', '床', 'とこ', 'とこ')), false, 'same spelling, other reading');
  assert.equal(isKnown(word('床', '床', '', '')), true, 'an old row without a reading');
  assert.equal(isKnown(word('食べた', '食べる', 'たべた', 'たべる')), true, 'mined in kana');
  assert.equal(isKnown(word('帰って', '帰る', 'かえって', 'かえる')), false, 'sounds like another');
  assert.equal(isKnown(word('帰って', '帰る', 'かえって', '')), false, 'an old inflected row');
  assert.equal(isKnown(word('ください', '下さい', 'ください', '')), true, 'an old kana spelling');
  assert.equal(isKnown(word('ネコ', 'ネコ', 'ネコ', 'ネコ')), true, 'seen in kana');
  assert.equal(isKnown(word('渓谷', '渓谷', 'けいこく', 'けいこく')), false, 'same reading only');

  const surfaceOnly = createKnownWordMatcher({ state, matchMode: 'surface' });
  assert.equal(surfaceOnly(word('猫ちゃん', '猫', 'ねこちゃん', 'ねこ')), false);
});

test('upgrading keeps word ids and links, and fills in dictionary readings', () => {
  withDb((db) => {
    recordLine(db, 'Show', [
      seen('食べる', 'たべる', 1),
      seen('食べる', 'たべた', 2, { word: '食べた', headwordReading: '' }),
      seen('この世', 'よ', 1),
      seen('田中', 'たなか', 1, { pos2: '固有名詞|一般' }),
    ]);
    const snapshot = () => ({
      words: db
        .prepare('SELECT id, headword, word, reading, frequency FROM imm_words ORDER BY id')
        .all(),
      links: db.prepare('SELECT * FROM imm_word_line_occurrences ORDER BY word_id').all(),
    });
    const before = snapshot();

    // Put the table back to its schema 30 shape.
    db.exec(`
      PRAGMA foreign_keys = OFF;
      CREATE TABLE old_words(
        id INTEGER PRIMARY KEY AUTOINCREMENT, headword TEXT, word TEXT, reading TEXT,
        part_of_speech TEXT, pos1 TEXT, pos2 TEXT, pos3 TEXT, first_seen REAL, last_seen REAL,
        frequency INTEGER, frequency_rank INTEGER, vocabulary_visible INTEGER NOT NULL DEFAULT 1,
        UNIQUE(headword, word, reading)
      );
      INSERT INTO old_words SELECT id, headword, word, reading, part_of_speech, pos1, pos2, pos3,
        first_seen, last_seen, frequency, frequency_rank, vocabulary_visible FROM imm_words;
      DROP TABLE imm_words;
      ALTER TABLE old_words RENAME TO imm_words;
      UPDATE imm_schema_version SET schema_version = ${SCHEMA_VERSION - 1};
      PRAGMA foreign_keys = ON;
    `);
    ensureSchema(db);

    assert.deepEqual(snapshot(), before);
    assert.deepEqual(db.prepare('PRAGMA foreign_key_check').all(), []);
    assert.deepEqual(
      (
        db
          .prepare(
            'SELECT headword_reading AS reading, is_name AS isName FROM imm_words ORDER BY id',
          )
          .all() as Array<{ reading: string; isName: number }>
      ).map((row) => [row.reading, row.isName]),
      [
        ['たべる', 0],
        ['たべる', 0],
        ['', 0],
        ['たなか', 1],
      ],
    );
    // The rebuilt table still feeds the daily totals.
    rebuildLexicalDailyRollups(db);
    recordLine(db, 'Show', [seen('鳥', 'とり', 1)]);
    assert.equal(getVocabularyChartData(db).newWordsTimeline[0]?.wordCount, 4);
  });
});

test('a dictionary reading is only filled in when it fits how the form was read', () => {
  const row = (headword: string, word: string, reading: string, isName = 0) => ({
    headword,
    word,
    reading,
    isName,
  });
  const rows = [
    row('開く', '開く', 'あく'),
    row('開く', '開いた', 'ひらいた'),
    row('空く', '空く', 'あく'),
    row('空く', '空く', 'すく'),
    row('空く', '空いた', 'すいた'),
    row('止める', '止める', 'とめる'),
    row('止める', '止めた', 'とどめた'),
    row('止める', 'とどめた', ''),
    row('止める', '止めて', 'と'),
    row('入る', '入る', 'はいる'),
    row('入る', '入った', 'い'),
    row('お願い', 'お願い', 'おねがい'),
    row('お願い', 'お願い', 'ねがい'),
    row('分', '分', 'ぶ'),
    row('分', 'ぶん', 'ぶん'),
    row('愛する', '愛する', 'あいする'),
    row('愛する', 'あいして', ''),
    row('察する', '察する', 'サッスル'),
    row('察する', 'さっして', ''),
    row('為る', '為る', 'する'),
    row('為る', 'なった', ''),
    row('する', 'する', 'する'),
    row('する', 'してた', ''),
    row('走', '走', 'かける', 1),
    row('走', '走った', 'はしった'),
    row('食べる', '食べる', 'タベル'),
    row('食べる', '食べる', 'たべる'),
    row('食べる', 'たべた', ''),
    row('この世', 'この世', 'このよ'),
    row('この世', 'この世', 'よ'),
    row('笑い声', '笑い声', 'わらいごえ'),
    row('笑い声', '笑い声', 'わらごえ'),
  ];
  const resolve = createHeadwordReadingResolver(rows);

  assert.deepEqual(
    rows.map((entry) => `${entry.word}/${entry.reading}: ${resolve(entry)}`),
    [
      '開く/あく: あく',
      '開いた/ひらいた: ',
      '空く/あく: あく',
      '空く/すく: すく',
      '空いた/すいた: すく',
      '止める/とめる: とめる',
      '止めた/とどめた: ',
      'とどめた/: ',
      '止めて/と: とめる',
      '入る/はいる: はいる',
      '入った/い: ',
      'お願い/おねがい: おねがい',
      'お願い/ねがい: おねがい',
      '分/ぶ: ぶ',
      'ぶん/ぶん: ',
      '愛する/あいする: あいする',
      'あいして/: あいする',
      '察する/サッスル: サッスル',
      'さっして/: サッスル',
      '為る/する: する',
      'なった/: ',
      'する/する: する',
      'してた/: する',
      '走/かける: かける',
      '走った/はしった: ',
      '食べる/タベル: タベル',
      '食べる/たべる: たべる',
      'たべた/: たべる',
      'この世/このよ: このよ',
      'この世/よ: このよ',
      '笑い声/わらいごえ: わらいごえ',
      '笑い声/わらごえ: わらいごえ',
    ],
  );
});

test('a new sighting corrects the dictionary reading the upgrade filled in', () => {
  withDb((db) => {
    const opened = { word: '入った', headwordReading: 'いる' };
    recordLine(db, 'Show', [seen('入る', 'はいった', 1, opened)]);
    const reading = () => db.prepare('SELECT headword_reading AS reading FROM imm_words').all();

    recordLine(db, 'Show', [seen('入る', 'はいった', 1, { ...opened, headwordReading: 'はいる' })]);
    assert.deepEqual(reading(), [{ reading: 'はいる' }]);
    recordLine(db, 'Show', [seen('入る', 'はいった', 1, { ...opened, headwordReading: '' })]);
    assert.deepEqual(reading(), [{ reading: 'はいる' }]);
  });
});
