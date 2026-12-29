import test from 'node:test';
import assert from 'node:assert/strict';
import fs from 'node:fs';
import os from 'node:os';
import path from 'node:path';
import { Database } from '../immersion-tracker/sqlite';
import { getQueryHints } from '../immersion-tracker/query-sessions';
import { ensureSchema } from '../immersion-tracker/storage';
import { mergeSnapshotIntoDb } from './merge';

const BASE_MS = 1_700_000_000_000;
const DAY_MS = 86_400_000;

/**
 * Build a database holding one anime, one episode, one ended session and a
 * single word occurrence.
 *
 * `legacyOccurrences` reproduces a peer whose schema predates the denormalised
 * `seen_ms` column, so the merge has to recover the timestamp from the line.
 */
function buildDb(
  dir: string,
  name: string,
  options: { word: string; seenMs: number; legacyOccurrences: boolean },
): string {
  const dbPath = path.join(dir, name);
  const db = new Database(dbPath);
  ensureSchema(db);
  db.exec(`
    INSERT INTO imm_anime(anime_id, normalized_title_key, canonical_title, CREATED_DATE, LAST_UPDATE_DATE)
      VALUES (1, 'key-${name}', 'Show ${name}', ${BASE_MS}, ${BASE_MS});
    INSERT INTO imm_videos(video_id, video_key, anime_id, canonical_title, source_type, watched, duration_ms, CREATED_DATE, LAST_UPDATE_DATE)
      VALUES (1, 'video-${name}', 1, 'Episode 1', 1, 1, 1440000, ${BASE_MS}, ${BASE_MS});
    INSERT INTO imm_sessions(session_id, session_uuid, video_id, started_at_ms, ended_at_ms, status, CREATED_DATE, LAST_UPDATE_DATE)
      VALUES (1, 'uuid-${name}', 1, '${options.seenMs}', '${options.seenMs + 1000}', 2, ${BASE_MS}, ${BASE_MS});
    INSERT INTO imm_subtitle_lines(line_id, session_id, video_id, anime_id, line_index, text, CREATED_DATE, LAST_UPDATE_DATE)
      VALUES (1, 1, 1, 1, 0, 'line', ${options.seenMs}, ${options.seenMs});
    INSERT INTO imm_words(id, headword, word, reading, part_of_speech, pos1, first_seen, last_seen, frequency)
      VALUES (1, '${options.word}', '${options.word}', '', 'noun', '名詞',
              ${Math.floor(options.seenMs / 1000)}, ${Math.floor(options.seenMs / 1000)}, 1);
  `);
  db.exec(
    options.legacyOccurrences
      ? 'INSERT INTO imm_word_line_occurrences(line_id, word_id, occurrence_count) VALUES (1, 1, 1)'
      : `INSERT INTO imm_word_line_occurrences(line_id, word_id, occurrence_count, seen_ms) VALUES (1, 1, 1, ${options.seenMs})`,
  );
  db.close();
  return dbPath;
}

/** Adds a session with one sighting of a word. The same id is the same session on every machine. */
function addSession(dbPath: string, id: number, seenMs: number, wordId = 1): void {
  const db = new Database(dbPath);
  db.exec(`
    INSERT INTO imm_sessions(session_id, session_uuid, video_id, started_at_ms, ended_at_ms, status, CREATED_DATE, LAST_UPDATE_DATE)
      VALUES (${id}, 'uuid-new-${id}', 1, '${seenMs}', '${seenMs + 1000}', 2, ${BASE_MS}, ${BASE_MS});
    INSERT INTO imm_subtitle_lines(line_id, session_id, video_id, anime_id, line_index, text, CREATED_DATE, LAST_UPDATE_DATE)
      VALUES (${id}, ${id}, 1, 1, 0, 'line', ${seenMs}, ${seenMs});
    INSERT INTO imm_word_line_occurrences(line_id, word_id, occurrence_count, seen_ms)
      VALUES (${id}, ${wordId}, 1, ${seenMs});
    UPDATE imm_words SET frequency = frequency + 1, last_seen = ${seenMs / 1000} WHERE id = ${wordId};
  `);
  db.close();
}

function mergedOccurrences(dbPath: string): Array<{ word: string; seenMs: number | null }> {
  const db = new Database(dbPath);
  try {
    return db
      .prepare(
        `SELECT w.word AS word, o.seen_ms AS seenMs
         FROM imm_word_line_occurrences o
         JOIN imm_words w ON w.id = o.word_id
         ORDER BY w.word`,
      )
      .all() as Array<{ word: string; seenMs: number | null }>;
  } finally {
    db.close();
  }
}

test('sync imports lookup counters and user events while a peer still has legacy checks', () => {
  const dir = fs.mkdtempSync(path.join(os.tmpdir(), 'sm-sync-events-'));
  try {
    const options = { word: '猫', seenMs: BASE_MS, legacyOccurrences: false };
    const local = buildDb(dir, 'local.sqlite', options);
    const remote = buildDb(dir, 'remote.sqlite', options);
    const peer = new Database(remote);
    peer.exec(`UPDATE imm_subtitle_lines SET anime_id=NULL; UPDATE imm_sessions SET lookup_count=12,lookup_hits=5;
      INSERT INTO imm_session_events(session_id,ts_ms,event_type) VALUES(1,1000,3),(1,1001,9)`);
    peer.close();
    assert.equal(mergeSnapshotIntoDb(local, remote).eventsAdded, 1);
    const db = new Database(local);
    try {
      assert.ok(
        db
          .prepare(
            `SELECT 1 FROM imm_subtitle_lines l JOIN imm_videos v USING(video_id)
          WHERE v.video_key='video-remote.sqlite' AND l.anime_id=v.anime_id`,
          )
          .get(),
      );
      assert.ok(
        db
          .prepare(
            'SELECT 1 FROM imm_sessions s JOIN imm_session_events e USING(session_id) WHERE s.lookup_count=12 AND s.lookup_hits=5 AND e.event_type=9',
          )
          .get(),
      );
    } finally {
      db.close();
    }
  } finally {
    fs.rmSync(dir, { recursive: true, force: true });
  }
});

test('sync keeps names apart from words and adopts POS tags that make a word vocabulary', () => {
  const dir = fs.mkdtempSync(path.join(os.tmpdir(), 'sm-sync-names-'));
  try {
    const options = { word: '声', seenMs: BASE_MS, legacyOccurrences: false };
    const local = buildDb(dir, 'local.sqlite', options);
    const remote = buildDb(dir, 'remote.sqlite', options);
    const seed = (dbPath: string, sql: string) => {
      const db = new Database(dbPath);
      db.exec(sql);
      db.close();
    };
    seed(local, "UPDATE imm_words SET pos2 = '接尾', vocabulary_visible = 0");
    seed(
      remote,
      `UPDATE imm_words SET pos2 = '一般', headword_reading = 'こえ';
      INSERT INTO imm_words(id, headword, word, reading, is_name, frequency)
        VALUES (2, '声', '声', '', 1, 3);
      INSERT INTO imm_word_line_occurrences(line_id, word_id, occurrence_count) VALUES (1, 2, 3);`,
    );

    mergeSnapshotIntoDb(local, remote);

    const db = new Database(local);
    try {
      assert.deepEqual(
        db
          .prepare(
            `SELECT is_name, pos2, headword_reading, vocabulary_visible, frequency
             FROM imm_words ORDER BY is_name`,
          )
          .all(),
        [
          {
            is_name: 0,
            pos2: '一般',
            headword_reading: 'こえ',
            vocabulary_visible: 1,
            frequency: 2,
          },
          { is_name: 1, pos2: null, headword_reading: '', vocabulary_visible: 1, frequency: 3 },
        ],
      );
    } finally {
      db.close();
    }
  } finally {
    fs.rmSync(dir, { recursive: true, force: true });
  }
});

test('sync takes the dictionary reading of the latest sighting', () => {
  const dir = fs.mkdtempSync(path.join(os.tmpdir(), 'sm-sync-reading-'));
  try {
    for (const [localSeenMs, expected] of [
      [BASE_MS - DAY_MS, 'はいる'],
      [BASE_MS + DAY_MS, 'いる'],
    ] as const) {
      const options = { word: '入る', legacyOccurrences: false };
      const local = buildDb(dir, `local-${expected}`, { ...options, seenMs: localSeenMs });
      const remote = buildDb(dir, `remote-${expected}`, { ...options, seenMs: BASE_MS });
      for (const [dbPath, reading] of [
        [local, 'いる'],
        [remote, 'はいる'],
      ] as const) {
        const db = new Database(dbPath);
        db.prepare('UPDATE imm_words SET headword_reading = ?').run(reading);
        // Becoming visible through the peer's POS must not bring its older reading along.
        if (dbPath === local) db.exec("UPDATE imm_words SET pos2 = '接尾', vocabulary_visible = 0");
        db.close();
      }

      mergeSnapshotIntoDb(local, remote);

      const db = new Database(local);
      try {
        assert.deepEqual(db.prepare('SELECT headword_reading AS reading FROM imm_words').all(), [
          { reading: expected },
        ]);
      } finally {
        db.close();
      }
    }
  } finally {
    fs.rmSync(dir, { recursive: true, force: true });
  }
});

test('sync counts and dates a shared session once when only one machine made its word a name', () => {
  const dir = fs.mkdtempSync(path.join(os.tmpdir(), 'sm-sync-shared-'));
  try {
    const options = { word: '唯', seenMs: BASE_MS, legacyOccurrences: false };
    const words = (dbPath: string) => {
      const db = new Database(dbPath);
      try {
        return db
          .prepare(
            `SELECT is_name AS isName, frequency, SUM(occurrence_count) AS sightings,
               (first_seen - ${BASE_MS / 1000}) / 86400 AS firstDay
             FROM imm_words w JOIN imm_word_line_occurrences o ON o.word_id = w.id
             GROUP BY w.id ORDER BY is_name`,
          )
          .all();
      } finally {
        db.close();
      }
    };
    for (const fixed of ['local', 'remote']) {
      const local = buildDb(dir, `local-${fixed}.sqlite`, options);
      const remote = buildDb(dir, `remote-${fixed}.sqlite`, options);
      const db = new Database(fixed === 'local' ? local : remote);
      db.exec('UPDATE imm_words SET is_name = 1');
      db.close();
      const peer = new Database(remote);
      peer.exec(`UPDATE imm_sessions SET session_uuid = 'uuid-local-${fixed}.sqlite'`);
      peer.close();

      const shared = { isName: fixed === 'local' ? 1 : 0, frequency: 1, sightings: 1, firstDay: 0 };
      const expected = (sightings: number) => {
        const synced = { isName: 1 - shared.isName, frequency: sightings, sightings, firstDay: 1 };
        return fixed === 'local' ? [synced, shared] : [shared, synced];
      };
      addSession(remote, 2, BASE_MS + DAY_MS);
      for (let run = 0; run < 2; run += 1) {
        mergeSnapshotIntoDb(local, remote);
        assert.deepEqual(words(local), expected(1), `${fixed}, sync ${run + 1}`);
      }
      // The row exists now, so this goes through the update instead of the insert.
      addSession(remote, 3, BASE_MS + 2 * DAY_MS);
      mergeSnapshotIntoDb(local, remote);
      assert.deepEqual(words(local), expected(2), `${fixed}, later session`);
    }
  } finally {
    fs.rmSync(dir, { recursive: true, force: true });
  }
});

test('sync ignores the last date of a session stored here under a name', () => {
  const dir = fs.mkdtempSync(path.join(os.tmpdir(), 'sm-sync-last-'));
  try {
    const options = { word: '唯', seenMs: BASE_MS, legacyOccurrences: false };
    const local = buildDb(dir, 'local.sqlite', options);
    const remote = buildDb(dir, 'remote.sqlite', options);
    const setUp = new Database(local);
    setUp.exec(
      "INSERT INTO imm_words(id, headword, word, reading, is_name, frequency) VALUES (2, '唯', '唯', '', 1, 0)",
    );
    setUp.close();
    addSession(local, 2, BASE_MS + 2 * DAY_MS, 2);
    addSession(remote, 3, BASE_MS + DAY_MS);
    addSession(remote, 2, BASE_MS + 2 * DAY_MS);

    mergeSnapshotIntoDb(local, remote);

    const db = new Database(local);
    try {
      assert.deepEqual(
        db
          .prepare(
            `SELECT is_name AS isName, (last_seen - ${BASE_MS / 1000}) / 86400 AS lastDay
             FROM imm_words ORDER BY is_name`,
          )
          .all(),
        [
          { isName: 0, lastDay: 1 },
          { isName: 1, lastDay: 2 },
        ],
      );
    } finally {
      db.close();
    }
  } finally {
    fs.rmSync(dir, { recursive: true, force: true });
  }
});

test('sync applies the current vocabulary rules to a peer that has not rechecked its words', () => {
  const dir = fs.mkdtempSync(path.join(os.tmpdir(), 'sm-sync-visibility-'));
  try {
    const local = buildDb(dir, 'local.sqlite', {
      word: '猫',
      seenMs: BASE_MS,
      legacyOccurrences: false,
    });
    const remote = buildDb(dir, 'remote.sqlite', {
      word: 'それは',
      seenMs: BASE_MS,
      legacyOccurrences: false,
    });
    const peer = new Database(remote);
    peer.exec("UPDATE imm_words SET pos1 = '名詞|助詞', pos2 = '代名詞|係助詞'");
    peer.close();

    mergeSnapshotIntoDb(local, remote);

    const db = new Database(local);
    try {
      assert.deepEqual(
        db.prepare("SELECT vocabulary_visible FROM imm_words WHERE word = 'それは'").all(),
        [{ vocabulary_visible: 0 }],
      );
    } finally {
      db.close();
    }
  } finally {
    fs.rmSync(dir, { recursive: true, force: true });
  }
});

test('sync converts millisecond dates from a peer that has not repaired them', () => {
  const dir = fs.mkdtempSync(path.join(os.tmpdir(), 'sm-sync-seen-'));
  try {
    const options = { word: '猫', seenMs: BASE_MS, legacyOccurrences: false };
    const local = buildDb(dir, 'local.sqlite', options);
    const earlierMs = BASE_MS - DAY_MS;
    const remote = buildDb(dir, 'remote.sqlite', { ...options, seenMs: earlierMs });
    const seed = (dbPath: string, sql: string) => {
      const db = new Database(dbPath);
      db.exec(sql);
      db.close();
    };
    seed(
      local,
      `INSERT INTO imm_kanji(id, kanji, first_seen, last_seen, frequency)
        VALUES (1, '猫', ${BASE_MS / 1000}, ${BASE_MS / 1000}, 1)`,
    );
    // The peer shares 猫 with this database and adds 犬.
    seed(
      remote,
      `INSERT INTO imm_words(id, headword, word, reading, frequency) VALUES (2, '犬', '犬', '', 1);
      UPDATE imm_words SET first_seen = ${earlierMs}, last_seen = ${earlierMs};
      INSERT INTO imm_word_line_occurrences(line_id, word_id, occurrence_count, seen_ms)
        VALUES (1, 2, 1, ${earlierMs});
      INSERT INTO imm_kanji(id, kanji, first_seen, last_seen, frequency)
        VALUES (1, '猫', ${earlierMs}, ${earlierMs}, 1), (2, '犬', ${earlierMs}, ${earlierMs}, 1);
      INSERT INTO imm_kanji_line_occurrences(line_id, kanji_id, occurrence_count, seen_ms)
        VALUES (1, 1, 1, ${earlierMs}), (1, 2, 1, ${earlierMs})`,
    );

    mergeSnapshotIntoDb(local, remote);

    const db = new Database(local);
    try {
      const expected = [
        { text: '犬', first: earlierMs / 1000, last: earlierMs / 1000 },
        { text: '猫', first: earlierMs / 1000, last: BASE_MS / 1000 },
      ];
      for (const [table, column] of [
        ['imm_words', 'word'],
        ['imm_kanji', 'kanji'],
      ]) {
        const rows = db
          .prepare(
            `SELECT ${column} AS text, first_seen AS first, last_seen AS last FROM ${table} ORDER BY text`,
          )
          .all();
        assert.deepEqual(rows, expected, table);
      }
      assert.equal(getQueryHints(db).newWordsToday, 0);
    } finally {
      db.close();
    }
  } finally {
    fs.rmSync(dir, { recursive: true, force: true });
  }
});

test('sync keeps the earliest date when this database still stores milliseconds', () => {
  const dir = fs.mkdtempSync(path.join(os.tmpdir(), 'sm-sync-unrepaired-'));
  try {
    const options = { word: '猫', seenMs: BASE_MS, legacyOccurrences: false };
    const local = buildDb(dir, 'local.sqlite', options);
    const laterMs = BASE_MS + DAY_MS;
    const remote = buildDb(dir, 'remote.sqlite', { ...options, seenMs: laterMs });
    const db = new Database(local);
    try {
      db.exec(`UPDATE imm_words SET first_seen = ${BASE_MS}, last_seen = ${BASE_MS}`);
      mergeSnapshotIntoDb(local, remote);
      assert.deepEqual(
        db.prepare('SELECT first_seen AS first, last_seen AS last FROM imm_words').all(),
        [{ first: BASE_MS / 1000, last: laterMs / 1000 }],
      );
    } finally {
      db.close();
    }
  } finally {
    fs.rmSync(dir, { recursive: true, force: true });
  }
});

for (const legacyOccurrences of [false, true]) {
  const label = legacyOccurrences ? 'a peer predating the seen_ms column' : 'a current peer';

  test(`sync merge carries occurrence timestamps in from ${label}`, { timeout: 15_000 }, () => {
    const dir = fs.mkdtempSync(path.join(os.tmpdir(), 'subminer-merge-occurrences-test-'));
    try {
      const local = buildDb(dir, 'local.sqlite', {
        word: '猫',
        seenMs: BASE_MS,
        legacyOccurrences: false,
      });
      const remoteSeenMs = BASE_MS + 5 * DAY_MS;
      const remote = buildDb(dir, 'remote.sqlite', {
        word: '犬',
        seenMs: remoteSeenMs,
        legacyOccurrences,
      });

      mergeSnapshotIntoDb(local, remote);

      const rows = mergedOccurrences(local);
      assert.equal(rows.length, 2, 'local and remote occurrences both survive the merge');
      for (const row of rows) {
        assert.ok(row.seenMs, `${row.word} must carry a timestamp so aggregates stay index-only`);
      }
      assert.equal(
        Number(rows.find((row) => row.word === '犬')?.seenMs),
        remoteSeenMs,
        "the remote line's own timestamp is preserved rather than stamped with merge time",
      );
    } finally {
      fs.rmSync(dir, { recursive: true, force: true });
    }
  });
}

test('sync preserves the YouTube media kind when adding a channel', () => {
  const dir = fs.mkdtempSync(path.join(os.tmpdir(), 'subminer-sync-youtube-'));
  try {
    const localPath = buildDb(dir, 'local.sqlite', {
      word: '猫',
      seenMs: BASE_MS,
      legacyOccurrences: false,
    });
    const remotePath = buildDb(dir, 'remote.sqlite', {
      word: '犬',
      seenMs: BASE_MS,
      legacyOccurrences: false,
    });
    const remote = new Database(remotePath);
    remote.exec("UPDATE imm_anime SET media_kind = 'youtube'");
    remote.close();
    mergeSnapshotIntoDb(localPath, remotePath);
    const local = new Database(localPath);
    try {
      const row = local
        .prepare(
          "SELECT media_kind FROM imm_anime WHERE normalized_title_key = 'key-remote.sqlite'",
        )
        .get();
      assert.ok(row && typeof row === 'object' && 'media_kind' in row);
      assert.equal(row.media_kind, 'youtube');
    } finally {
      local.close();
    }
  } finally {
    fs.rmSync(dir, { recursive: true, force: true });
  }
});

test('sync separates same-title kinds and repairs only identifiable legacy channels', () => {
  const dir = fs.mkdtempSync(path.join(os.tmpdir(), 'subminer-sync-kinds-'));
  const localPath = buildDb(dir, 'local', {
    word: 'local',
    seenMs: BASE_MS,
    legacyOccurrences: false,
  });
  const remotePath = buildDb(dir, 'remote', {
    word: 'remote',
    seenMs: BASE_MS,
    legacyOccurrences: false,
  });
  try {
    const local = new Database(localPath);
    local.exec(`UPDATE imm_anime SET normalized_title_key = 'shared', anilist_id = 42;
      INSERT INTO imm_anime(anime_id, normalized_title_key, canonical_title, metadata_json, title_english, LAST_UPDATE_DATE)
        VALUES (2, 'legacy', 'Local channel', '{"source":"youtube-channel"}', 'Keep local', '9999999999999');
      UPDATE imm_anime SET anilist_id = 99 WHERE anime_id = 2;
      INSERT INTO imm_anime(anime_id, normalized_title_key, canonical_title, media_kind, anilist_id)
        VALUES (3, 'other shared', 'Channel with bad ID', 'youtube', 77);`);
    local.close();
    const remote = new Database(remotePath);
    remote.exec(`UPDATE imm_anime SET normalized_title_key = 'shared', media_kind = 'youtube', anilist_id = 42;
      INSERT INTO imm_anime(anime_id, normalized_title_key, canonical_title, media_kind, title_english, description, LAST_UPDATE_DATE)
        VALUES (2, 'legacy', 'Remote channel', 'youtube', 'Remote title', 'Fill missing', '1');
      INSERT INTO imm_anime(anime_id, normalized_title_key, canonical_title, media_kind, anilist_id)
        VALUES (3, 'other shared', 'Real anime', 'anime', 77);`);
    remote.close();
    mergeSnapshotIntoDb(localPath, remotePath);
    mergeSnapshotIntoDb(localPath, remotePath);
    const db = new Database(localPath);
    try {
      const rows = db
        .prepare(
          'SELECT media_kind FROM imm_anime WHERE normalized_title_key = ? ORDER BY media_kind',
        )
        .all('shared');
      assert.deepEqual(rows, [{ media_kind: 'anime' }, { media_kind: 'youtube' }]);
      assert.deepEqual(
        db
          .prepare(
            "SELECT media_kind FROM imm_anime WHERE normalized_title_key = 'other shared' ORDER BY media_kind",
          )
          .all(),
        [{ media_kind: 'anime' }, { media_kind: 'youtube' }],
      );
      assert.equal(
        (
          db.prepare('SELECT media_kind FROM imm_anime WHERE anilist_id = 77').get() as {
            media_kind: string;
          }
        ).media_kind,
        'anime',
      );
      assert.deepEqual(
        db
          .prepare(
            'SELECT media_kind, anilist_id, title_english, description FROM imm_anime WHERE anime_id = 2',
          )
          .all()[0],
        {
          media_kind: 'youtube',
          anilist_id: null,
          title_english: 'Keep local',
          description: 'Fill missing',
        },
      );
      assert.equal(
        (
          db
            .prepare(
              "SELECT a.media_kind FROM imm_videos v JOIN imm_anime a ON a.anime_id = v.anime_id WHERE v.video_key = 'video-remote'",
            )
            .get() as { media_kind: string }
        ).media_kind,
        'youtube',
      );
    } finally {
      db.close();
    }
  } finally {
    fs.rmSync(dir, { recursive: true, force: true });
  }
});
