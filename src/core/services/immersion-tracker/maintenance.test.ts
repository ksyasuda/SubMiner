import test from 'node:test';
import { execFileSync } from 'node:child_process';
import assert from 'node:assert/strict';
import fs from 'node:fs';
import os from 'node:os';
import path from 'node:path';
import { Database } from './sqlite';
import { pruneRawRetention, pruneRollupRetention, toMonthKey } from './maintenance';
import { ensureRollupArchive } from './rollup-archive';
import { ensureSchema } from './storage';
import { toDbTimestamp } from './query-shared';

function makeDbPath(): string {
  const dir = fs.mkdtempSync(path.join(os.tmpdir(), 'subminer-maintenance-test-'));
  return path.join(dir, 'tracker.db');
}

function cleanupDbPath(dbPath: string): void {
  try {
    fs.rmSync(path.dirname(dbPath), { recursive: true, force: true });
  } catch {
    // best effort
  }
}

test('changing timezone moves a session across month boundaries without duplicating totals', () => {
  const dbPath = makeDbPath();
  const db = new Database(dbPath);
  try {
    ensureSchema(db);
    const stamp = Date.UTC(2026, 0, 31, 18);
    db.exec(`INSERT INTO imm_videos(video_id,video_key,canonical_title,source_type,duration_ms) VALUES(1,'tz','TZ',1,0);
      INSERT INTO imm_sessions(session_id,session_uuid,video_id,started_at_ms,ended_at_ms,status,cards_mined)
      VALUES(1,'tz',1,'${stamp}','${stamp}',2,3);
      INSERT INTO imm_session_telemetry(session_id,sample_ms,total_watched_ms,active_watched_ms,cards_mined)
      VALUES(1,'${stamp}',1,1,3)`);
    // Native SQLite reads the process timezone at startup under Bun.
    for (const [TZ, month] of [
      ['Asia/Tokyo', 202602],
      ['America/Los_Angeles', 202601],
    ] as const) {
      execFileSync(
        process.execPath,
        [
          '-e',
          `
        const db=new (require('libsql'))(process.argv[1]);
        require(process.argv[2]).runRollupMaintenance(db);
        db.close();`,
          dbPath,
          require.resolve('./maintenance'),
        ],
        { env: { ...process.env, TZ } },
      );
      assert.deepEqual(
        db.prepare('SELECT rollup_month,total_sessions,total_cards FROM imm_monthly_rollups').all(),
        [{ rollup_month: month, total_sessions: 1, total_cards: 3 }],
      );
      assert.deepEqual(db.prepare('SELECT total_cards FROM imm_daily_rollups').all(), [
        { total_cards: 3 },
      ]);
    }
  } finally {
    db.close();
    cleanupDbPath(dbPath);
  }
});

test('upgrading UTC rollups in Tokyo moves retained sessions without archiving their old dates', () => {
  const dbPath = makeDbPath();
  const db = new Database(dbPath);
  try {
    ensureSchema(db);
    const mid = Date.UTC(2026, 0, 5, 20);
    const end = Date.UTC(2026, 0, 31, 20);
    // The second video only has monthly history. Neither session has telemetry
    // left to trigger an incremental refresh.
    db.exec(`DROP TABLE imm_archived_sessions;
      DROP TABLE imm_archived_monthly;
      DROP TABLE imm_archived_daily;
      DELETE FROM imm_schema_version;
      INSERT INTO imm_schema_version VALUES(28,'0');
      INSERT INTO imm_videos(video_id,video_key,canonical_title,source_type,duration_ms)
        VALUES(1,'daily','Daily',1,0),(2,'monthly','Monthly',1,0);
      INSERT INTO imm_sessions(session_uuid,video_id,started_at_ms,ended_at_ms,status,cards_mined)
        VALUES('daily',1,'${mid}','${mid}',2,3),('monthly',2,'${end}','${end}',2,4);
      INSERT INTO imm_lifetime_media(video_id,total_sessions,total_cards) VALUES(1,1,3),(2,1,4);
      INSERT INTO imm_daily_rollups(rollup_day,video_id,total_sessions,total_cards)
        VALUES(${Math.floor(mid / 86400000)},1,1,3);
      INSERT INTO imm_monthly_rollups(rollup_month,video_id,total_sessions,total_cards)
        VALUES(202601,1,1,3),(202601,2,1,4)`);
    execFileSync(
      process.execPath,
      [
        '-e',
        `const db = new (require('libsql'))(process.argv[1]);
         require(process.argv[2]).ensureSchema(db);
         const maintenance = require(process.argv[3]);
         maintenance.runRollupMaintenance(db);
         maintenance.runRollupMaintenance(db);
         db.close();`,
        dbPath,
        require.resolve('./storage'),
        require.resolve('./maintenance'),
      ],
      { env: { ...process.env, TZ: 'Asia/Tokyo' } },
    );
    assert.deepEqual(db.prepare('SELECT * FROM imm_archived_daily').all(), []);
    assert.deepEqual(db.prepare('SELECT * FROM imm_archived_monthly').all(), []);
    assert.deepEqual(
      db.prepare('SELECT rollup_day,total_cards FROM imm_daily_rollups ORDER BY video_id').all(),
      [
        { rollup_day: Math.floor(mid / 86400000) + 1, total_cards: 3 },
        { rollup_day: Math.floor(end / 86400000) + 1, total_cards: 4 },
      ],
    );
    assert.deepEqual(
      db
        .prepare(
          'SELECT rollup_month,total_sessions,total_cards FROM imm_monthly_rollups ORDER BY video_id',
        )
        .all(),
      [
        { rollup_month: 202601, total_sessions: 1, total_cards: 3 },
        { rollup_month: 202602, total_sessions: 1, total_cards: 4 },
      ],
    );
  } finally {
    db.close();
    cleanupDbPath(dbPath);
  }
});

test('legacy daily history survives a missing or rebuilt lifetime ledger and later lookups', () => {
  const db = new Database(':memory:');
  try {
    ensureSchema(db);
    const date = Date.UTC(2026, 0, 16, 12);
    const day = Math.floor(date / 86400000);
    db.exec(`DROP TABLE imm_archived_sessions;
      DROP TABLE imm_archived_monthly;
      DROP TABLE imm_archived_daily;
      INSERT INTO imm_videos(video_id,video_key,canonical_title,source_type,duration_ms)
        VALUES(1,'a','A',1,0),(2,'b','B',1,0);
      INSERT INTO imm_sessions(session_id,session_uuid,video_id,started_at_ms,ended_at_ms,status)
        VALUES(1,'a',1,'${date}','${date}',2),(2,'b',2,'${date}','${date}',2);
      INSERT INTO imm_lifetime_media(video_id,total_sessions) VALUES(1,1);
      INSERT INTO imm_daily_rollups(rollup_day,video_id,total_sessions,total_cards)
        VALUES(${day - 5},1,1,3),(${day - 5},2,1,4);
      INSERT INTO imm_monthly_rollups(rollup_month,video_id,total_sessions,total_cards)
        VALUES(202601,1,3,8);`);
    ensureRollupArchive(db);
    assert.deepEqual(
      db.prepare('SELECT total_cards FROM imm_archived_daily ORDER BY video_id').all(),
      [{ total_cards: 3 }, { total_cards: 4 }],
    );
    assert.deepEqual(db.prepare('SELECT total_cards FROM imm_archived_monthly').all(), [
      { total_cards: 5 },
    ]);
    const earlier = date - 5 * 86400000;
    db.exec(`INSERT INTO imm_sessions(session_id,session_uuid,video_id,started_at_ms,ended_at_ms,status,lookup_count,lookup_hits)
      VALUES(3,'c',1,'${earlier}','${earlier}',2,7,5)`);
    pruneRawRetention(db, date, {
      eventsRetentionMs: Infinity,
      telemetryRetentionMs: Infinity,
      sessionsRetentionMs: 86400000,
    });
    assert.deepEqual(
      db.prepare('SELECT lookups,hits FROM imm_archived_daily WHERE video_id=1').all(),
      [{ lookups: 7, hits: 5 }],
    );
  } finally {
    db.close();
  }
});

test('pruneRawRetention uses session retention separately from telemetry retention', () => {
  const dbPath = makeDbPath();
  const db = new Database(dbPath);

  try {
    ensureSchema(db);
    const nowMs = 1_000_000_000;
    const staleEndedAtMs = nowMs - 400_000_000;
    const keptEndedAtMs = nowMs - 50_000_000;

    db.exec(`
      INSERT INTO imm_videos (
        video_id, video_key, canonical_title, source_type, duration_ms, CREATED_DATE, LAST_UPDATE_DATE
      ) VALUES (
        1, 'local:/tmp/video.mkv', 'Video', 1, 0, '${toDbTimestamp(nowMs)}', '${toDbTimestamp(nowMs)}'
      );
      INSERT INTO imm_sessions (
        session_id, session_uuid, video_id, started_at_ms, ended_at_ms, status, CREATED_DATE, LAST_UPDATE_DATE
      ) VALUES
        (1, 'session-1', 1, '${toDbTimestamp(staleEndedAtMs - 1_000)}', '${toDbTimestamp(staleEndedAtMs)}', 2, '${toDbTimestamp(staleEndedAtMs)}', '${toDbTimestamp(staleEndedAtMs)}'),
        (2, 'session-2', 1, '${toDbTimestamp(keptEndedAtMs - 1_000)}', '${toDbTimestamp(keptEndedAtMs)}', 2, '${toDbTimestamp(keptEndedAtMs)}', '${toDbTimestamp(keptEndedAtMs)}');
      INSERT INTO imm_session_telemetry (
        session_id, sample_ms, total_watched_ms, active_watched_ms, CREATED_DATE, LAST_UPDATE_DATE
      ) VALUES
        (1, '${toDbTimestamp(nowMs - 200_000_000)}', 0, 0, '${toDbTimestamp(nowMs)}', '${toDbTimestamp(nowMs)}'),
        (2, '${toDbTimestamp(nowMs - 10_000_000)}', 0, 0, '${toDbTimestamp(nowMs)}', '${toDbTimestamp(nowMs)}');
    `);

    const result = pruneRawRetention(db, nowMs, {
      eventsRetentionMs: 120_000_000,
      telemetryRetentionMs: 80_000_000,
      sessionsRetentionMs: 300_000_000,
    });

    const remainingSessions = db
      .prepare('SELECT session_id FROM imm_sessions ORDER BY session_id')
      .all() as Array<{ session_id: number }>;
    const remainingTelemetry = db
      .prepare('SELECT session_id FROM imm_session_telemetry ORDER BY session_id')
      .all() as Array<{ session_id: number }>;

    assert.equal(result.deletedTelemetryRows, 1);
    assert.equal(result.deletedEndedSessions, 1);
    assert.deepEqual(
      remainingSessions.map((row) => row.session_id),
      [2],
    );
    assert.deepEqual(
      remainingTelemetry.map((row) => row.session_id),
      [2],
    );
  } finally {
    db.close();
    cleanupDbPath(dbPath);
  }
});

test('pruneRawRetention skips disabled retention windows', () => {
  const dbPath = makeDbPath();
  const db = new Database(dbPath);

  try {
    ensureSchema(db);
    const nowMs = 1_000_000_000;

    db.exec(`
      INSERT INTO imm_videos (
        video_id, video_key, canonical_title, source_type, duration_ms, CREATED_DATE, LAST_UPDATE_DATE
      ) VALUES (
        1, 'local:/tmp/video.mkv', 'Video', 1, 0, '${toDbTimestamp(nowMs)}', '${toDbTimestamp(nowMs)}'
      );
      INSERT INTO imm_sessions (
        session_id, session_uuid, video_id, started_at_ms, ended_at_ms, status, CREATED_DATE, LAST_UPDATE_DATE
      ) VALUES (
        1, 'session-1', 1, '${toDbTimestamp(nowMs - 1_000)}', '${toDbTimestamp(nowMs - 500)}', 2, '${toDbTimestamp(nowMs)}', '${toDbTimestamp(nowMs)}'
      );
      INSERT INTO imm_session_telemetry (
        session_id, sample_ms, total_watched_ms, active_watched_ms, CREATED_DATE, LAST_UPDATE_DATE
      ) VALUES (
        1, '${toDbTimestamp(nowMs - 2_000)}', 0, 0, '${toDbTimestamp(nowMs)}', '${toDbTimestamp(nowMs)}'
      );
      INSERT INTO imm_session_events (
        session_id, event_type, ts_ms, payload_json, CREATED_DATE, LAST_UPDATE_DATE
      ) VALUES (
        1, 1, '${toDbTimestamp(nowMs - 3_000)}', '{}', '${toDbTimestamp(nowMs)}', '${toDbTimestamp(nowMs)}'
      );
    `);

    const result = pruneRawRetention(db, nowMs, {
      eventsRetentionMs: Number.POSITIVE_INFINITY,
      telemetryRetentionMs: Number.POSITIVE_INFINITY,
      sessionsRetentionMs: Number.POSITIVE_INFINITY,
    });

    const remainingSessionEvents = db
      .prepare('SELECT COUNT(*) AS count FROM imm_session_events')
      .get() as { count: number };
    const remainingTelemetry = db
      .prepare('SELECT COUNT(*) AS count FROM imm_session_telemetry')
      .get() as { count: number };
    const remainingSessions = db.prepare('SELECT COUNT(*) AS count FROM imm_sessions').get() as {
      count: number;
    };

    assert.equal(result.deletedSessionEvents, 0);
    assert.equal(result.deletedTelemetryRows, 0);
    assert.equal(result.deletedEndedSessions, 0);
    assert.equal(remainingSessionEvents.count, 1);
    assert.equal(remainingTelemetry.count, 1);
    assert.equal(remainingSessions.count, 1);
  } finally {
    db.close();
    cleanupDbPath(dbPath);
  }
});

test('toMonthKey floors negative timestamps into the prior UTC month', () => {
  assert.equal(toMonthKey(-1), 196912);
  assert.equal(toMonthKey(-86_400_000), 196912);
  assert.equal(toMonthKey(0), 197001);
});

test('raw retention keeps rollups and rollup retention prunes them separately', () => {
  const dbPath = makeDbPath();
  const db = new Database(dbPath);

  try {
    ensureSchema(db);
    const nowMs = 1_000_000_000;
    const oldDay = Math.floor((nowMs - 200_000_000) / 86_400_000);
    const oldMonth = 196912;

    db.exec(`
      INSERT INTO imm_videos (
        video_id, video_key, canonical_title, source_type, duration_ms, CREATED_DATE, LAST_UPDATE_DATE
      ) VALUES (
        1, 'local:/tmp/video.mkv', 'Video', 1, 0, '${toDbTimestamp(nowMs)}', '${toDbTimestamp(nowMs)}'
      );
      INSERT INTO imm_sessions (
        session_id, session_uuid, video_id, started_at_ms, ended_at_ms, status, CREATED_DATE, LAST_UPDATE_DATE
      ) VALUES (
        1, 'session-1', 1, '${toDbTimestamp(nowMs - 200_000_000)}', '${toDbTimestamp(nowMs - 199_999_000)}', 2, '${toDbTimestamp(nowMs)}', '${toDbTimestamp(nowMs)}'
      );
      INSERT INTO imm_session_telemetry (
        session_id, sample_ms, total_watched_ms, active_watched_ms, CREATED_DATE, LAST_UPDATE_DATE
      ) VALUES (
        1, '${toDbTimestamp(nowMs - 200_000_000)}', 0, 0, '${toDbTimestamp(nowMs)}', '${toDbTimestamp(nowMs)}'
      );
      INSERT INTO imm_daily_rollups (
        rollup_day, video_id, total_sessions, total_active_min, total_lines_seen,
        total_tokens_seen, total_cards
      ) VALUES (
        ${oldDay}, 1, 1, 10, 1, 1, 1
      );
      INSERT INTO imm_monthly_rollups (
        rollup_month, video_id, total_sessions, total_active_min, total_lines_seen,
        total_tokens_seen, total_cards, CREATED_DATE, LAST_UPDATE_DATE
      ) VALUES (
        ${oldMonth}, 1, 1, 10, 1, 1, 1, '${toDbTimestamp(nowMs)}', '${toDbTimestamp(nowMs)}'
      );
    `);

    pruneRawRetention(db, nowMs, {
      eventsRetentionMs: 120_000_000,
      telemetryRetentionMs: 120_000_000,
      sessionsRetentionMs: 120_000_000,
    });

    const rollupsAfterRawPrune = db
      .prepare('SELECT COUNT(*) AS total FROM imm_daily_rollups')
      .get() as { total: number } | null;
    const monthlyAfterRawPrune = db
      .prepare('SELECT COUNT(*) AS total FROM imm_monthly_rollups')
      .get() as { total: number } | null;

    assert.equal(rollupsAfterRawPrune?.total, 1);
    assert.equal(monthlyAfterRawPrune?.total, 1);

    const rollupPrune = pruneRollupRetention(db, nowMs, {
      dailyRollupRetentionMs: 120_000_000,
      monthlyRollupRetentionMs: 1,
    });

    const rollupsAfterRollupPrune = db
      .prepare('SELECT COUNT(*) AS total FROM imm_daily_rollups')
      .get() as { total: number } | null;
    const monthlyAfterRollupPrune = db
      .prepare('SELECT COUNT(*) AS total FROM imm_monthly_rollups')
      .get() as { total: number } | null;

    assert.equal(rollupPrune.deletedDailyRows, 1);
    assert.equal(rollupPrune.deletedMonthlyRows, 1);
    assert.equal(rollupsAfterRollupPrune?.total, 0);
    assert.equal(monthlyAfterRollupPrune?.total, 0);
  } finally {
    db.close();
    cleanupDbPath(dbPath);
  }
});
