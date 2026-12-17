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

// Legacy rows know the calendar date but have no original timezone or
// session IDs. A missing timestamp models a session removed by retention.
type LegacyActivity = [date: string, cards: number, retainedAtUtc?: string];

function checkLegacyUpgrade(options: {
  zone: string;
  history: LegacyActivity[];
  expected: Array<[date: string, sessions: number, cards: number]>;
  lifetime?: [sessions: number, cards: number];
  monthlyOnly?: boolean;
}): void {
  const dbPath = makeDbPath();
  const db = new Database(dbPath);
  try {
    ensureSchema(db);
    db.exec(`DROP TABLE imm_archived_sessions;
      DROP TABLE imm_archived_monthly;
      DROP TABLE imm_archived_daily;
      DELETE FROM imm_schema_version;
      INSERT INTO imm_schema_version VALUES(28,'0');
      INSERT INTO imm_videos(video_id,video_key,canonical_title,source_type,duration_ms)
        VALUES(1,'legacy','Legacy',1,0)`);
    if (options.lifetime) {
      db.prepare(
        'INSERT INTO imm_lifetime_media(video_id,total_sessions,total_cards) VALUES(1,?,?)',
      ).run(...options.lifetime);
    }
    for (const [date, cards, retained] of options.history) {
      if (retained) {
        const stamp = String(Date.parse(retained));
        db.prepare(
          `INSERT INTO imm_sessions(session_uuid,video_id,started_at_ms,ended_at_ms,status,cards_mined)
          VALUES(?,1,?,?,2,?)`,
        ).run(retained, stamp, stamp, cards);
      }
      if (!options.monthlyOnly) {
        db.prepare(
          `INSERT INTO imm_daily_rollups(rollup_day,video_id,total_sessions,total_cards)
          VALUES(?,1,1,?) ON CONFLICT DO UPDATE SET total_sessions=total_sessions+1,total_cards=total_cards+excluded.total_cards`,
        ).run(Date.parse(date) / 86400000, cards);
      }
      db.prepare(
        `INSERT INTO imm_monthly_rollups(rollup_month,video_id,total_sessions,total_cards)
        VALUES(?,1,1,?) ON CONFLICT DO UPDATE SET total_sessions=total_sessions+1,total_cards=total_cards+excluded.total_cards`,
      ).run(toMonthKey(Date.parse(date)), cards);
    }
    execFileSync(
      process.execPath,
      [
        '-e',
        `const db = new (require('libsql'))(process.argv[1]);
         require(process.argv[2]).ensureSchema(db);
         const maintenance = require(process.argv[3]);
         maintenance.runRollupMaintenance(db, false, {dailyRollupRetentionMs: Infinity, monthlyRollupRetentionMs: Infinity});
         maintenance.runRollupMaintenance(db);
         db.close();`,
        dbPath,
        require.resolve('./storage'),
        require.resolve('./maintenance'),
      ],
      { env: { ...process.env, TZ: options.zone } },
    );
    const daily = options.expected.map(([date, sessions, cards]) => ({ date, sessions, cards }));
    const months = new Map<string, { sessions: number; cards: number }>();
    for (const { date, sessions, cards } of daily) {
      const month = date.slice(0, 7).replace('-', '');
      const totals = months.get(month) ?? { sessions: 0, cards: 0 };
      totals.sessions += sessions;
      totals.cards += cards;
      months.set(month, totals);
    }
    assert.deepEqual(
      db
        .prepare(
          `SELECT date(rollup_day*86400,'unixepoch') date,
      total_sessions sessions,total_cards cards FROM imm_daily_rollups ORDER BY rollup_day`,
        )
        .all(),
      daily,
    );
    assert.deepEqual(
      db
        .prepare(
          `SELECT CAST(rollup_month AS TEXT) month,
      total_sessions sessions,total_cards cards FROM imm_monthly_rollups ORDER BY rollup_month`,
        )
        .all(),
      Array.from(months, ([month, totals]) => ({ month, ...totals })),
    );
  } finally {
    db.close();
    cleanupDbPath(dbPath);
  }
}

test('upgrading UTC rollups in Tokyo moves retained sessions without duplicating old dates', () => {
  checkLegacyUpgrade({
    zone: 'Asia/Tokyo',
    lifetime: [1, 3],
    history: [['2026-01-05', 3, '2026-01-05T20:00Z']],
    expected: [['2026-01-06', 1, 3]],
  });
  checkLegacyUpgrade({
    zone: 'Asia/Tokyo',
    lifetime: [1, 4],
    monthlyOnly: true,
    history: [['2026-01-31', 4, '2026-01-31T20:00Z']],
    expected: [['2026-02-01', 1, 4]],
  });
});

test('consecutive shifted sessions only count once when the middle date still has a session', () => {
  checkLegacyUpgrade({
    zone: 'Asia/Tokyo',
    lifetime: [2, 7],
    history: [
      ['2026-01-05', 3, '2026-01-05T20:00Z'],
      ['2026-01-06', 4, '2026-01-06T20:00Z'],
    ],
    expected: [
      ['2026-01-06', 1, 3],
      ['2026-01-07', 1, 4],
    ],
  });
});

test('upgrade keeps adjacent expired days and months with a rebuilt or missing lifetime ledger', () => {
  checkLegacyUpgrade({
    zone: 'UTC',
    lifetime: [1, 3],
    history: [
      ['2026-01-04', 5],
      ['2026-01-05', 3, '2026-01-05T10:00Z'],
    ],
    expected: [
      ['2026-01-04', 1, 5],
      ['2026-01-05', 1, 3],
    ],
  });
  checkLegacyUpgrade({
    zone: 'UTC',
    history: [
      ['2025-12-31', 5],
      ['2026-01-01', 3, '2026-01-01T05:00Z'],
    ],
    expected: [
      ['2025-12-31', 1, 5],
      ['2026-01-01', 1, 3],
    ],
  });
  checkLegacyUpgrade({
    zone: 'UTC',
    lifetime: [2, 5],
    history: [
      ['2026-01-05', 5],
      ['2026-01-05', 3, '2026-01-05T23:00Z'],
      ['2026-01-06', 2, '2026-01-06T03:00Z'],
    ],
    expected: [
      ['2026-01-05', 2, 8],
      ['2026-01-06', 1, 2],
    ],
  });
});

test('upgrade moves sessions east or west even when the same video has expired history', () => {
  checkLegacyUpgrade({
    zone: 'Asia/Tokyo',
    lifetime: [2, 8],
    history: [
      ['2025-12-01', 5],
      ['2026-01-05', 3, '2026-01-05T20:00Z'],
    ],
    expected: [
      ['2025-12-01', 1, 5],
      ['2026-01-06', 1, 3],
    ],
  });
  checkLegacyUpgrade({
    zone: 'America/Los_Angeles',
    lifetime: [1, 3],
    history: [['2026-01-01', 3, '2025-12-31T20:00Z']],
    expected: [['2025-12-31', 1, 3]],
  });
  checkLegacyUpgrade({
    zone: 'America/Los_Angeles',
    lifetime: [2, 8],
    history: [
      ['2025-12-01', 5],
      ['2026-01-01', 3, '2025-12-31T20:00Z'],
    ],
    expected: [
      ['2025-12-01', 1, 5],
      ['2025-12-31', 1, 3],
    ],
  });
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
