import test from 'node:test';
import { execFileSync } from 'node:child_process';
import assert from 'node:assert/strict';
import fs from 'node:fs';
import os from 'node:os';
import path from 'node:path';
import { Database } from './sqlite';
import {
  pruneRawRetention,
  pruneRollupRetention,
  toMonthKey,
  rollupZoneChanged,
  runRollupMaintenance,
} from './maintenance';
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

type LegacySample = [minutesSinceStart: number, cards: number];

// Legacy rows know the calendar date but have no original timezone or
// session IDs. A missing timestamp models a session removed by retention.
type LegacyActivity = [
  date: string,
  savedCards: number,
  retainedAtUtc?: string,
  samples?: LegacySample[],
];

const playbackSamples: LegacySample[] = [
  [0, 0],
  [30, 1],
  [60, 3],
];

function checkLegacyUpgrade(options: {
  zone: string;
  history: LegacyActivity[];
  expected: Array<[date: string, sessions: number, cards: number]>;
  lifetime?: [sessions: number, cards: number];
  monthlyOnly?: boolean;
  expectedMonths?: Array<[month: string, sessions: number, cards: number]>;
  lastRollup?: string;
  unrolled?: Array<[startedAt: string, cards: number]>;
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
    if (options.lastRollup) {
      db.prepare(
        "UPDATE imm_rollup_state SET state_value=? WHERE state_key='last_rollup_sample_ms'",
      ).run(String(Date.parse(options.lastRollup)));
    }
    const insertSession = db.prepare(
      `INSERT INTO imm_sessions(session_uuid,video_id,started_at_ms,ended_at_ms,status,cards_mined)
       VALUES(?,1,?,?,2,?)`,
    );
    const insertSample = db.prepare(
      `INSERT INTO imm_session_telemetry(session_id,sample_ms,cards_mined)
       VALUES(?,?,?)`,
    );
    function addSession(iso: string, cards: number, samples: LegacySample[] = []) {
      const start = Date.parse(iso);
      const [minutes, finalCards] = samples.at(-1) ?? [0, cards];
      const { lastInsertRowid } = insertSession.run(
        iso,
        String(start),
        String(start + minutes * 60000),
        finalCards,
      );
      for (const [offset, count] of samples) {
        insertSample.run(lastInsertRowid, String(start + offset * 60000), count);
      }
    }
    for (const [iso, cards] of options.unrolled ?? []) addSession(iso, cards);
    for (const [date, cards, retained, samples] of options.history) {
      if (retained) addSession(retained, cards, samples);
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
    // Keep each metric distinct so a correct session count cannot hide a
    // duplicate or missing contribution to the other trend totals.
    db.exec(`UPDATE imm_sessions SET active_watched_ms=cards_mined*120000,lines_seen=cards_mined*3,tokens_seen=cards_mined*11;
      UPDATE imm_session_telemetry SET active_watched_ms=cards_mined*120000,lines_seen=cards_mined*3,tokens_seen=cards_mined*11;
      UPDATE imm_daily_rollups SET total_active_min=total_cards*2,total_lines_seen=total_cards*3,total_tokens_seen=total_cards*11;
      UPDATE imm_monthly_rollups SET total_active_min=total_cards*2,total_lines_seen=total_cards*3,total_tokens_seen=total_cards*11;`);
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
    for (const table of ['imm_daily_rollups', 'imm_monthly_rollups']) {
      assert.deepEqual(
        db
          .prepare(
            `SELECT * FROM ${table} WHERE total_active_min<>total_cards*2
        OR total_lines_seen<>total_cards*3 OR total_tokens_seen<>total_cards*11`,
          )
          .all(),
        [],
      );
    }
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
      options.expectedMonths?.map(([month, sessions, cards]) => ({ month, sessions, cards })) ??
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

test('sessions after the last rollup cannot displace expired history', () => {
  for (const lifetime of [[5, 9], undefined] as const) {
    checkLegacyUpgrade({
      zone: 'Asia/Tokyo',
      lifetime: lifetime && [...lifetime],
      lastRollup: '2026-01-04T12:00Z',
      unrolled: [['2026-01-05T11:00Z', 1]],
      history: [
        ['2026-01-01', 5],
        ['2026-01-02', 1, '2026-01-02T11:00Z'],
        ['2026-01-03', 1, '2026-01-03T11:00Z'],
        ['2026-01-04', 1, '2026-01-04T11:00Z'],
      ],
      expected: [
        ['2026-01-01', 1, 5],
        ['2026-01-02', 1, 1],
        ['2026-01-03', 1, 1],
        ['2026-01-04', 1, 1],
        ['2026-01-05', 1, 1],
      ],
    });
  }
  checkLegacyUpgrade({
    zone: 'UTC',
    lastRollup: '2026-01-05T06:00Z',
    unrolled: [['2026-01-05T11:00Z', 2]],
    history: [['2026-01-05', 5]],
    expected: [['2026-01-05', 2, 7]],
  });
});

test('a session starting at the last processed sample is already in the saved totals', () => {
  const start = '2026-01-05T20:00Z';
  checkLegacyUpgrade({
    zone: 'Asia/Tokyo',
    lastRollup: start,
    history: [
      ['2026-01-05', 7],
      ['2026-01-05', 0, start, playbackSamples],
    ],
    expected: [
      ['2026-01-05', 1, 7],
      ['2026-01-06', 1, 3],
    ],
  });
});

test('legacy totals retain expired metrics when maintenance ran during playback', () => {
  for (const [minutes, savedCards] of playbackSamples) {
    const start = '2026-01-05T12:00Z';
    checkLegacyUpgrade({
      zone: 'UTC',
      lastRollup: new Date(Date.parse(start) + minutes * 60000).toISOString(),
      history: [
        ['2026-01-05', 7],
        ['2026-01-05', savedCards, start, playbackSamples],
      ],
      expected: [['2026-01-05', 2, 10]],
    });
  }
});

test('matching empty sessions alone cannot move expired history to a neighbouring day', () => {
  checkLegacyUpgrade({
    zone: 'Asia/Tokyo',
    history: [
      ['2026-01-05', 0],
      ['2026-01-06', 0, '2026-01-06T03:00Z'],
      ['2026-01-06', 4, '2026-01-06T20:00Z'],
    ],
    expected: [
      ['2026-01-05', 1, 0],
      ['2026-01-06', 1, 0],
      ['2026-01-07', 1, 4],
    ],
  });
});

test('a shifted session contributes its metrics only once on a partly expired day or month', () => {
  checkLegacyUpgrade({
    zone: 'Asia/Tokyo',
    lifetime: [3, 14],
    lastRollup: '2026-02-01T00:00Z',
    history: [
      ['2026-01-05', 7],
      ['2026-01-05', 3, '2026-01-05T20:00Z'],
      ['2026-01-06', 4, '2026-01-06T20:00Z'],
    ],
    expected: [
      ['2026-01-05', 1, 7],
      ['2026-01-06', 1, 3],
      ['2026-01-07', 1, 4],
    ],
  });
  // The expired session can also fall on the later day. The old first
  // day matches the first retained session exactly.
  checkLegacyUpgrade({
    zone: 'Asia/Tokyo',
    lifetime: [3, 14],
    lastRollup: '2026-02-01T00:00Z',
    history: [
      ['2026-01-05', 3, '2026-01-05T20:00Z'],
      ['2026-01-06', 7],
      ['2026-01-06', 4, '2026-01-06T20:00Z'],
    ],
    expected: [
      ['2026-01-06', 2, 10],
      ['2026-01-07', 1, 4],
    ],
  });
  checkLegacyUpgrade({
    zone: 'Asia/Tokyo',
    lifetime: [2, 10],
    monthlyOnly: true,
    lastRollup: '2026-01-31T20:00Z',
    history: [
      ['2026-01-01', 7],
      ['2026-01-31', 0, '2026-01-31T20:00Z', playbackSamples],
    ],
    expected: [['2026-02-01', 1, 3]],
    expectedMonths: [
      ['202601', 1, 7],
      ['202602', 1, 3],
    ],
  });
});

test('an early schema 29 daily-only archive upgrades once without replacing expired counters', () => {
  const db = new Database(':memory:');
  try {
    ensureSchema(db);
    runRollupMaintenance(db); // The early build already saved the current timezone.
    db.exec(`DROP TABLE imm_archived_sessions;
      DROP TABLE imm_archived_monthly;
      ALTER TABLE imm_archived_daily DROP COLUMN legacy_hit_rate;
      INSERT INTO imm_videos(video_id,video_key,canonical_title,source_type,duration_ms) VALUES(1,'a','A',1,0);
      INSERT INTO imm_archived_daily VALUES(20458,1,1,0,0,0,5,4,3);
      INSERT INTO imm_daily_rollups(rollup_day,video_id,total_sessions,total_cards,lookup_hit_rate)
        VALUES(20458,1,1,5,0.75),(20459,1,1,2,0.5);`);
    ensureSchema(db);
    assert.equal(rollupZoneChanged(db), true);
    runRollupMaintenance(db);
    assert.deepEqual(db.prepare('SELECT rollup_month,total_cards FROM imm_monthly_rollups').all(), [
      { rollup_month: 202601, total_cards: 7 },
    ]);
    // Recreating a missing sibling must not infer a new expired day.
    db.exec(`DROP TABLE imm_archived_sessions;
      INSERT INTO imm_daily_rollups(rollup_day,video_id,total_sessions,total_cards) VALUES(20460,1,1,9)`);
    ensureSchema(db);
    ensureSchema(db);
    assert.equal(rollupZoneChanged(db), false);
    assert.deepEqual(
      db
        .prepare(
          'SELECT total_cards,lookups,hits,legacy_hit_rate FROM imm_archived_daily ORDER BY rollup_day',
        )
        .all(),
      [
        { total_cards: 5, lookups: 4, hits: 3, legacy_hit_rate: null },
        { total_cards: 2, lookups: null, hits: null, legacy_hit_rate: 0.5 },
      ],
    );
  } finally {
    db.close();
  }
});

test('repairing only the monthly archive queues a rebuild even with a saved timezone', () => {
  const db = new Database(':memory:');
  try {
    ensureSchema(db);
    runRollupMaintenance(db);
    db.exec(`DROP TABLE imm_archived_monthly;
      INSERT INTO imm_videos(video_id,video_key,canonical_title,source_type,duration_ms) VALUES(1,'a','A',1,0);
      INSERT INTO imm_monthly_rollups(rollup_month,video_id,total_sessions,total_cards) VALUES(202601,1,1,3)`);
    ensureSchema(db);
    assert.equal(rollupZoneChanged(db), true);
    runRollupMaintenance(db);
    assert.deepEqual(db.prepare('SELECT total_cards FROM imm_archived_monthly').all(), [
      { total_cards: 3 },
    ]);
    assert.equal(rollupZoneChanged(db), false);
  } finally {
    db.close();
  }
});

test('schema 29 repairs missing archive columns without resetting existing session flags', () => {
  const db = new Database(':memory:');
  try {
    ensureSchema(db);
    db.exec(`INSERT INTO imm_videos(video_id,video_key,canonical_title,source_type,duration_ms) VALUES(1,'a','A',1,0);
      INSERT INTO imm_archived_sessions(session_uuid,video_id,rollup_day,details_pending) VALUES('old',1,20458,1);
      ALTER TABLE imm_archived_sessions DROP COLUMN folded;
      ALTER TABLE imm_archived_daily DROP COLUMN legacy_hit_rate;`);
    ensureRollupArchive(db);
    assert.deepEqual(db.prepare('SELECT folded,details_pending FROM imm_archived_sessions').all(), [
      { folded: 1, details_pending: 1 },
    ]);
    db.exec(`ALTER TABLE imm_archived_sessions DROP COLUMN details_pending;
      UPDATE imm_archived_sessions SET folded=0;`);
    ensureRollupArchive(db);
    assert.deepEqual(db.prepare('SELECT folded,details_pending FROM imm_archived_sessions').all(), [
      { folded: 0, details_pending: 0 },
    ]);
    assert.deepEqual(db.prepare('SELECT legacy_hit_rate FROM imm_archived_daily').all(), []);
  } finally {
    db.close();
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

test('independent shifts through the same balanced day each displace a retained session', () => {
  checkLegacyUpgrade({
    zone: 'Etc/GMT+12',
    history: [
      ['2026-01-12', 3, '2026-01-11T11:00Z'],
      ['2026-01-12', 7, '2026-01-11T13:00Z'],
      ['2026-01-13', 11, '2026-01-12T13:00Z'],
      ['2026-01-13', 13, '2026-01-12T14:00Z'],
    ],
    expected: [
      ['2026-01-10', 1, 3],
      ['2026-01-11', 1, 7],
      ['2026-01-12', 2, 24],
    ],
  });
});

test('incoming shifts account for both local shortfalls and surpluses along a chain', () => {
  checkLegacyUpgrade({
    zone: 'Etc/GMT+12',
    history: [
      ['2026-01-11', 3, '2026-01-10T13:00Z'],
      ['2026-01-12', 7, '2026-01-11T13:00Z'],
      ['2026-01-12', 11, '2026-01-11T14:00Z'],
      ['2026-01-13', 5, '2026-01-12T13:00Z'],
    ],
    expected: [
      ['2026-01-10', 1, 3],
      ['2026-01-11', 2, 18],
      ['2026-01-12', 1, 5],
    ],
  });
});

test('a split timezone shift carries the remaining shortfall through a balanced day', () => {
  checkLegacyUpgrade({
    zone: 'Etc/GMT+12',
    history: [
      ['2026-01-11', 3, '2026-01-10T13:00Z'],
      ['2026-01-12', 7, '2026-01-11T11:00Z'],
      ['2026-01-12', 11, '2026-01-11T13:00Z'],
    ],
    expected: [
      ['2026-01-10', 2, 10],
      ['2026-01-11', 1, 11],
    ],
  });
});

test('legacy shifts spend each missing session once and carry its own metrics', () => {
  checkLegacyUpgrade({
    zone: 'Etc/GMT+12',
    history: [
      ['2026-01-11', 3, '2026-01-11T10:30Z'],
      ['2026-01-12', 7, '2026-01-11T11:30Z'],
      ['2026-01-12', 5],
      ['2026-01-14', 11, '2026-01-13T11:30Z'],
    ],
    expected: [
      ['2026-01-10', 2, 10],
      ['2026-01-12', 2, 16],
    ],
  });
  checkLegacyUpgrade({
    zone: 'Etc/GMT+12',
    history: [
      ['2026-01-11', 3, '2026-01-10T13:00Z'],
      ['2026-01-12', 7, '2026-01-11T11:00Z'],
    ],
    expected: [['2026-01-10', 2, 10]],
  });
  checkLegacyUpgrade({
    zone: 'Pacific/Kiritimati',
    history: [
      ['2026-01-09', 3, '2026-01-10T11:00Z'],
      ['2026-01-10', 7, '2026-01-11T09:00Z'],
    ],
    expected: [['2026-01-11', 2, 10]],
  });
  checkLegacyUpgrade({
    zone: 'UTC',
    history: [
      ['2026-01-09', 5],
      ['2026-01-11', 3, '2026-01-10T11:30Z'],
    ],
    expected: [
      ['2026-01-09', 1, 5],
      ['2026-01-10', 1, 3],
    ],
  });
  checkLegacyUpgrade({
    zone: 'UTC',
    history: [
      ['2026-01-09', 5],
      ['2026-01-09', 3, '2026-01-10T02:00Z'],
      ['2026-01-10', 7, '2026-01-10T08:00Z'],
    ],
    expected: [
      ['2026-01-09', 1, 5],
      ['2026-01-10', 2, 10],
    ],
  });
});

test('an expired day between retained dates keeps its lookup rate until counters are available', () => {
  const db = new Database(':memory:');
  try {
    ensureSchema(db);
    const day = 20458;
    const stamp = (day - 5) * 86400000;
    db.exec(`DROP TABLE imm_archived_sessions; DROP TABLE imm_archived_monthly; DROP TABLE imm_archived_daily;
      INSERT INTO imm_videos(video_id,video_key,canonical_title,source_type,duration_ms) VALUES(1,'a','A',1,0);
      INSERT INTO imm_sessions(session_uuid,video_id,started_at_ms,ended_at_ms,status)
        VALUES('long',1,'${stamp}','${stamp + 15 * 86400000}',2);
      INSERT INTO imm_daily_rollups(rollup_day,video_id,total_sessions,total_cards,lookup_hit_rate) VALUES(${day},1,1,5,0.75)`);
    ensureRollupArchive(db);
    runRollupMaintenance(db, true);
    const row = db.prepare(
      'SELECT total_cards,lookup_hit_rate FROM imm_daily_rollups WHERE rollup_day=?',
    );
    assert.deepEqual(row.all(day), [{ total_cards: 5, lookup_hit_rate: 0.75 }]);
    db.exec('UPDATE imm_archived_daily SET hits=0,lookups=0');
    runRollupMaintenance(db, true);
    assert.deepEqual(row.all(day), [{ total_cards: 5, lookup_hit_rate: 0.75 }]);
    db.exec('UPDATE imm_archived_daily SET hits=1,lookups=2');
    runRollupMaintenance(db, true);
    assert.deepEqual(row.all(day), [{ total_cards: 5, lookup_hit_rate: 0.5 }]);
  } finally {
    db.close();
  }
});
