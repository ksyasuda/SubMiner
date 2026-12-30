import test, { after, before } from 'node:test';
import type { KnownWordSource } from './immersion-tracker/known-word-matcher';
import { knownWordSource } from './immersion-tracker/words-test-support';
import assert from 'node:assert/strict';
import fs from 'node:fs';
import os from 'node:os';
import path from 'node:path';
import { getOrCreateAnimeRecord } from './immersion-tracker/storage';
import { toDbTimestamp } from './immersion-tracker/query-shared';
import { repairJellyfinStreamVideoLinks } from './immersion-tracker/jellyfin-link-repair';
import { createCoverArtFetcher } from './anilist/cover-art-fetcher';
import { upsertCoverArt } from './immersion-tracker/query-maintenance';
import {
  pruneRawRetention,
  pruneRollupRetention,
  runRollupMaintenance,
} from './immersion-tracker/maintenance';
import { recoverPlayback } from './immersion-tracker/playback-writer';
import { mergeSnapshotIntoDb } from './stats-sync/merge';
import { createDbSnapshot } from './stats-sync/shared';
import { executeDeleteMaintenanceTask } from './immersion-tracker/delete-maintenance';
import { Database, type DatabaseSync } from './immersion-tracker/sqlite';
import { nowMs as trackerNowMs } from './immersion-tracker/time';
import { PartOfSpeech, type MergedToken } from '../../types';

type ImmersionTrackerService = import('./immersion-tracker-service').ImmersionTrackerService;
type ImmersionTrackerServiceCtor =
  typeof import('./immersion-tracker-service').ImmersionTrackerService;

let trackerCtor: ImmersionTrackerServiceCtor | null = null;

async function loadTrackerCtor(): Promise<ImmersionTrackerServiceCtor> {
  if (trackerCtor) return trackerCtor;
  const mod = await import('./immersion-tracker-service');
  trackerCtor = mod.ImmersionTrackerService;
  return trackerCtor;
}

async function waitForPendingAnimeMetadata(tracker: ImmersionTrackerService): Promise<void> {
  const privateApi = tracker as unknown as {
    sessionState: { videoId: number } | null;
    pendingAnimeMetadataUpdates?: Map<number, Promise<void>>;
  };
  const videoId = privateApi.sessionState?.videoId;
  if (!videoId) return;
  await privateApi.pendingAnimeMetadataUpdates?.get(videoId);
}

async function waitForCondition(
  predicate: () => boolean,
  timeoutMs = 1_000,
  intervalMs = 10,
): Promise<void> {
  const start = globalThis.performance?.now() ?? 0;
  const deadline = start + timeoutMs;
  while ((globalThis.performance?.now() ?? deadline) < deadline) {
    if (predicate()) {
      return;
    }
    await new Promise((resolve) => setTimeout(resolve, intervalMs));
  }
  assert.equal(predicate(), true);
}

function makeMergedToken(overrides: Partial<MergedToken>): MergedToken {
  return {
    surface: '',
    reading: '',
    headword: '',
    startPos: 0,
    endPos: 0,
    partOfSpeech: PartOfSpeech.other,
    pos1: '',
    pos2: '',
    pos3: '',
    isMerged: true,
    isKnown: false,
    isNPlusOneTarget: false,
    ...overrides,
  };
}

function makeDbPath(): string {
  const dir = fs.mkdtempSync(path.join(os.tmpdir(), 'subminer-immersion-test-'));
  return path.join(dir, 'immersion.sqlite');
}

function cleanupDbPath(dbPath: string): void {
  const dir = path.dirname(dbPath);
  if (!fs.existsSync(dir)) {
    return;
  }

  const bunRuntime = globalThis as typeof globalThis & {
    Bun?: {
      gc?: (force?: boolean) => void;
    };
  };
  for (let attempt = 0; attempt < 3; attempt += 1) {
    try {
      fs.rmSync(dir, { recursive: true, force: true });
      return;
    } catch (error) {
      const err = error as NodeJS.ErrnoException;
      if (process.platform !== 'win32' || err.code !== 'EBUSY') {
        throw error;
      }
      bunRuntime.Bun?.gc?.(true);
      Atomics.wait(new Int32Array(new SharedArrayBuffer(4)), 0, 0, 25);
    }
  }

  // libsql keeps Windows file handles alive after close when prepared statements were used.
}

const originalEnvPath = process.env.PATH;

before(() => {
  // Prevent tracker tests from spawning system ffprobe/guessit binaries on PATH.
  process.env.PATH = '';
});

after(() => {
  if (originalEnvPath === undefined) delete process.env.PATH;
  else process.env.PATH = originalEnvPath;
});

test('startSession generates UUID-like session identifiers', async () => {
  const dbPath = makeDbPath();
  let tracker: ImmersionTrackerService | null = null;

  try {
    const Ctor = await loadTrackerCtor();
    tracker = new Ctor({ dbPath });
    tracker.handleMediaChange('/tmp/episode.mkv', 'Episode');

    const privateApi = tracker as unknown as {
      flushTelemetry: (force?: boolean) => void;
      flushNow: () => void;
    };
    privateApi.flushTelemetry(true);
    privateApi.flushNow();

    const db = new Database(dbPath);
    const row = db.prepare('SELECT session_uuid FROM imm_sessions LIMIT 1').get() as {
      session_uuid: string;
    } | null;
    db.close();

    assert.equal(typeof row?.session_uuid, 'string');
    assert.equal(row?.session_uuid?.startsWith('session-'), false);
    assert.ok(/^[0-9a-fA-F-]{36}$/.test(row?.session_uuid || ''));
  } finally {
    tracker?.destroy();
    cleanupDbPath(dbPath);
  }
});

test('destroy finalizes active session and persists final telemetry', async () => {
  const dbPath = makeDbPath();
  let tracker: ImmersionTrackerService | null = null;

  try {
    const Ctor = await loadTrackerCtor();
    tracker = new Ctor({ dbPath });

    tracker.handleMediaChange('/tmp/episode-2.mkv', 'Episode 2');
    tracker.recordSubtitleLine('Hello immersion', 0, 1);
    tracker.destroy();

    const db = new Database(dbPath);
    const sessionRow = db.prepare('SELECT ended_at_ms FROM imm_sessions LIMIT 1').get() as {
      ended_at_ms: string | number | null;
    } | null;
    const telemetryCountRow = db
      .prepare('SELECT COUNT(*) AS total FROM imm_session_telemetry')
      .get() as { total: number };
    db.close();

    assert.ok(sessionRow);
    assert.notEqual(sessionRow?.ended_at_ms, null);
    assert.ok(Number(telemetryCountRow.total) >= 2);
  } finally {
    tracker?.destroy();
    cleanupDbPath(dbPath);
  }
});

test('finalize updates lifetime summary rows from final session metrics', async () => {
  const dbPath = makeDbPath();
  let tracker: ImmersionTrackerService | null = null;

  try {
    const Ctor = await loadTrackerCtor();
    tracker = new Ctor({ dbPath });
    tracker.handleMediaChange('/tmp/Little Witch Academia S02E05.mkv', 'Episode 5');
    await waitForPendingAnimeMetadata(tracker);

    const privateApi = tracker as unknown as {
      sessionState: { sessionId: number; videoId: number } | null;
    };
    const sessionId = privateApi.sessionState?.sessionId;
    const videoId = privateApi.sessionState?.videoId;
    assert.ok(sessionId);
    assert.ok(videoId);

    tracker.recordCardsMined(2);
    tracker.recordSubtitleLine('today is bright', 0, 1.2);
    tracker.recordLookup(true);

    tracker.destroy();

    const db = new Database(dbPath);
    const globalRow = db
      .prepare('SELECT total_sessions, total_cards, total_active_ms FROM imm_lifetime_global')
      .get() as {
      total_sessions: number;
      total_cards: number;
      total_active_ms: number;
    } | null;
    const mediaRow = db
      .prepare(
        'SELECT total_sessions, total_cards, total_active_ms, total_tokens_seen, total_lines_seen FROM imm_lifetime_media WHERE video_id = ?',
      )
      .get(videoId) as {
      total_sessions: number;
      total_cards: number;
      total_active_ms: number;
      total_tokens_seen: number;
      total_lines_seen: number;
    } | null;
    const animeIdRow = db
      .prepare('SELECT anime_id FROM imm_videos WHERE video_id = ?')
      .get(videoId) as { anime_id: number | null } | null;
    const animeRow = animeIdRow?.anime_id
      ? (db
          .prepare('SELECT total_sessions, total_cards FROM imm_lifetime_anime WHERE anime_id = ?')
          .get(animeIdRow.anime_id) as {
          total_sessions: number;
          total_cards: number;
        } | null)
      : null;
    const appliedRow = db
      .prepare('SELECT COUNT(*) AS total FROM imm_lifetime_applied_sessions WHERE session_id = ?')
      .get(sessionId) as {
      total: number;
    } | null;
    db.close();

    assert.ok(globalRow);
    assert.equal(globalRow?.total_sessions, 1);
    assert.equal(globalRow?.total_cards, 2);
    assert.ok(Number(globalRow?.total_active_ms ?? 0) >= 0);
    assert.ok(mediaRow);
    assert.equal(mediaRow?.total_sessions, 1);
    assert.equal(mediaRow?.total_cards, 2);
    assert.equal(mediaRow?.total_lines_seen, 1);
    assert.ok(animeRow);
    assert.equal(animeRow?.total_sessions, 1);
    assert.equal(animeRow?.total_cards, 2);
    assert.equal(appliedRow?.total, 1);
  } finally {
    tracker?.destroy();
    cleanupDbPath(dbPath);
  }
});

test('lifetime updates are not double-counted if finalize runs multiple times', async () => {
  const dbPath = makeDbPath();
  let tracker: ImmersionTrackerService | null = null;

  try {
    const Ctor = await loadTrackerCtor();
    tracker = new Ctor({ dbPath });
    tracker.handleMediaChange('/tmp/Little Witch Academia S02E06.mkv', 'Episode 6');
    await waitForPendingAnimeMetadata(tracker);

    const privateApi = tracker as unknown as {
      finalizeActiveSession: () => void;
      sessionState: { sessionId: number; videoId: number } | null;
    };
    const sessionState = privateApi.sessionState;
    const sessionId = sessionState?.sessionId;
    assert.ok(sessionId);

    tracker.recordCardsMined(3);
    privateApi.finalizeActiveSession();
    privateApi.sessionState = sessionState;
    privateApi.finalizeActiveSession();

    const db = new Database(dbPath);
    const globalRow = db
      .prepare('SELECT total_sessions, total_cards FROM imm_lifetime_global')
      .get() as {
      total_sessions: number;
      total_cards: number;
    } | null;
    const appliedRow = db
      .prepare('SELECT COUNT(*) AS total FROM imm_lifetime_applied_sessions WHERE session_id = ?')
      .get(sessionId) as {
      total: number;
    } | null;
    db.close();

    assert.ok(globalRow);
    assert.equal(globalRow?.total_sessions, 1);
    assert.equal(globalRow?.total_cards, 3);
    assert.equal(appliedRow?.total, 1);
  } finally {
    tracker?.destroy();
    cleanupDbPath(dbPath);
  }
});

test('lifetime counters use distinct-day and distinct-video semantics', async () => {
  const dbPath = makeDbPath();
  let tracker: ImmersionTrackerService | null = null;

  try {
    const Ctor = await loadTrackerCtor();
    tracker = new Ctor({ dbPath });

    tracker.handleMediaChange('/tmp/Little Witch Academia S02E05.mkv', 'Episode 5');
    await waitForPendingAnimeMetadata(tracker);
    let privateApi = tracker as unknown as {
      db: DatabaseSync;
      sessionState: { sessionId: number; videoId: number } | null;
    };
    const firstVideoId = privateApi.sessionState?.videoId;
    assert.ok(firstVideoId);
    const animeId = (
      privateApi.db
        .prepare('SELECT anime_id FROM imm_videos WHERE video_id = ?')
        .get(firstVideoId) as {
        anime_id: number | null;
      } | null
    )?.anime_id;
    assert.ok(animeId);
    privateApi.db
      .prepare('UPDATE imm_anime SET episodes_total = 2 WHERE anime_id = ?')
      .run(animeId);
    await tracker.setVideoWatched(firstVideoId, true);
    tracker.destroy();

    tracker = new Ctor({ dbPath });
    tracker.handleMediaChange('/tmp/Little Witch Academia S02E05.mkv', 'Episode 5');
    await waitForPendingAnimeMetadata(tracker);
    privateApi = tracker as unknown as typeof privateApi;
    const repeatedSessionApi = tracker as unknown as {
      sessionState: { sessionId: number; videoId: number } | null;
    };
    const repeatedVideoId = repeatedSessionApi.sessionState?.videoId;
    assert.equal(repeatedVideoId, firstVideoId);
    await tracker.setVideoWatched(repeatedVideoId, true);
    tracker.destroy();

    tracker = new Ctor({ dbPath });
    tracker.handleMediaChange('/tmp/Little Witch Academia S02E06.mkv', 'Episode 6');
    await waitForPendingAnimeMetadata(tracker);
    privateApi = tracker as unknown as typeof privateApi;
    const secondSessionApi = tracker as unknown as {
      sessionState: { sessionId: number; videoId: number } | null;
    };
    const secondVideoId = secondSessionApi.sessionState?.videoId;
    assert.ok(secondVideoId);
    assert.ok(secondVideoId !== firstVideoId);
    await tracker.setVideoWatched(secondVideoId, true);
    tracker.destroy();

    const db = new Database(dbPath);
    const globalRow = db
      .prepare(
        'SELECT total_sessions, active_days, episodes_started, episodes_completed, anime_completed FROM imm_lifetime_global',
      )
      .get() as {
      total_sessions: number;
      active_days: number;
      episodes_started: number;
      episodes_completed: number;
      anime_completed: number;
    } | null;
    const firstMediaRow = db
      .prepare('SELECT completed FROM imm_lifetime_media WHERE video_id = ?')
      .get(firstVideoId) as { completed: number } | null;
    const secondMediaRow = db
      .prepare('SELECT completed FROM imm_lifetime_media WHERE video_id = ?')
      .get(secondVideoId) as { completed: number } | null;
    const animeRow = db
      .prepare(
        'SELECT episodes_started, episodes_completed FROM imm_lifetime_anime WHERE anime_id = ?',
      )
      .get(animeId) as { episodes_started: number; episodes_completed: number } | null;
    db.close();

    assert.ok(globalRow);
    assert.equal(globalRow?.total_sessions, 3);
    assert.equal(globalRow?.active_days, 1);
    assert.equal(globalRow?.episodes_started, 2);
    assert.equal(globalRow?.episodes_completed, 2);
    assert.equal(globalRow?.anime_completed, 1);
    assert.ok(firstMediaRow);
    assert.equal(firstMediaRow?.completed, 1);
    assert.ok(secondMediaRow);
    assert.equal(secondMediaRow?.completed, 1);
    assert.ok(animeRow);
    assert.equal(animeRow?.episodes_started, 2);
    assert.equal(animeRow?.episodes_completed, 2);
  } finally {
    tracker?.destroy();
    cleanupDbPath(dbPath);
  }
});

test('rebuildLifetimeSummaries backfills retained ended sessions and resets stale lifetime rows', async () => {
  const dbPath = makeDbPath();
  let tracker: ImmersionTrackerService | null = null;

  try {
    const Ctor = await loadTrackerCtor();
    tracker = new Ctor({ dbPath });

    tracker.handleMediaChange('/tmp/Little Witch Academia S02E05.mkv', 'Episode 5');
    await waitForPendingAnimeMetadata(tracker);
    const firstApi = tracker as unknown as {
      db: DatabaseSync;
      sessionState: { videoId: number } | null;
    };
    const firstVideoId = firstApi.sessionState?.videoId;
    if (firstVideoId == null) {
      throw new Error('Expected first session video id');
    }
    const animeId = (
      firstApi.db
        .prepare('SELECT anime_id FROM imm_videos WHERE video_id = ?')
        .get(firstVideoId) as {
        anime_id: number | null;
      } | null
    )?.anime_id;
    assert.ok(animeId);
    firstApi.db.prepare('UPDATE imm_anime SET episodes_total = 2 WHERE anime_id = ?').run(animeId);
    tracker.recordCardsMined(2);
    await tracker.setVideoWatched(firstVideoId, true);
    tracker.destroy();

    tracker = new Ctor({ dbPath });
    tracker.handleMediaChange('/tmp/Little Witch Academia S02E06.mkv', 'Episode 6');
    await waitForPendingAnimeMetadata(tracker);
    const secondApi = tracker as unknown as {
      sessionState: { videoId: number } | null;
    };
    const secondVideoId = secondApi.sessionState?.videoId;
    if (secondVideoId == null) {
      throw new Error('Expected second session video id');
    }
    tracker.recordCardsMined(1);
    await tracker.setVideoWatched(secondVideoId, true);
    tracker.destroy();

    tracker = new Ctor({ dbPath });
    const rebuildApi = tracker as unknown as { db: DatabaseSync };
    rebuildApi.db
      .prepare(
        `
      UPDATE imm_lifetime_global
      SET
        total_sessions = 99,
        total_cards = 77,
        episodes_started = 88,
        episodes_completed = 66
      WHERE global_id = 1
      `,
      )
      .run();
    rebuildApi.db.exec(`
      DELETE FROM imm_lifetime_media;
      DELETE FROM imm_lifetime_anime;
      DELETE FROM imm_lifetime_applied_sessions;
    `);

    const rebuild = await tracker.rebuildLifetimeSummaries();

    const globalRow = rebuildApi.db
      .prepare(
        'SELECT total_sessions, total_cards, episodes_started, episodes_completed, anime_completed, last_rebuilt_ms FROM imm_lifetime_global WHERE global_id = 1',
      )
      .get() as {
      total_sessions: number;
      total_cards: number;
      episodes_started: number;
      episodes_completed: number;
      anime_completed: number;
      last_rebuilt_ms: string | number | null;
    } | null;
    const appliedSessions = rebuildApi.db
      .prepare('SELECT COUNT(*) AS total FROM imm_lifetime_applied_sessions')
      .get() as { total: number } | null;

    assert.equal(rebuild.appliedSessions, 2);
    assert.ok(rebuild.rebuiltAtMs > 0);
    assert.ok(globalRow);
    assert.equal(globalRow?.total_sessions, 2);
    assert.equal(globalRow?.total_cards, 3);
    assert.equal(globalRow?.episodes_started, 2);
    assert.equal(globalRow?.episodes_completed, 2);
    assert.equal(globalRow?.anime_completed, 1);
    assert.equal(globalRow?.last_rebuilt_ms, toDbTimestamp(rebuild.rebuiltAtMs));
    assert.equal(appliedSessions?.total, 2);
  } finally {
    tracker?.destroy();
    cleanupDbPath(dbPath);
  }
});

test('fresh tracker DB skips lexical rollup backfill work', async () => {
  const dbPath = makeDbPath();
  let tracker: ImmersionTrackerService | null = null;
  let backfillRuns = 0;

  try {
    const Ctor = await loadTrackerCtor();
    tracker = new Ctor({ dbPath }, {
      runLexicalRollupBackfillTask: async () => {
        backfillRuns += 1;
      },
    } as never);

    assert.equal(backfillRuns, 0);
  } finally {
    tracker?.destroy();
    cleanupDbPath(dbPath);
  }
});

test('tracker starts the injected lexical rollup backfill when it is pending', async () => {
  const dbPath = makeDbPath();
  let tracker: ImmersionTrackerService | null = null;
  let backfillRuns = 0;

  try {
    const setupDb = new Database(dbPath);
    const { ensureSchema } = await import('./immersion-tracker/storage');
    ensureSchema(setupDb);
    setupDb
      .prepare(
        `UPDATE imm_rollup_state SET state_value = '0' WHERE state_key = 'lexical_daily_rollups_version'`,
      )
      .run();
    setupDb.close();

    const Ctor = await loadTrackerCtor();
    tracker = new Ctor({ dbPath }, {
      runLexicalRollupBackfillTask: async () => {
        backfillRuns += 1;
      },
    } as never);

    assert.equal(backfillRuns, 1);
    await waitForCondition(
      () => !(tracker as unknown as { writeLock: { locked: boolean } }).writeLock.locked,
    );
    assert.equal(
      (tracker as unknown as { preserveWriteQueueUntilDrained: boolean })
        .preserveWriteQueueUntilDrained,
      false,
    );
  } finally {
    tracker?.destroy();
    cleanupDbPath(dbPath);
  }
});

test('tracker runs startup session-rollup maintenance before lexical backfill locks writes', async () => {
  const dbPath = makeDbPath();
  let tracker: ImmersionTrackerService | null = null;
  let releaseBackfill = (): void => {};
  const heldBackfill = new Promise<void>((resolve) => {
    releaseBackfill = resolve;
  });

  try {
    const startedAtMs = trackerNowMs() - 60_000;
    const endedAtMs = trackerNowMs();
    const setupDb = new Database(dbPath);
    const { ensureSchema } = await import('./immersion-tracker/storage');
    ensureSchema(setupDb);
    setupDb.exec(`
      INSERT INTO imm_videos (
        video_id, video_key, canonical_title, source_type, duration_ms, CREATED_DATE, LAST_UPDATE_DATE
      ) VALUES (1, 'local:/tmp/rollup-recovery.mkv', 'Rollup Recovery', 1, 0, '1', '1');
      INSERT INTO imm_sessions (
        session_id, session_uuid, video_id, started_at_ms, ended_at_ms, status,
        active_watched_ms, lines_seen, tokens_seen, cards_mined, CREATED_DATE, LAST_UPDATE_DATE
      ) VALUES (
        1, 'rollup-recovery', 1, '${startedAtMs}', '${endedAtMs}', 2,
        60000, 10, 20, 2, '${startedAtMs}', '${endedAtMs}'
      );
      INSERT INTO imm_session_telemetry (
        session_id, sample_ms, total_watched_ms, active_watched_ms, lines_seen,
        tokens_seen, cards_mined, lookup_count, lookup_hits, CREATED_DATE, LAST_UPDATE_DATE
      ) VALUES (
        1, '${endedAtMs}', 60000, 60000, 10, 20, 2, 0, 0,
        '${endedAtMs}', '${endedAtMs}'
      );
      DELETE FROM imm_daily_rollups;
      DELETE FROM imm_monthly_rollups;
      UPDATE imm_rollup_state SET state_value = '0';
    `);
    setupDb.close();

    const Ctor = await loadTrackerCtor();
    tracker = new Ctor({ dbPath }, {
      runLexicalRollupBackfillTask: async () => heldBackfill,
    } as never);

    const privateApi = tracker as unknown as {
      db: DatabaseSync;
      writeLock: { locked: boolean };
    };
    assert.equal(privateApi.writeLock.locked, true);
    assert.equal(
      (
        privateApi.db.prepare('SELECT COUNT(*) AS total FROM imm_daily_rollups').get() as {
          total: number;
        }
      ).total,
      1,
    );
    assert.equal(
      (
        privateApi.db.prepare('SELECT COUNT(*) AS total FROM imm_monthly_rollups').get() as {
          total: number;
        }
      ).total,
      1,
    );
  } finally {
    releaseBackfill();
    if (tracker) {
      await waitForCondition(
        () => !(tracker as unknown as { writeLock: { locked: boolean } }).writeLock.locked,
      );
    }
    tracker?.destroy();
    cleanupDbPath(dbPath);
  }
});

test('tracker queues playback writes until lexical rollup backfill settles', async () => {
  const dbPath = makeDbPath();
  let tracker: ImmersionTrackerService | null = null;
  let startBackfill = (): void => {};
  let releaseBackfill = (): void => {};
  let markBackfillStarted = (): void => {};
  const backfillStartGate = new Promise<void>((resolve) => {
    startBackfill = resolve;
  });
  const heldBackfill = new Promise<void>((resolve) => {
    releaseBackfill = resolve;
  });
  const backfillStarted = new Promise<void>((resolve) => {
    markBackfillStarted = resolve;
  });

  try {
    const setupDb = new Database(dbPath);
    const { ensureSchema } = await import('./immersion-tracker/storage');
    ensureSchema(setupDb);
    setupDb
      .prepare(
        `UPDATE imm_rollup_state SET state_value = '0' WHERE state_key = 'lexical_daily_rollups_version'`,
      )
      .run();
    setupDb.close();

    const Ctor = await loadTrackerCtor();
    tracker = new Ctor(
      { dbPath, policy: { queueCap: 100, flushIntervalMs: 10 } },
      {
        runLexicalRollupBackfillTask: async (workerDbPath) => {
          await backfillStartGate;
          const workerDb = new Database(workerDbPath);
          try {
            workerDb.exec('BEGIN IMMEDIATE');
            markBackfillStarted();
            await heldBackfill;
            workerDb.exec('COMMIT');
          } catch (error) {
            try {
              workerDb.exec('ROLLBACK');
            } catch {
              // Preserve the original worker failure.
            }
            throw error;
          } finally {
            workerDb.close();
          }
        },
      },
    );
    tracker.handleMediaChange('https://example.com/backfill-test.mp4', 'Backfill Test');
    startBackfill();
    await backfillStarted;
    for (let index = 0; index < 125; index += 1) tracker.recordCardsMined(1);

    const privateApi = tracker as unknown as {
      db: DatabaseSync;
      queue: unknown[];
      droppedWriteCount: number;
      flushNow: () => void;
      writeLock: { locked: boolean };
    };
    assert.equal(privateApi.writeLock.locked, true);
    privateApi.flushNow();

    assert.ok(privateApi.queue.length > 100, 'the protected queue may grow past its normal cap');
    assert.equal(privateApi.droppedWriteCount, 0, 'backfill must not discard playback writes');
    assert.equal(
      (
        privateApi.db.prepare('SELECT COUNT(*) AS total FROM imm_session_events').get() as {
          total: number;
        }
      ).total,
      0,
    );

    const deletion = tracker.deleteSession(999);
    releaseBackfill();
    await deletion;
    await waitForCondition(() => privateApi.queue.length === 0, 5_000);
    assert.equal(
      (
        privateApi.db.prepare('SELECT COUNT(*) AS total FROM imm_session_events').get() as {
          total: number;
        }
      ).total,
      125,
    );
  } finally {
    releaseBackfill();
    if (tracker) {
      await waitForCondition(
        () => !(tracker as unknown as { writeLock: { locked: boolean } }).writeLock.locked,
        5_000,
      );
    }
    tracker?.destroy();
    cleanupDbPath(dbPath);
  }
});

test('startup backfills lifetime summaries when retained sessions exist but summary tables are empty', async () => {
  const dbPath = makeDbPath();
  let tracker: ImmersionTrackerService | null = null;

  try {
    const Ctor = await loadTrackerCtor();
    tracker = new Ctor({ dbPath });
    tracker.handleMediaChange('/tmp/KonoSuba S02E05.mkv', 'Episode 5');
    await waitForPendingAnimeMetadata(tracker);
    tracker.recordCardsMined(2);
    tracker.destroy();

    const db = new Database(dbPath);
    db.exec(`
      DELETE FROM imm_lifetime_media;
      DELETE FROM imm_lifetime_anime;
      DELETE FROM imm_lifetime_applied_sessions;
      UPDATE imm_lifetime_global
      SET
        total_sessions = 0,
        total_active_ms = 0,
        total_cards = 0,
        active_days = 0,
        episodes_started = 0,
        episodes_completed = 0,
        anime_completed = 0
      WHERE global_id = 1;
    `);
    db.close();

    tracker = new Ctor({ dbPath });
    const trackerApi = tracker as unknown as { db: DatabaseSync };
    const globalRow = trackerApi.db
      .prepare(
        'SELECT total_sessions, total_cards, active_days FROM imm_lifetime_global WHERE global_id = 1',
      )
      .get() as {
      total_sessions: number;
      total_cards: number;
      active_days: number;
    } | null;
    const mediaRows = trackerApi.db
      .prepare('SELECT COUNT(*) AS total FROM imm_lifetime_media')
      .get() as { total: number } | null;
    const appliedRows = trackerApi.db
      .prepare('SELECT COUNT(*) AS total FROM imm_lifetime_applied_sessions')
      .get() as { total: number } | null;

    assert.ok(globalRow);
    assert.equal(globalRow?.total_sessions, 1);
    assert.equal(globalRow?.total_cards, 2);
    assert.equal(globalRow?.active_days, 1);
    assert.equal(mediaRows?.total, 1);
    assert.equal(appliedRows?.total, 1);
  } finally {
    tracker?.destroy();
    cleanupDbPath(dbPath);
  }
});

test('startup finalizes stale active sessions and applies lifetime summaries', async () => {
  const dbPath = makeDbPath();
  let tracker: ImmersionTrackerService | null = null;

  try {
    const Ctor = await loadTrackerCtor();
    tracker = new Ctor({ dbPath });
    const trackerApi = tracker as unknown as { db: DatabaseSync };
    const db = trackerApi.db;
    const startedAtMs = trackerNowMs() - 10_000;
    const sampleMs = startedAtMs + 5_000;

    db.prepare(
      `
        INSERT INTO imm_anime (
          anime_id,
          canonical_title,
          normalized_title_key,
          episodes_total,
          CREATED_DATE,
          LAST_UPDATE_DATE
        ) VALUES (?, ?, ?, ?, ?, ?)
      `,
    ).run(1, 'KonoSuba', 'konosuba', 10, toDbTimestamp(startedAtMs), toDbTimestamp(startedAtMs));

    db.prepare(
      `
        INSERT INTO imm_videos (
          video_id,
          video_key,
          canonical_title,
          anime_id,
          watched,
          source_type,
          duration_ms,
          CREATED_DATE,
          LAST_UPDATE_DATE
        ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?)
      `,
    ).run(
      1,
      'local:/tmp/konosuba-s02e05.mkv',
      'KonoSuba S02E05',
      1,
      1,
      1,
      0,
      toDbTimestamp(startedAtMs),
      toDbTimestamp(startedAtMs),
    );

    db.prepare(
      `
        INSERT INTO imm_sessions (
          session_id,
          session_uuid,
          video_id,
          started_at_ms,
          status,
          ended_media_ms,
          CREATED_DATE,
          LAST_UPDATE_DATE
        ) VALUES (?, ?, ?, ?, ?, ?, ?, ?)
      `,
    ).run(
      1,
      '11111111-1111-1111-1111-111111111111',
      1,
      toDbTimestamp(startedAtMs),
      1,
      321000,
      toDbTimestamp(startedAtMs),
      toDbTimestamp(sampleMs),
    );

    db.prepare(
      `
        INSERT INTO imm_session_telemetry (
          session_id,
          sample_ms,
          total_watched_ms,
          active_watched_ms,
          lines_seen,
          tokens_seen,
          cards_mined,
          lookup_count,
          lookup_hits,
          pause_count,
          pause_ms,
          seek_forward_count,
          seek_backward_count,
          media_buffer_events
        ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
      `,
    ).run(1, toDbTimestamp(sampleMs), 5000, 4000, 12, 120, 2, 5, 3, 1, 250, 1, 0, 0);
    db.exec(
      "INSERT OR REPLACE INTO imm_rollup_state(state_key,state_value) VALUES('last_rollup_sample_ms','9999999999999')",
    );

    tracker.destroy();
    tracker = new Ctor({ dbPath });

    const restartedApi = tracker as unknown as { db: DatabaseSync };
    assert.ok(restartedApi.db.prepare('SELECT 1 FROM imm_daily_rollups WHERE total_cards=2').get());
    assert.ok(
      restartedApi.db.prepare('SELECT 1 FROM imm_monthly_rollups WHERE total_cards=2').get(),
    );
    const sessionRow = restartedApi.db
      .prepare(
        `
          SELECT ended_at_ms, status, ended_media_ms, active_watched_ms, tokens_seen, cards_mined
          FROM imm_sessions
          WHERE session_id = 1
        `,
      )
      .get() as {
      ended_at_ms: string | number | null;
      status: number;
      ended_media_ms: number | null;
      active_watched_ms: number;
      tokens_seen: number;
      cards_mined: number;
    } | null;
    const globalRow = restartedApi.db
      .prepare(
        `
          SELECT total_sessions, total_active_ms, total_cards, active_days, episodes_started,
                 episodes_completed
          FROM imm_lifetime_global
          WHERE global_id = 1
        `,
      )
      .get() as {
      total_sessions: number;
      total_active_ms: number;
      total_cards: number;
      active_days: number;
      episodes_started: number;
      episodes_completed: number;
    } | null;
    const mediaRows = restartedApi.db
      .prepare('SELECT COUNT(*) AS total FROM imm_lifetime_media')
      .get() as { total: number } | null;
    const animeRows = restartedApi.db
      .prepare('SELECT COUNT(*) AS total FROM imm_lifetime_anime')
      .get() as { total: number } | null;
    const appliedRows = restartedApi.db
      .prepare('SELECT COUNT(*) AS total FROM imm_lifetime_applied_sessions')
      .get() as { total: number } | null;

    assert.ok(sessionRow);
    assert.equal(sessionRow?.ended_at_ms, toDbTimestamp(sampleMs));
    assert.equal(sessionRow?.status, 2);
    assert.equal(sessionRow?.ended_media_ms, 321_000);
    assert.equal(sessionRow?.active_watched_ms, 4000);
    assert.equal(sessionRow?.tokens_seen, 120);
    assert.equal(sessionRow?.cards_mined, 2);

    assert.ok(globalRow);
    assert.equal(globalRow?.total_sessions, 1);
    assert.equal(globalRow?.total_active_ms, 4000);
    assert.equal(globalRow?.total_cards, 2);
    assert.equal(globalRow?.active_days, 1);
    assert.equal(globalRow?.episodes_started, 1);
    assert.equal(globalRow?.episodes_completed, 1);
    assert.equal(mediaRows?.total, 1);
    assert.equal(animeRows?.total, 1);
    assert.equal(appliedRows?.total, 1);
  } finally {
    tracker?.destroy();
    cleanupDbPath(dbPath);
  }
});

test('persists and retrieves minimum immersion tracking fields', async () => {
  const dbPath = makeDbPath();
  let tracker: ImmersionTrackerService | null = null;

  try {
    const Ctor = await loadTrackerCtor();
    tracker = new Ctor({ dbPath });

    tracker.handleMediaChange('/tmp/episode-3.mkv', 'Episode 3');
    tracker.recordSubtitleLine('alpha beta', 0, 1.2, [
      makeMergedToken({
        surface: 'alpha',
        headword: 'alpha',
        reading: 'alpha',
      }),
      makeMergedToken({
        surface: 'beta',
        headword: 'beta',
        reading: 'beta',
      }),
    ]);
    tracker.recordCardsMined(2);
    tracker.recordLookup(true);
    tracker.recordPlaybackPosition(12.5);

    const privateApi = tracker as unknown as {
      flushTelemetry: (force?: boolean) => void;
      flushNow: () => void;
    };
    privateApi.flushTelemetry(true);
    privateApi.flushNow();

    const summaries = await tracker.getSessionSummaries(10);
    assert.ok(summaries.length >= 1);
    assert.ok(summaries[0]!.linesSeen >= 1);
    assert.ok(summaries[0]!.cardsMined >= 2);

    tracker.destroy();

    const db = new Database(dbPath);
    const videoRow = db
      .prepare('SELECT canonical_title, source_path, duration_ms FROM imm_videos LIMIT 1')
      .get() as {
      canonical_title: string;
      source_path: string | null;
      duration_ms: number;
    } | null;
    const telemetryRow = db
      .prepare(
        `SELECT lines_seen, tokens_seen, cards_mined
         FROM imm_session_telemetry
         ORDER BY sample_ms DESC, telemetry_id DESC
         LIMIT 1`,
      )
      .get() as {
      lines_seen: number;
      tokens_seen: number;
      cards_mined: number;
    } | null;
    db.close();

    assert.ok(videoRow);
    assert.equal(videoRow?.canonical_title, 'Episode 3');
    assert.equal(videoRow?.source_path, '/tmp/episode-3.mkv');
    assert.ok(Number(videoRow?.duration_ms ?? -1) >= 0);

    assert.ok(telemetryRow);
    assert.ok(Number(telemetryRow?.lines_seen ?? 0) >= 1);
    assert.ok(Number(telemetryRow?.tokens_seen ?? 0) >= 2);
    assert.ok(Number(telemetryRow?.cards_mined ?? 0) >= 2);
  } finally {
    tracker?.destroy();
    cleanupDbPath(dbPath);
  }
});

test('recordYomitanLookup persists a dedicated lookup counter without changing annotation lookup metrics', async () => {
  const dbPath = makeDbPath();
  let tracker: ImmersionTrackerService | null = null;

  try {
    const Ctor = await loadTrackerCtor();
    tracker = new Ctor({ dbPath });

    tracker.handleMediaChange('/tmp/episode-yomitan.mkv', 'Episode Yomitan');
    tracker.recordSubtitleLine('alpha beta gamma', 0, 1.2);
    tracker.recordLookup(true);
    tracker.recordYomitanLookup();

    const privateApi = tracker as unknown as {
      flushTelemetry: (force?: boolean) => void;
      flushNow: () => void;
    };
    privateApi.flushTelemetry(true);
    privateApi.flushNow();

    const summaries = await tracker.getSessionSummaries(10);
    assert.ok(summaries.length >= 1);
    assert.equal(summaries[0]?.lookupCount, 1);
    assert.equal(summaries[0]?.lookupHits, 1);
    assert.equal(summaries[0]?.yomitanLookupCount, 1);
    assert.deepEqual(await tracker.getSessionEvents(summaries[0]!.sessionId, 10, [3]), []);

    tracker.destroy();

    const db = new Database(dbPath);
    const sessionRow = db
      .prepare('SELECT lookup_count, lookup_hits, yomitan_lookup_count FROM imm_sessions LIMIT 1')
      .get() as {
      lookup_count: number;
      lookup_hits: number;
      yomitan_lookup_count: number;
    } | null;
    const eventRow = db
      .prepare(
        'SELECT event_type FROM imm_session_events WHERE event_type = ? ORDER BY ts_ms DESC LIMIT 1',
      )
      .get(9) as { event_type: number } | null;
    db.close();

    assert.equal(sessionRow?.lookup_count, 1);
    assert.equal(sessionRow?.lookup_hits, 1);
    assert.equal(sessionRow?.yomitan_lookup_count, 1);
    assert.equal(eventRow?.event_type, 9);
  } finally {
    tracker?.destroy();
    cleanupDbPath(dbPath);
  }
});

test('moveCharacterNames covers lines still waiting to be written', async () => {
  const dbPath = makeDbPath();
  let tracker: ImmersionTrackerService | null = null;

  try {
    const Ctor = await loadTrackerCtor();
    tracker = new Ctor({ dbPath });
    tracker.handleMediaChange('/tmp/K-ON S01E01.mkv', 'Episode 1');
    await waitForPendingAnimeMetadata(tracker);
    const privateApi = tracker as unknown as {
      db: DatabaseSync;
      flushTelemetry: (force?: boolean) => void;
      flushNow: () => void;
    };
    privateApi.flushTelemetry(true);
    privateApi.flushNow();
    privateApi.db.exec('UPDATE imm_anime SET anilist_id = 5680');

    tracker.recordSubtitleLine('唯', 0, 1, [
      makeMergedToken({
        surface: '唯',
        headword: '唯',
        reading: 'ゆい',
        partOfSpeech: PartOfSpeech.noun,
        pos1: '名詞',
        pos2: '一般',
      }),
    ]);

    assert.equal(await tracker.moveCharacterNames(5680, [{ term: '唯', reading: 'ゆい' }]), 1);
    assert.deepEqual(privateApi.db.prepare('SELECT word, is_name FROM imm_words').all(), [
      { word: '唯', is_name: 1 },
    ]);
  } finally {
    tracker?.destroy();
    cleanupDbPath(dbPath);
  }
});

test('recordSubtitleLine persists counted allowed tokenized vocabulary rows and subtitle-line occurrences', async () => {
  const dbPath = makeDbPath();
  let tracker: ImmersionTrackerService | null = null;

  try {
    const Ctor = await loadTrackerCtor();
    tracker = new Ctor({ dbPath });

    tracker.handleMediaChange('/tmp/Little Witch Academia S02E04.mkv', 'Episode 4');
    await waitForPendingAnimeMetadata(tracker);
    tracker.recordSubtitleLine('猫 猫 日 日 は 知っている', 0, 1, [
      makeMergedToken({
        surface: '猫',
        headword: '猫',
        reading: 'ねこ',
        partOfSpeech: PartOfSpeech.noun,
        pos1: '名詞',
        pos2: '一般',
      }),
      makeMergedToken({
        surface: '猫',
        headword: '猫',
        reading: 'ねこ',
        partOfSpeech: PartOfSpeech.noun,
        pos1: '名詞',
        pos2: '一般',
      }),
      makeMergedToken({
        surface: 'は',
        headword: 'は',
        reading: 'は',
        partOfSpeech: PartOfSpeech.particle,
        pos1: '助詞',
        pos2: '係助詞',
      }),
      makeMergedToken({
        surface: '知っている',
        headword: '知る',
        reading: 'しっている',
        headwordReading: 'しる',
        partOfSpeech: PartOfSpeech.other,
        pos1: '動詞',
        pos2: '自立',
      }),
      makeMergedToken({
        surface: '猫',
        headword: '猫',
        reading: 'ねこ',
        partOfSpeech: PartOfSpeech.noun,
        pos1: '名詞',
        pos2: '一般',
        isNameMatch: true,
      }),
      makeMergedToken({
        surface: '猫',
        headword: '猫',
        reading: 'びょう',
        partOfSpeech: PartOfSpeech.noun,
        pos1: '名詞',
        pos2: '固有名詞',
      }),
    ]);

    const privateApi = tracker as unknown as {
      flushTelemetry: (force?: boolean) => void;
      flushNow: () => void;
    };
    privateApi.flushTelemetry(true);
    privateApi.flushNow();

    const db = new Database(dbPath);
    const rows = db
      .prepare(
        `SELECT headword, word, reading, headword_reading, is_name, part_of_speech, pos1, pos2, frequency
         FROM imm_words
         ORDER BY id ASC`,
      )
      .all() as Array<{
      headword: string;
      word: string;
      reading: string;
      headword_reading: string;
      is_name: number;
      part_of_speech: string;
      pos1: string;
      pos2: string;
      frequency: number;
    }>;
    const lineRows = db
      .prepare(
        `SELECT video_id, anime_id, line_index, segment_start_ms, segment_end_ms, text
         FROM imm_subtitle_lines
         ORDER BY line_id ASC`,
      )
      .all() as Array<{
      video_id: number;
      anime_id: number | null;
      line_index: number;
      segment_start_ms: number | null;
      segment_end_ms: number | null;
      text: string;
    }>;
    const wordOccurrenceRows = db
      .prepare(
        `SELECT o.occurrence_count, w.headword, w.word, w.reading
         FROM imm_word_line_occurrences o
         JOIN imm_words w ON w.id = o.word_id
         ORDER BY o.line_id ASC, o.word_id ASC`,
      )
      .all() as Array<{
      occurrence_count: number;
      headword: string;
      word: string;
      reading: string;
    }>;
    const kanjiOccurrenceRows = db
      .prepare(
        `SELECT o.occurrence_count, k.kanji
         FROM imm_kanji_line_occurrences o
         JOIN imm_kanji k ON k.id = o.kanji_id
         ORDER BY o.line_id ASC, k.kanji ASC`,
      )
      .all() as Array<{
      occurrence_count: number;
      kanji: string;
    }>;
    db.close();

    assert.deepEqual(rows, [
      {
        headword: '猫',
        word: '猫',
        reading: 'ねこ',
        headword_reading: '',
        is_name: 0,
        part_of_speech: PartOfSpeech.noun,
        pos1: '名詞',
        pos2: '一般',
        frequency: 2,
      },
      {
        headword: '知る',
        word: '知っている',
        reading: 'しっている',
        headword_reading: 'しる',
        is_name: 0,
        part_of_speech: PartOfSpeech.verb,
        pos1: '動詞',
        pos2: '自立',
        frequency: 1,
      },
      {
        headword: '猫',
        word: '猫',
        reading: 'ねこ',
        headword_reading: '',
        is_name: 1,
        part_of_speech: PartOfSpeech.noun,
        pos1: '名詞',
        pos2: '一般',
        frequency: 1,
      },
      {
        headword: '猫',
        word: '猫',
        reading: 'びょう',
        headword_reading: '',
        is_name: 1,
        part_of_speech: PartOfSpeech.noun,
        pos1: '名詞',
        pos2: '固有名詞',
        frequency: 1,
      },
    ]);
    assert.equal(lineRows.length, 1);
    assert.equal(lineRows[0]?.line_index, 1);
    assert.equal(lineRows[0]?.segment_start_ms, 0);
    assert.equal(lineRows[0]?.segment_end_ms, 1000);
    assert.equal(lineRows[0]?.text, '猫 猫 日 日 は 知っている');
    assert.ok(lineRows[0]?.video_id);
    assert.ok(lineRows[0]?.anime_id);
    assert.deepEqual(wordOccurrenceRows, [
      {
        occurrence_count: 2,
        headword: '猫',
        word: '猫',
        reading: 'ねこ',
      },
      {
        occurrence_count: 1,
        headword: '知る',
        word: '知っている',
        reading: 'しっている',
      },
      {
        occurrence_count: 1,
        headword: '猫',
        word: '猫',
        reading: 'ねこ',
      },
      {
        occurrence_count: 1,
        headword: '猫',
        word: '猫',
        reading: 'びょう',
      },
    ]);
    assert.deepEqual(kanjiOccurrenceRows, [
      {
        occurrence_count: 2,
        kanji: '日',
      },
      {
        occurrence_count: 2,
        kanji: '猫',
      },
      {
        occurrence_count: 1,
        kanji: '知',
      },
    ]);
  } finally {
    tracker?.destroy();
    cleanupDbPath(dbPath);
  }
});

test('recordSubtitleLine counts exact Yomitan tokens for session metrics', async () => {
  const dbPath = makeDbPath();
  let tracker: ImmersionTrackerService | null = null;

  try {
    const Ctor = await loadTrackerCtor();
    tracker = new Ctor({ dbPath });

    tracker.handleMediaChange('/tmp/token-counting.mkv', 'Token Counting');
    tracker.recordSubtitleLine('猫 猫 日 日 は 知っている', 0, 1, [
      makeMergedToken({
        surface: '猫',
        headword: '猫',
        reading: 'ねこ',
        partOfSpeech: PartOfSpeech.noun,
        pos1: '名詞',
      }),
      makeMergedToken({
        surface: '猫',
        headword: '猫',
        reading: 'ねこ',
        partOfSpeech: PartOfSpeech.noun,
        pos1: '名詞',
      }),
      makeMergedToken({
        surface: 'は',
        headword: 'は',
        reading: 'は',
        partOfSpeech: PartOfSpeech.particle,
        pos1: '助詞',
      }),
      makeMergedToken({
        surface: '知っている',
        headword: '知る',
        reading: 'しっている',
        partOfSpeech: PartOfSpeech.other,
        pos1: '動詞',
      }),
    ]);

    const privateApi = tracker as unknown as {
      flushTelemetry: (force?: boolean) => void;
      flushNow: () => void;
    };
    privateApi.flushTelemetry(true);
    privateApi.flushNow();

    const summaries = await tracker.getSessionSummaries(10);
    assert.equal(summaries[0]?.tokensSeen, 4);
  } finally {
    tracker?.destroy();
    cleanupDbPath(dbPath);
  }
});

test('recordSubtitleLine leaves session token counts at zero when tokenization is unavailable', async () => {
  const dbPath = makeDbPath();
  let tracker: ImmersionTrackerService | null = null;

  try {
    const Ctor = await loadTrackerCtor();
    tracker = new Ctor({ dbPath });

    tracker.handleMediaChange('/tmp/no-tokenization.mkv', 'No Tokenization');
    tracker.recordSubtitleLine('alpha beta gamma', 0, 1.2, null);

    const privateApi = tracker as unknown as {
      flushTelemetry: (force?: boolean) => void;
      flushNow: () => void;
    };
    privateApi.flushTelemetry(true);
    privateApi.flushNow();

    const summaries = await tracker.getSessionSummaries(10);
    assert.equal(summaries[0]?.tokensSeen, 0);
  } finally {
    tracker?.destroy();
    cleanupDbPath(dbPath);
  }
});

test('recordSubtitleLine skips invalid cue timing and still stores the later valid cue', async () => {
  const dbPath = makeDbPath();
  let tracker: ImmersionTrackerService | null = null;

  try {
    const Ctor = await loadTrackerCtor();
    tracker = new Ctor({ dbPath });

    tracker.handleMediaChange('/tmp/timing.mkv', 'Timing');
    tracker.recordSubtitleLine('same subtitle', 953.991, 953.891);
    tracker.recordSubtitleLine('same subtitle', 953.991, 956.56);

    const privateApi = tracker as unknown as {
      flushTelemetry: (force?: boolean) => void;
      flushNow: () => void;
    };
    privateApi.flushTelemetry(true);
    privateApi.flushNow();

    const db = new Database(dbPath);
    const rows = db
      .prepare(
        `SELECT line_index, segment_start_ms, segment_end_ms, text
         FROM imm_subtitle_lines
         ORDER BY line_id ASC`,
      )
      .all() as Array<{
      line_index: number;
      segment_start_ms: number | null;
      segment_end_ms: number | null;
      text: string;
    }>;
    db.close();

    assert.deepEqual(rows, [
      {
        line_index: 1,
        segment_start_ms: 953991,
        segment_end_ms: 956560,
        text: 'same subtitle',
      },
    ]);
  } finally {
    tracker?.destroy();
    cleanupDbPath(dbPath);
  }
});

test('subtitle-line event payload omits duplicated subtitle text', async () => {
  const dbPath = makeDbPath();
  let tracker: ImmersionTrackerService | null = null;

  try {
    const Ctor = await loadTrackerCtor();
    tracker = new Ctor({ dbPath });
    tracker.handleMediaChange('/tmp/payload-dup-test.mkv', 'Payload Dup Test');
    tracker.recordSubtitleLine('same line text', 0, 1);

    const privateApi = tracker as unknown as {
      flushTelemetry: (force?: boolean) => void;
      flushNow: () => void;
      db: DatabaseSync;
    };
    privateApi.flushTelemetry(true);
    privateApi.flushNow();

    const row = privateApi.db
      .prepare(
        `
          SELECT payload_json AS payloadJson
          FROM imm_session_events
          WHERE event_type = ?
          ORDER BY event_id DESC
          LIMIT 1
        `,
      )
      .get(1) as { payloadJson: string | null } | null;
    assert.ok(row?.payloadJson);
    const parsed = JSON.parse(row?.payloadJson ?? '{}') as {
      event?: string;
      tokens?: number;
      text?: string;
    };
    assert.equal(parsed.event, 'subtitle-line');
    assert.equal(typeof parsed.tokens, 'number');
    assert.equal('text' in parsed, false);
  } finally {
    tracker?.destroy();
    cleanupDbPath(dbPath);
  }
});

test('recordPlaybackPosition marks watched at 85% completion', async () => {
  const dbPath = makeDbPath();
  let tracker: ImmersionTrackerService | null = null;

  try {
    const Ctor = await loadTrackerCtor();
    tracker = new Ctor({ dbPath });

    tracker.handleMediaChange('/tmp/episode-85.mkv', 'Episode 85');
    tracker.recordMediaDuration(100);
    await waitForPendingAnimeMetadata(tracker);

    const privateApi = tracker as unknown as {
      db: DatabaseSync;
      sessionState: { videoId: number } | null;
    };
    const videoId = privateApi.sessionState?.videoId;
    assert.ok(videoId);

    tracker.recordPlaybackPosition(84);
    let row = privateApi.db
      .prepare('SELECT watched FROM imm_videos WHERE video_id = ?')
      .get(videoId) as { watched: number } | null;
    assert.equal(row?.watched, 0);

    tracker.recordPlaybackPosition(85);
    row = privateApi.db
      .prepare('SELECT watched FROM imm_videos WHERE video_id = ?')
      .get(videoId) as { watched: number } | null;
    assert.equal(row?.watched, 1);
  } finally {
    tracker?.destroy();
    cleanupDbPath(dbPath);
  }
});

test('flushTelemetry checkpoints latest playback position on the active session row', async () => {
  const dbPath = makeDbPath();
  let tracker: ImmersionTrackerService | null = null;

  try {
    const Ctor = await loadTrackerCtor();
    tracker = new Ctor({ dbPath });

    tracker.handleMediaChange(
      '/tmp/episode-progress-checkpoint.mkv',
      'Episode Progress Checkpoint',
    );
    tracker.recordPlaybackPosition(91);

    const privateApi = tracker as unknown as {
      db: DatabaseSync;
      sessionState: { sessionId: number } | null;
      flushTelemetry: (force?: boolean) => void;
      flushNow: () => void;
    };
    const sessionId = privateApi.sessionState?.sessionId;
    assert.ok(sessionId);

    privateApi.flushTelemetry(true);
    privateApi.flushNow();

    const row = privateApi.db
      .prepare('SELECT ended_media_ms FROM imm_sessions WHERE session_id = ?')
      .get(sessionId) as { ended_media_ms: number | null } | null;

    assert.ok(row);
    assert.equal(row?.ended_media_ms, 91_000);
  } finally {
    tracker?.destroy();
    cleanupDbPath(dbPath);
  }
});

test('subtitle lines during playback are not counted as seeks', async () => {
  const dbPath = makeDbPath();
  let tracker: ImmersionTrackerService | null = null;

  try {
    const Ctor = await loadTrackerCtor();
    tracker = new Ctor({ dbPath });
    tracker.handleMediaChange('/tmp/episode-seeks.mkv', 'Episode Seeks');
    const { sessionState } = tracker as unknown as {
      sessionState: { seekForwardCount: number; seekBackwardCount: number };
    };

    // Straight playback through five 3 s lines, sampled every 0.5 s. The first line
    // arrives before mpv's first position.
    for (let tick = 0; tick < 30; tick += 1) {
      const time = tick / 2;
      if (time % 3 === 0) tracker.recordSubtitleLine(`line ${time}`, time, time + 3, [], null);
      tracker.recordPlaybackPosition(time);
    }
    assert.equal(sessionState.seekForwardCount, 0);
    assert.equal(sessionState.seekBackwardCount, 0);

    tracker.recordPlaybackPosition(9.5);
    assert.equal(sessionState.seekBackwardCount, 1);
    tracker.recordPlaybackPosition(14.5);
    assert.equal(sessionState.seekForwardCount, 1);
  } finally {
    tracker?.destroy();
    cleanupDbPath(dbPath);
  }
});

test('recordSubtitleLine advances session checkpoint progress when playback position is unavailable', async () => {
  const dbPath = makeDbPath();
  let tracker: ImmersionTrackerService | null = null;

  try {
    const Ctor = await loadTrackerCtor();
    tracker = new Ctor({ dbPath });

    tracker.handleMediaChange(
      'https://stream.example.com/subtitle-progress.m3u8',
      'Subtitle Progress',
    );
    tracker.recordSubtitleLine('line one', 170, 185, [], null);

    const privateApi = tracker as unknown as {
      db: DatabaseSync;
      sessionState: { sessionId: number } | null;
      flushTelemetry: (force?: boolean) => void;
      flushNow: () => void;
    };
    const sessionId = privateApi.sessionState?.sessionId;
    assert.ok(sessionId);

    privateApi.flushTelemetry(true);
    privateApi.flushNow();

    const row = privateApi.db
      .prepare('SELECT ended_media_ms FROM imm_sessions WHERE session_id = ?')
      .get(sessionId) as { ended_media_ms: number | null } | null;

    assert.equal(row?.ended_media_ms, 185_000);
  } finally {
    tracker?.destroy();
    cleanupDbPath(dbPath);
  }
});

test('deleteSession ignores the currently active session and keeps new writes flushable', async () => {
  const dbPath = makeDbPath();
  let tracker: ImmersionTrackerService | null = null;

  try {
    const Ctor = await loadTrackerCtor();
    tracker = new Ctor({ dbPath });
    tracker.handleMediaChange('/tmp/active-delete-test.mkv', 'Active Delete Test');

    const privateApi = tracker as unknown as {
      sessionState: { sessionId: number } | null;
      flushTelemetry: (force?: boolean) => void;
      flushNow: () => void;
      queue: unknown[];
    };
    const sessionId = privateApi.sessionState?.sessionId;
    assert.ok(sessionId);

    tracker.recordSubtitleLine('before delete', 0, 1);
    privateApi.flushTelemetry(true);
    privateApi.flushNow();

    await tracker.deleteSession(sessionId);

    tracker.recordSubtitleLine('after delete', 1, 2);
    privateApi.flushTelemetry(true);
    privateApi.flushNow();

    const db = new Database(dbPath);
    const sessionCountRow = db
      .prepare('SELECT COUNT(*) AS total FROM imm_sessions WHERE session_id = ?')
      .get(sessionId) as { total: number };
    const subtitleLineCountRow = db
      .prepare('SELECT COUNT(*) AS total FROM imm_subtitle_lines WHERE session_id = ?')
      .get(sessionId) as { total: number };
    db.close();

    assert.equal(sessionCountRow.total, 1);
    assert.equal(subtitleLineCountRow.total, 2);
    assert.equal(privateApi.queue.length, 0);
  } finally {
    tracker?.destroy();
    cleanupDbPath(dbPath);
  }
});

test('delete unlock flushes a duration change without any queued events', async () => {
  const dbPath = makeDbPath();
  const Tracker = await loadTrackerCtor();
  const tracker = new Tracker(
    { dbPath },
    {
      runDeleteMaintenanceTask: async () => {
        tracker.recordMediaDuration(95);
      },
    },
  );
  const db = new Database(dbPath);
  try {
    tracker.handleMediaChange('/tmp/previous.mkv', 'Previous');
    tracker.handleMediaChange('/tmp/current.mkv', 'Current');
    await tracker.deleteSession(1);
    await waitForCondition(() =>
      Boolean(db.prepare('SELECT 1 FROM imm_videos WHERE duration_ms=95000').get()),
    );
  } finally {
    tracker.destroy();
    db.close();
    cleanupDbPath(dbPath);
  }
});

test('a delayed completion keeps its time and cannot override a newer clear from another writer', async () => {
  const dbPath = makeDbPath();
  const Tracker = await loadTrackerCtor();
  const tracker = new Tracker({ dbPath });
  const peer = new Database(dbPath);
  const previous = globalThis.__subminerTestNowMs;
  try {
    const at = trackerNowMs();
    globalThis.__subminerTestNowMs = at;
    tracker.handleMediaChange('/tmp/episode.mkv', 'Episode');
    tracker.recordMediaDuration(100);
    tracker.recordPlaybackPosition(84);
    peer.exec('BEGIN IMMEDIATE');
    tracker.recordPlaybackPosition(85);
    tracker.handleMediaChange(null, null);
    globalThis.__subminerTestNowMs = at + 5000;
    tracker.handleMediaChange('/tmp/episode.mkv', 'Episode');
    peer.exec('COMMIT');
    tracker.recordMediaDuration(102);
    assert.ok(
      peer.prepare('SELECT 1 FROM imm_videos WHERE watched=1 AND watched_updated_at_ms=?').get(at),
    );
    peer.exec('BEGIN IMMEDIATE');
    await tracker.markActiveVideoWatched();
    peer.prepare('UPDATE imm_videos SET watched=0, watched_updated_at_ms=?').run(at + 6000);
    peer.exec('COMMIT');
    globalThis.__subminerTestNowMs = at + 7000;
    tracker.destroy();
    assert.ok(
      peer
        .prepare('SELECT 1 FROM imm_videos WHERE watched=0 AND watched_updated_at_ms=?')
        .get(at + 6000),
    );
  } finally {
    globalThis.__subminerTestNowMs = previous;
    peer.close();
    tracker.destroy();
    cleanupDbPath(dbPath);
  }
});

test('an explicit unwatched edit supersedes a playback mark buffered behind a writer', async () => {
  const dbPath = makeDbPath();
  const Tracker = await loadTrackerCtor();
  const tracker = new Tracker({ dbPath });
  const db = new Database(dbPath);
  const previous = globalThis.__subminerTestNowMs;
  try {
    const at = trackerNowMs();
    globalThis.__subminerTestNowMs = at;
    tracker.handleMediaChange('/tmp/episode.mkv', 'Episode');
    tracker.recordMediaDuration(100);
    tracker.recordPlaybackPosition(84);
    db.exec('BEGIN IMMEDIATE');
    tracker.recordPlaybackPosition(85);
    db.exec('ROLLBACK');
    globalThis.__subminerTestNowMs = at + 1;
    await tracker.setVideoWatched(1, false);
    tracker.recordMediaDuration(102);
    assert.ok(db.prepare('SELECT 1 FROM imm_videos WHERE video_id=1 AND duration_ms=102000').get());
    assert.ok(db.prepare('SELECT 1 FROM imm_videos WHERE video_id=1 AND watched=0').get());
    // A clear wins timestamp ties, so the next playback mark must be strictly later.
    globalThis.__subminerTestNowMs = at + 2;
    await tracker.markActiveVideoWatched();
    assert.ok(db.prepare('SELECT 1 FROM imm_videos WHERE video_id=1 AND watched=1').get());
    db.exec('BEGIN IMMEDIATE');
    globalThis.__subminerTestNowMs = at + 3;
    await tracker.markActiveVideoWatched();
    tracker.handleMediaChange(null, null);
    db.exec('ROLLBACK');
    globalThis.__subminerTestNowMs = at + 4;
    await tracker.setVideoWatched(1, false);
    tracker.destroy();
    assert.ok(db.prepare('SELECT 1 FROM imm_videos WHERE video_id=1 AND watched=0').get());
  } finally {
    globalThis.__subminerTestNowMs = previous;
    tracker.destroy();
    db.close();
    cleanupDbPath(dbPath);
  }
});

test('unwatched matches buffered episodes before their video ID is visible', async () => {
  const dbPath = makeDbPath();
  const Tracker = await loadTrackerCtor();
  const tracker = new Tracker({ dbPath });
  const peer = new Database(dbPath);
  try {
    peer.exec(`BEGIN IMMEDIATE;
      INSERT INTO imm_videos(video_id,video_key,canonical_title,source_type,duration_ms)
      VALUES(1,'local:/tmp/buffered.mkv','Buffered',1,0)`);
    tracker.handleMediaChange('/tmp/buffered.mkv', 'Buffered');
    await tracker.markActiveVideoWatched();
    tracker.handleMediaChange(null, null);
    tracker.handleMediaChange('/tmp/buffered.mkv', 'Buffered');
    await tracker.markActiveVideoWatched();
    peer.exec('COMMIT');
    await tracker.setVideoWatched(1, false);
    tracker.handleMediaChange(null, null);
    assert.ok(peer.prepare('SELECT 1 FROM imm_videos WHERE video_id=1 AND watched=0').get());
    assert.equal(peer.prepare('SELECT 1 FROM imm_sessions WHERE video_id=1').all().length, 2);
  } finally {
    tracker.destroy();
    peer.close();
    cleanupDbPath(dbPath);
  }
});

test('startup recovery defers while a sync snapshot owns the maintenance lock', async () => {
  const dbPath = makeDbPath();
  const Tracker = await loadTrackerCtor();
  const lock = new Database(dbPath + '.maintenance');
  try {
    lock.exec('BEGIN IMMEDIATE');
    assert.throws(() => new Tracker({ dbPath }), /locked|busy/i);
    lock.exec('ROLLBACK');
    new Tracker({ dbPath }).destroy();
  } finally {
    lock.close();
    cleanupDbPath(dbPath);
  }
});

test('deleteSession yields the main event loop while delete maintenance is pending', async () => {
  const dbPath = makeDbPath();
  let tracker: ImmersionTrackerService | null = null;
  const deleteGate: { release?: () => void } = {};
  let deleteRunnerCalled = false;
  let bufferedWritesAtDeleteStart = -1;

  try {
    const Ctor = await loadTrackerCtor();
    const createdTracker = new Ctor(
      { dbPath, policy: { queueCap: 100 } },
      {
        runDeleteMaintenanceTask: async () => {
          deleteRunnerCalled = true;
          bufferedWritesAtDeleteStart = (tracker as unknown as { queue: unknown[] }).queue.length;
          await new Promise<void>((resolve) => {
            deleteGate.release = resolve;
          });
        },
      },
    );
    tracker = createdTracker;
    createdTracker.handleMediaChange('/tmp/delete-yield-first.mkv', 'Delete Yield First');
    createdTracker.handleMediaChange('/tmp/delete-yield-active.mkv', 'Delete Yield Active');

    const privateApi = createdTracker as unknown as {
      db: DatabaseSync;
      queue: unknown[];
      flushNow: () => void;
    };
    const sessionId = (
      privateApi.db
        .prepare(
          `SELECT session_id AS sessionId
           FROM imm_sessions
           WHERE ended_at_ms IS NOT NULL
           ORDER BY session_id
           LIMIT 1`,
        )
        .get() as { sessionId: number } | null
    )?.sessionId;
    assert.ok(sessionId);

    const deletePromise = createdTracker.deleteSession(sessionId);
    let timerAdvanced = false;
    setTimeout(() => {
      timerAdvanced = true;
    }, 0);

    await waitForCondition(() => deleteRunnerCalled);
    assert.equal(deleteRunnerCalled, true, 'delete should be dispatched to the maintenance runner');
    assert.equal(
      bufferedWritesAtDeleteStart,
      0,
      'writes buffered before delete should flush first',
    );
    await waitForCondition(() => timerAdvanced);

    for (let i = 0; i < 120; i++)
      createdTracker.recordSubtitleLine('queued during delete ' + i, i, i + 0.9);
    privateApi.flushNow();
    assert.ok(
      privateApi.queue.length > 100,
      'maintenance must preserve writes beyond the queue cap',
    );

    assert.ok(deleteGate.release);
    const rebuild = createdTracker.rebuildLifetimeSummaries();
    deleteGate.release();
    await Promise.all([deletePromise, rebuild]);
  } finally {
    deleteGate.release?.();
    tracker?.destroy();
    cleanupDbPath(dbPath);
  }
});

test('delete maintenance flushes the entire write queue before locking writes', async () => {
  const dbPath = makeDbPath();
  let tracker: ImmersionTrackerService | null = null;
  const deleteGate: { release?: () => void } = {};
  let queuedWritesAtDeleteStart = -1;
  let writeLockedAtDeleteStart = false;

  try {
    const Ctor = await loadTrackerCtor();
    tracker = new Ctor(
      { dbPath },
      {
        runDeleteMaintenanceTask: async () => {
          const privateApi = tracker as unknown as {
            queue: unknown[];
            writeLock: { locked: boolean };
          };
          queuedWritesAtDeleteStart = privateApi.queue.length;
          writeLockedAtDeleteStart = privateApi.writeLock.locked;
          await new Promise<void>((resolve) => {
            deleteGate.release = resolve;
          });
        },
      },
    );

    const privateApi = tracker as unknown as {
      batchSize: number;
      flushNow: () => void;
      queue: unknown[];
    };
    privateApi.batchSize = 1;
    privateApi.queue.push({}, {}, {});
    privateApi.flushNow = () => {
      privateApi.queue.shift();
    };

    const deletePromise = tracker.deleteSession(101);
    await waitForCondition(() => deleteGate.release !== undefined);

    assert.equal(queuedWritesAtDeleteStart, 0);
    assert.equal(writeLockedAtDeleteStart, true);

    deleteGate.release?.();
    await deletePromise;
  } finally {
    deleteGate.release?.();
    tracker?.destroy();
    cleanupDbPath(dbPath);
  }
});

test('delete maintenance tasks stay serialized under concurrent requests', async () => {
  const dbPath = makeDbPath();
  let tracker: ImmersionTrackerService | null = null;
  const releases: Array<() => void> = [];
  let activeTasks = 0;
  let maxActiveTasks = 0;

  try {
    const Ctor = await loadTrackerCtor();
    tracker = new Ctor(
      { dbPath },
      {
        runDeleteMaintenanceTask: async () => {
          activeTasks += 1;
          maxActiveTasks = Math.max(maxActiveTasks, activeTasks);
          await new Promise<void>((resolve) => {
            releases.push(resolve);
          });
          activeTasks -= 1;
        },
      },
    );

    const firstDelete = tracker.deleteSession(101);
    await waitForCondition(() => releases.length === 1);
    assert.equal(maxActiveTasks, 1);

    const secondDelete = tracker.deleteSession(102);

    releases[0]?.();
    await waitForCondition(() => releases.length === 2);
    assert.equal(maxActiveTasks, 1);

    releases[1]?.();
    await Promise.all([firstDelete, secondDelete]);
  } finally {
    for (const release of releases) release();
    tracker?.destroy();
    cleanupDbPath(dbPath);
  }
});

test('concurrent delete requests share one maintenance worker batch', async () => {
  const dbPath = makeDbPath();
  let tracker: ImmersionTrackerService | null = null;
  const tasks: unknown[] = [];

  try {
    const Ctor = await loadTrackerCtor();
    tracker = new Ctor(
      { dbPath },
      {
        runDeleteMaintenanceTask: async (_path, task) => {
          tasks.push(task);
        },
      },
    );

    const firstDelete = tracker.deleteSession(201);
    const secondDelete = tracker.deleteSessions([202, 203]);
    const thirdDelete = tracker.deleteVideo(204);
    await Promise.all([firstDelete, secondDelete, thirdDelete]);

    assert.equal(tasks.length, 1, 'concurrent deletes should use one maintenance pass');
    assert.deepEqual(tasks[0], {
      kind: 'batch',
      tasks: [
        { kind: 'session', sessionId: 201 },
        { kind: 'sessions', sessionIds: [202, 203] },
        { kind: 'video', videoId: 204 },
      ],
    });
  } finally {
    tracker?.destroy();
    cleanupDbPath(dbPath);
  }
});

test('destroy rejects delete requests waiting behind active maintenance', async () => {
  const dbPath = makeDbPath();
  let tracker: ImmersionTrackerService | null = null;
  let releaseFirstTask: () => void = () => {};

  try {
    const Ctor = await loadTrackerCtor();
    let markFirstTaskStarted: () => void = () => {};
    const firstTaskStarted = new Promise<void>((resolve) => {
      markFirstTaskStarted = resolve;
    });
    tracker = new Ctor(
      { dbPath },
      {
        runDeleteMaintenanceTask: async () => {
          markFirstTaskStarted();
          await new Promise<void>((resolve) => {
            releaseFirstTask = resolve;
          });
        },
      },
    );

    const firstDelete = tracker.deleteSession(301);
    await firstTaskStarted;
    const queuedDelete = tracker.deleteSession(302);
    tracker.destroy();

    const queuedOutcome = await Promise.race([
      queuedDelete.then(
        () => 'resolved',
        (error: unknown) =>
          error instanceof Error && /shutting down/.test(error.message)
            ? 'rejected'
            : 'wrong-error',
      ),
      new Promise<'pending'>((resolve) => setTimeout(() => resolve('pending'), 25)),
    ]);
    assert.equal(queuedOutcome, 'rejected');
    releaseFirstTask();
    await firstDelete;
  } finally {
    releaseFirstTask();
    tracker?.destroy();
    cleanupDbPath(dbPath);
  }
});

test('delete requested after destroy rejects without running maintenance', async () => {
  const dbPath = makeDbPath();
  let maintenanceCalls = 0;
  const Ctor = await loadTrackerCtor();
  const tracker = new Ctor(
    { dbPath },
    {
      runDeleteMaintenanceTask: async () => {
        maintenanceCalls += 1;
      },
    },
  );

  tracker.destroy();

  await assert.rejects(tracker.deleteSession(303), /shutting down/);
  assert.equal(maintenanceCalls, 0);
  cleanupDbPath(dbPath);
});

test('deleteSessions skips maintenance when no sessions are deletable', async () => {
  const dbPath = makeDbPath();
  let tracker: ImmersionTrackerService | null = null;
  const tasks: unknown[] = [];

  try {
    const Ctor = await loadTrackerCtor();
    tracker = new Ctor(
      { dbPath },
      {
        runDeleteMaintenanceTask: async (_path, task) => {
          tasks.push(task);
        },
      },
    );

    await tracker.deleteSessions([]);

    assert.deepEqual(tasks, []);
  } finally {
    tracker?.destroy();
    cleanupDbPath(dbPath);
  }
});

test('queued video delete is skipped when that video becomes active before dispatch', async () => {
  const dbPath = makeDbPath();
  let tracker: ImmersionTrackerService | null = null;
  const tasks: Array<{ kind: string }> = [];
  let releaseFirstTask: () => void = () => {};

  try {
    const Ctor = await loadTrackerCtor();
    const createdTracker = new Ctor(
      { dbPath },
      {
        runDeleteMaintenanceTask: async (_path, task) => {
          tasks.push(task);
          if (tasks.length === 1) {
            await new Promise<void>((resolve) => {
              releaseFirstTask = resolve;
            });
          }
        },
      },
    );
    tracker = createdTracker;
    createdTracker.handleMediaChange('/tmp/delete-race-target.mkv', 'Delete Race Target');
    createdTracker.handleMediaChange('/tmp/delete-race-other.mkv', 'Delete Race Other');

    const privateApi = createdTracker as unknown as { db: DatabaseSync };
    const targetVideoId = (
      privateApi.db
        .prepare(`SELECT video_id AS videoId FROM imm_videos WHERE video_key LIKE '%target.mkv'`)
        .get() as { videoId: number } | null
    )?.videoId;
    assert.ok(targetVideoId);

    const firstDelete = createdTracker.deleteSession(999_001);
    await waitForCondition(() => tasks.length === 1);

    const queuedVideoDelete = createdTracker.deleteVideo(targetVideoId);
    createdTracker.handleMediaChange('/tmp/delete-race-target.mkv', 'Delete Race Target');
    releaseFirstTask();
    await Promise.all([firstDelete, queuedVideoDelete]);

    assert.deepEqual(
      tasks.map((task) => task.kind),
      ['session'],
    );
  } finally {
    releaseFirstTask();
    tracker?.destroy();
    cleanupDbPath(dbPath);
  }
});

test('deleteVideo ignores the currently active video and keeps new writes flushable', async () => {
  const dbPath = makeDbPath();
  let tracker: ImmersionTrackerService | null = null;

  try {
    const Ctor = await loadTrackerCtor();
    tracker = new Ctor({ dbPath });
    tracker.handleMediaChange('/tmp/active-video-delete-test.mkv', 'Active Video Delete Test');

    const privateApi = tracker as unknown as {
      sessionState: { sessionId: number; videoId: number } | null;
      flushTelemetry: (force?: boolean) => void;
      flushNow: () => void;
      queue: unknown[];
    };
    const sessionId = privateApi.sessionState?.sessionId;
    const videoId = privateApi.sessionState?.videoId;
    assert.ok(sessionId);
    assert.ok(videoId);

    tracker.recordSubtitleLine('before video delete', 0, 1);
    privateApi.flushTelemetry(true);
    privateApi.flushNow();

    await tracker.deleteVideo(videoId);

    tracker.recordSubtitleLine('after video delete', 1, 2);
    privateApi.flushTelemetry(true);
    privateApi.flushNow();

    const db = new Database(dbPath);
    const sessionCountRow = db
      .prepare('SELECT COUNT(*) AS total FROM imm_sessions WHERE session_id = ?')
      .get(sessionId) as { total: number };
    const videoCountRow = db
      .prepare('SELECT COUNT(*) AS total FROM imm_videos WHERE video_id = ?')
      .get(videoId) as { total: number };
    const subtitleLineCountRow = db
      .prepare('SELECT COUNT(*) AS total FROM imm_subtitle_lines WHERE session_id = ?')
      .get(sessionId) as { total: number };
    db.close();

    assert.equal(sessionCountRow.total, 1);
    assert.equal(videoCountRow.total, 1);
    assert.equal(subtitleLineCountRow.total, 2);
    assert.equal(privateApi.queue.length, 0);
  } finally {
    tracker?.destroy();
    cleanupDbPath(dbPath);
  }
});

/**
 * Attach the derived rows a real session would produce to every recorded line
 * of `animeId`: word/kanji entries and their occurrences, monthly rollups, and
 * cover art backed by a shared blob.
 */
function seedDerivedAnimeData(db: DatabaseSync, animeId: number): void {
  const lines = db
    .prepare(
      'SELECT line_id AS lineId, CREATED_DATE AS seenMs FROM imm_subtitle_lines WHERE anime_id = ?',
    )
    .all(animeId) as Array<{ lineId: number; seenMs: number }>;
  assert.ok(lines.length > 0, 'expected recorded subtitle lines to decorate');

  db.prepare(
    `INSERT INTO imm_words(id, headword, word, reading, part_of_speech, pos1, first_seen, last_seen, frequency)
     VALUES (9001, '天気', '天気', 'てんき', 'noun', '名詞', 0, 0, 0)`,
  ).run();
  db.prepare(
    `INSERT INTO imm_kanji(id, kanji, first_seen, last_seen, frequency) VALUES (9101, '気', 0, 0, 0)`,
  ).run();

  const insertWordOccurrence = db.prepare(
    'INSERT INTO imm_word_line_occurrences(line_id, word_id, occurrence_count, seen_ms) VALUES (?, 9001, 1, ?)',
  );
  const insertKanjiOccurrence = db.prepare(
    'INSERT INTO imm_kanji_line_occurrences(line_id, kanji_id, occurrence_count, seen_ms) VALUES (?, 9101, 1, ?)',
  );
  for (const line of lines) {
    insertWordOccurrence.run(line.lineId, line.seenMs);
    insertKanjiOccurrence.run(line.lineId, line.seenMs);
  }
  db.prepare(
    `UPDATE imm_words SET frequency = ?, first_seen = ?, last_seen = ? WHERE id = 9001`,
  ).run(lines.length, 0, 0);

  const videoIds = (
    db
      .prepare('SELECT video_id AS videoId FROM imm_videos WHERE anime_id = ?')
      .all(animeId) as Array<{ videoId: number }>
  ).map((row) => row.videoId);
  const insertMonthlyRollup = db.prepare(
    `INSERT INTO imm_monthly_rollups(rollup_month, video_id, total_sessions, CREATED_DATE, LAST_UPDATE_DATE)
     VALUES (202401, ?, 1, '0', '0')`,
  );
  const insertArt = db.prepare(
    `INSERT INTO imm_media_art(video_id, anilist_id, cover_url, cover_blob, cover_blob_hash, fetched_at_ms, CREATED_DATE, LAST_UPDATE_DATE)
     VALUES (?, 4242, 'https://example.test/cover.jpg', NULL, 'deadbeef', '0', '0', '0')`,
  );
  db.prepare(
    `INSERT INTO imm_cover_art_blobs(blob_hash, cover_blob, CREATED_DATE, LAST_UPDATE_DATE)
     VALUES ('deadbeef', X'FFD8FFD9', '0', '0')`,
  ).run();
  for (const videoId of videoIds) {
    insertMonthlyRollup.run(videoId);
    insertArt.run(videoId);
  }
}

test('deleteAnime removes every episode, session and library row for the title', async () => {
  const dbPath = makeDbPath();
  let tracker: ImmersionTrackerService | null = null;

  try {
    const Ctor = await loadTrackerCtor();

    for (const episode of ['S02E05', 'S02E06']) {
      tracker = new Ctor({ dbPath });
      tracker.handleMediaChange(`/tmp/Little Witch Academia ${episode}.mkv`, `Episode ${episode}`);
      await waitForPendingAnimeMetadata(tracker);
      tracker.recordSubtitleLine('今日は晴れです', 0, 1.2);
      tracker.recordCardsMined(1);
      tracker.destroy();
      tracker = null;
    }

    tracker = new Ctor({ dbPath });
    const privateApi = tracker as unknown as { db: DatabaseSync };
    const animeId = (
      privateApi.db.prepare('SELECT anime_id FROM imm_anime LIMIT 1').get() as {
        anime_id: number;
      } | null
    )?.anime_id;
    assert.ok(animeId);

    // The tokenizer does not run in this harness, so attach vocabulary, kanji,
    // rollups and cover art to the recorded lines by hand. Without them the
    // "everything is gone" assertions below would pass against empty tables.
    seedDerivedAnimeData(privateApi.db, animeId);

    const countOf = (sql: string): number =>
      (privateApi.db.prepare(sql).get() as { total: number }).total;
    for (const table of [
      'imm_words',
      'imm_kanji',
      'imm_word_line_occurrences',
      'imm_kanji_line_occurrences',
      'imm_daily_rollups',
      'imm_monthly_rollups',
      'imm_media_art',
      'imm_cover_art_blobs',
    ]) {
      assert.ok(
        countOf(`SELECT COUNT(*) AS total FROM ${table}`) > 0,
        `precondition: ${table} should hold rows before the delete`,
      );
    }

    const libraryBefore = await tracker.getAnimeLibrary();
    assert.equal(libraryBefore.length, 1);
    assert.equal(libraryBefore[0]?.episodeCount, 2);

    await tracker.deleteAnime(animeId);

    const libraryAfter = await tracker.getAnimeLibrary();
    assert.equal(libraryAfter.length, 0);

    for (const table of [
      'imm_anime',
      'imm_lifetime_anime',
      'imm_videos',
      'imm_sessions',
      'imm_subtitle_lines',
      'imm_daily_rollups',
      'imm_monthly_rollups',
      'imm_lifetime_media',
      'imm_words',
      'imm_kanji',
      'imm_word_line_occurrences',
      'imm_kanji_line_occurrences',
      'imm_media_art',
      'imm_cover_art_blobs',
    ]) {
      assert.equal(
        countOf(`SELECT COUNT(*) AS total FROM ${table}`),
        0,
        `${table} should be empty after deleting the only title`,
      );
    }
  } finally {
    tracker?.destroy();
    cleanupDbPath(dbPath);
  }
});

test('deleteAnime ignores the title of the currently active session', async () => {
  const dbPath = makeDbPath();
  let tracker: ImmersionTrackerService | null = null;

  try {
    const Ctor = await loadTrackerCtor();
    tracker = new Ctor({ dbPath });
    tracker.handleMediaChange('/tmp/Little Witch Academia S02E05.mkv', 'Episode 5');
    await waitForPendingAnimeMetadata(tracker);

    const privateApi = tracker as unknown as {
      db: DatabaseSync;
      sessionState: { sessionId: number; videoId: number } | null;
    };
    const videoId = privateApi.sessionState?.videoId;
    assert.ok(videoId);
    const animeId = (
      privateApi.db.prepare('SELECT anime_id FROM imm_videos WHERE video_id = ?').get(videoId) as {
        anime_id: number | null;
      } | null
    )?.anime_id;
    assert.ok(animeId);

    await tracker.deleteAnime(animeId);

    const animeCountRow = privateApi.db
      .prepare('SELECT COUNT(*) AS total FROM imm_anime WHERE anime_id = ?')
      .get(animeId) as { total: number };
    const videoCountRow = privateApi.db
      .prepare('SELECT COUNT(*) AS total FROM imm_videos WHERE video_id = ?')
      .get(videoId) as { total: number };

    assert.equal(animeCountRow.total, 1);
    assert.equal(videoCountRow.total, 1);
  } finally {
    tracker?.destroy();
    cleanupDbPath(dbPath);
  }
});

test('handleMediaChange links parsed anime metadata on the active video row', async () => {
  const dbPath = makeDbPath();
  let tracker: ImmersionTrackerService | null = null;

  try {
    const Ctor = await loadTrackerCtor();
    tracker = new Ctor({ dbPath });

    tracker.handleMediaChange('/tmp/Little Witch Academia S02E05.mkv', 'Episode 5');
    await waitForPendingAnimeMetadata(tracker);

    const privateApi = tracker as unknown as {
      db: DatabaseSync;
      sessionState: { videoId: number } | null;
    };
    const videoId = privateApi.sessionState?.videoId;
    assert.ok(videoId);

    const row = privateApi.db
      .prepare(
        `
          SELECT
            v.anime_id,
            v.parsed_basename,
            v.parsed_title,
            v.parsed_season,
            v.parsed_episode,
            v.parser_source,
            a.canonical_title AS anime_title,
            a.anilist_id
          FROM imm_videos v
          LEFT JOIN imm_anime a ON a.anime_id = v.anime_id
          WHERE v.video_id = ?
        `,
      )
      .get(videoId) as {
      anime_id: number | null;
      parsed_basename: string | null;
      parsed_title: string | null;
      parsed_season: number | null;
      parsed_episode: number | null;
      parser_source: string | null;
      anime_title: string | null;
      anilist_id: number | null;
    } | null;

    assert.ok(row);
    assert.ok(row?.anime_id);
    assert.equal(row?.parsed_basename, 'Little Witch Academia S02E05.mkv');
    assert.equal(row?.parsed_title, 'Little Witch Academia');
    assert.equal(row?.parsed_season, 2);
    assert.equal(row?.parsed_episode, 5);
    assert.ok(row?.parser_source === 'guessit' || row?.parser_source === 'fallback');
    assert.equal(row?.anime_title, 'Little Witch Academia Season 2');
    assert.equal(row?.anilist_id, null);
  } finally {
    tracker?.destroy();
    cleanupDbPath(dbPath);
  }
});

test('handleMediaChange reuses the same provisional anime row across matching files', async () => {
  const dbPath = makeDbPath();
  let tracker: ImmersionTrackerService | null = null;

  try {
    const Ctor = await loadTrackerCtor();
    tracker = new Ctor({ dbPath });

    tracker.handleMediaChange('/tmp/Little Witch Academia S02E05.mkv', 'Episode 5');
    await waitForPendingAnimeMetadata(tracker);

    tracker.handleMediaChange('/tmp/Little Witch Academia S02E06.mkv', 'Episode 6');
    await waitForPendingAnimeMetadata(tracker);

    const privateApi = tracker as unknown as {
      db: DatabaseSync;
    };
    const rows = privateApi.db
      .prepare(
        `
          SELECT
            v.source_path,
            v.anime_id,
            v.parsed_episode,
            a.canonical_title AS anime_title,
            a.anilist_id
          FROM imm_videos v
          LEFT JOIN imm_anime a ON a.anime_id = v.anime_id
          WHERE v.source_path IN (?, ?)
          ORDER BY v.source_path
        `,
      )
      .all(
        '/tmp/Little Witch Academia S02E05.mkv',
        '/tmp/Little Witch Academia S02E06.mkv',
      ) as Array<{
      source_path: string | null;
      anime_id: number | null;
      parsed_episode: number | null;
      anime_title: string | null;
      anilist_id: number | null;
    }>;

    assert.equal(rows.length, 2);
    assert.ok(rows[0]?.anime_id);
    assert.equal(rows[0]?.anime_id, rows[1]?.anime_id);
    assert.deepEqual(
      rows.map((row) => ({
        sourcePath: row.source_path,
        parsedEpisode: row.parsed_episode,
        animeTitle: row.anime_title,
        anilistId: row.anilist_id,
      })),
      [
        {
          sourcePath: '/tmp/Little Witch Academia S02E05.mkv',
          parsedEpisode: 5,
          animeTitle: 'Little Witch Academia Season 2',
          anilistId: null,
        },
        {
          sourcePath: '/tmp/Little Witch Academia S02E06.mkv',
          parsedEpisode: 6,
          animeTitle: 'Little Witch Academia Season 2',
          anilistId: null,
        },
      ],
    );
  } finally {
    tracker?.destroy();
    cleanupDbPath(dbPath);
  }
});

test('local parsing reuses a unique compatible manual assignment from the same directory', async () => {
  const dbPath = makeDbPath();
  let tracker: ImmersionTrackerService | null = null;

  try {
    const Ctor = await loadTrackerCtor();
    tracker = new Ctor({ dbPath });
    const anchorPath = '/tmp/grouped/Incorrect Name S01E01.mkv';
    tracker.handleMediaChange(anchorPath, 'Episode 1');
    await waitForPendingAnimeMetadata(tracker);

    const privateApi = tracker as unknown as {
      db: DatabaseSync;
      sessionState: { videoId: number } | null;
    };
    const anchorVideoId = privateApi.sessionState?.videoId;
    assert.ok(anchorVideoId);
    tracker.handleMediaChange(null, null);
    const timestamp = toDbTimestamp(trackerNowMs());
    const target = privateApi.db
      .prepare(
        `
          INSERT INTO imm_anime (
            normalized_title_key,
            canonical_title,
            CREATED_DATE,
            LAST_UPDATE_DATE
          ) VALUES ('correct show season 1', 'Correct Show Season 1', ?, ?)
          RETURNING anime_id AS animeId
        `,
      )
      .get(timestamp, timestamp) as { animeId: number };
    await tracker.moveVideoToAnime(anchorVideoId, target.animeId);

    tracker.handleMediaChange(anchorPath, 'Episode 1');
    await waitForPendingAnimeMetadata(tracker);
    tracker.handleMediaChange('/tmp/grouped/Another Wrong Name S01E02.mkv', 'Episode 2');
    await waitForPendingAnimeMetadata(tracker);
    tracker.handleMediaChange('/tmp/grouped/Another Wrong Name S02E01.mkv', 'Episode 1');
    await waitForPendingAnimeMetadata(tracker);

    const rows = privateApi.db
      .prepare(
        `
          SELECT source_path AS sourcePath, anime_id AS animeId, anime_assignment_locked AS locked
          FROM imm_videos
          WHERE source_path LIKE '/tmp/grouped/%'
          ORDER BY source_path
        `,
      )
      .all() as Array<{ sourcePath: string; animeId: number; locked: number }>;
    const assignments = new Map(rows.map((row) => [row.sourcePath, row]));
    assert.deepEqual(assignments.get(anchorPath), {
      sourcePath: anchorPath,
      animeId: target.animeId,
      locked: 1,
    });
    assert.deepEqual(assignments.get('/tmp/grouped/Another Wrong Name S01E02.mkv'), {
      sourcePath: '/tmp/grouped/Another Wrong Name S01E02.mkv',
      animeId: target.animeId,
      locked: 0,
    });
    assert.notEqual(
      assignments.get('/tmp/grouped/Another Wrong Name S02E01.mkv')?.animeId,
      target.animeId,
    );
  } finally {
    tracker?.destroy();
    cleanupDbPath(dbPath);
  }
});

test('handleMediaChange splits matching parsed titles across distinct seasons', async () => {
  const dbPath = makeDbPath();
  let tracker: ImmersionTrackerService | null = null;

  try {
    const Ctor = await loadTrackerCtor();
    tracker = new Ctor({ dbPath });

    tracker.handleMediaChange('/tmp/KonoSuba/Season 1/KonoSuba S01E05.mkv', 'Episode 5');
    await waitForPendingAnimeMetadata(tracker);

    tracker.handleMediaChange('/tmp/KonoSuba/Season 2/KonoSuba S02E05.mkv', 'Episode 5');
    await waitForPendingAnimeMetadata(tracker);

    const privateApi = tracker as unknown as {
      db: DatabaseSync;
    };
    const rows = privateApi.db
      .prepare(
        `
          SELECT
            v.source_path,
            v.anime_id,
            v.parsed_season,
            a.canonical_title AS anime_title,
            a.normalized_title_key
          FROM imm_videos v
          LEFT JOIN imm_anime a ON a.anime_id = v.anime_id
          WHERE v.source_path IN (?, ?)
          ORDER BY v.source_path
        `,
      )
      .all(
        '/tmp/KonoSuba/Season 1/KonoSuba S01E05.mkv',
        '/tmp/KonoSuba/Season 2/KonoSuba S02E05.mkv',
      ) as Array<{
      source_path: string | null;
      anime_id: number | null;
      parsed_season: number | null;
      anime_title: string | null;
      normalized_title_key: string | null;
    }>;

    assert.equal(rows.length, 2);
    assert.ok(rows[0]?.anime_id);
    assert.ok(rows[1]?.anime_id);
    assert.notEqual(rows[0]?.anime_id, rows[1]?.anime_id);
    assert.deepEqual(
      rows.map((row) => ({
        sourcePath: row.source_path,
        parsedSeason: row.parsed_season,
        animeTitle: row.anime_title,
        normalizedTitleKey: row.normalized_title_key,
      })),
      [
        {
          sourcePath: '/tmp/KonoSuba/Season 1/KonoSuba S01E05.mkv',
          parsedSeason: 1,
          animeTitle: 'KonoSuba Season 1',
          normalizedTitleKey: 'konosuba season 1',
        },
        {
          sourcePath: '/tmp/KonoSuba/Season 2/KonoSuba S02E05.mkv',
          parsedSeason: 2,
          animeTitle: 'KonoSuba Season 2',
          normalizedTitleKey: 'konosuba season 2',
        },
      ],
    );
  } finally {
    tracker?.destroy();
    cleanupDbPath(dbPath);
  }
});

test('startup redistributes legacy combined anime rows across parsed seasons', async () => {
  const dbPath = makeDbPath();
  let tracker: ImmersionTrackerService | null = null;

  try {
    const Ctor = await loadTrackerCtor();
    tracker = new Ctor({ dbPath });
    const privateApi = tracker as unknown as { db: DatabaseSync };

    privateApi.db.exec(`
      INSERT INTO imm_anime (
        anime_id,
        normalized_title_key,
        canonical_title,
        anilist_id,
        title_romaji,
        CREATED_DATE,
        LAST_UPDATE_DATE
      ) VALUES (
        1,
        'frieren',
        'Frieren',
        154587,
        'Sousou no Frieren',
        1000,
        1000
      );

      INSERT INTO imm_videos (
        video_id,
        video_key,
        canonical_title,
        anime_id,
        source_type,
        source_path,
        parsed_basename,
        parsed_title,
        parsed_season,
        parsed_episode,
        parser_source,
        parser_confidence,
        watched,
        duration_ms,
        CREATED_DATE,
        LAST_UPDATE_DATE
      ) VALUES
        (
          1,
          'local:/tmp/Frieren S01E01.mkv',
          'Frieren S01E01',
          1,
          1,
          '/tmp/Frieren S01E01.mkv',
          'Frieren S01E01.mkv',
          'Frieren',
          1,
          1,
          'fallback',
          0.9,
          1,
          0,
          1000,
          1000
        ),
        (
          2,
          'local:/tmp/Frieren S02E01.mkv',
          'Frieren S02E01',
          1,
          1,
          '/tmp/Frieren S02E01.mkv',
          'Frieren S02E01.mkv',
          'Frieren',
          2,
          1,
          'fallback',
          0.9,
          1,
          0,
          1000,
          1000
        );

      INSERT INTO imm_sessions (
        session_id,
        session_uuid,
        video_id,
        started_at_ms,
        ended_at_ms,
        status,
        CREATED_DATE,
        LAST_UPDATE_DATE
      ) VALUES
        (1, 'season-repair-session-1', 1, 1000, 2000, 2, 1000, 2000),
        (2, 'season-repair-session-2', 2, 3000, 4000, 2, 3000, 4000);

      INSERT INTO imm_session_telemetry (
        session_id,
        sample_ms,
        total_watched_ms,
        active_watched_ms,
        lines_seen,
        tokens_seen,
        cards_mined,
        lookup_count,
        lookup_hits,
        pause_count,
        pause_ms,
        seek_forward_count,
        seek_backward_count,
        media_buffer_events
      ) VALUES
        (1, 2000, 1000, 1000, 1, 10, 1, 0, 0, 0, 0, 0, 0, 0),
        (2, 4000, 2000, 2000, 2, 20, 2, 0, 0, 0, 0, 0, 0, 0);
    `);

    tracker.destroy();
    tracker = new Ctor({ dbPath });
    const repairedApi = tracker as unknown as { db: DatabaseSync };

    const rows = repairedApi.db
      .prepare(
        `
          SELECT
            a.canonical_title AS canonicalTitle,
            a.normalized_title_key AS normalizedTitleKey,
            a.anilist_id AS anilistId,
            COUNT(v.video_id) AS videoCount,
            COALESCE(lm.total_active_ms, 0) AS totalActiveMs
          FROM imm_anime a
          LEFT JOIN imm_videos v ON v.anime_id = a.anime_id
          LEFT JOIN imm_lifetime_anime lm ON lm.anime_id = a.anime_id
          GROUP BY a.anime_id
          ORDER BY a.canonical_title ASC
        `,
      )
      .all() as Array<{
      canonicalTitle: string;
      normalizedTitleKey: string;
      anilistId: number | null;
      videoCount: number;
      totalActiveMs: number;
    }>;

    assert.deepEqual(rows, [
      {
        canonicalTitle: 'Frieren Season 1',
        normalizedTitleKey: 'frieren season 1',
        anilistId: 154587,
        videoCount: 1,
        totalActiveMs: 1000,
      },
      {
        canonicalTitle: 'Frieren Season 2',
        normalizedTitleKey: 'frieren season 2',
        anilistId: null,
        videoCount: 1,
        totalActiveMs: 2000,
      },
    ]);
  } finally {
    tracker?.destroy();
    cleanupDbPath(dbPath);
  }
});

test('startup skips single-season anime rows during legacy season repair', async () => {
  const dbPath = makeDbPath();
  let tracker: ImmersionTrackerService | null = null;

  try {
    const Ctor = await loadTrackerCtor();
    tracker = new Ctor({ dbPath });
    const privateApi = tracker as unknown as { db: DatabaseSync };

    privateApi.db.exec(`
      INSERT INTO imm_anime (
        anime_id,
        normalized_title_key,
        canonical_title,
        anilist_id,
        title_romaji,
        CREATED_DATE,
        LAST_UPDATE_DATE
      ) VALUES (
        1,
        'frieren',
        'Frieren',
        154587,
        'Sousou no Frieren',
        1000,
        1000
      );

      INSERT INTO imm_videos (
        video_id,
        video_key,
        canonical_title,
        anime_id,
        source_type,
        source_path,
        parsed_basename,
        parsed_title,
        parsed_season,
        parsed_episode,
        parser_source,
        parser_confidence,
        watched,
        duration_ms,
        CREATED_DATE,
        LAST_UPDATE_DATE
      ) VALUES (
        1,
        'local:/tmp/Frieren S01E01.mkv',
        'Frieren S01E01',
        1,
        1,
        '/tmp/Frieren S01E01.mkv',
        'Frieren S01E01.mkv',
        'Frieren',
        1,
        1,
        'fallback',
        0.9,
        1,
        0,
        1000,
        1000
      );
    `);

    tracker.destroy();
    tracker = new Ctor({ dbPath });
    const repairedApi = tracker as unknown as { db: DatabaseSync };

    const rows = repairedApi.db
      .prepare(
        `
          SELECT
            a.canonical_title AS canonicalTitle,
            a.normalized_title_key AS normalizedTitleKey,
            a.anilist_id AS anilistId,
            COUNT(v.video_id) AS videoCount
          FROM imm_anime a
          LEFT JOIN imm_videos v ON v.anime_id = a.anime_id
          GROUP BY a.anime_id
          ORDER BY a.anime_id ASC
        `,
      )
      .all() as Array<{
      canonicalTitle: string;
      normalizedTitleKey: string;
      anilistId: number | null;
      videoCount: number;
    }>;

    assert.deepEqual(rows, [
      {
        canonicalTitle: 'Frieren',
        normalizedTitleKey: 'frieren',
        anilistId: 154587,
        videoCount: 1,
      },
    ]);
  } finally {
    tracker?.destroy();
    cleanupDbPath(dbPath);
  }
});

test('Jellyfin playback metadata links stream videos to existing series title', async () => {
  const dbPath = makeDbPath();
  let tracker: ImmersionTrackerService | null = null;

  try {
    const Ctor = await loadTrackerCtor();
    tracker = new Ctor({ dbPath });

    tracker.handleMediaChange('/tmp/The Beginning After the End S02E01.mkv', 'Episode 1');
    await waitForPendingAnimeMetadata(tracker);
    tracker.destroy();
    tracker = null;

    tracker = new Ctor({ dbPath });
    tracker.recordJellyfinPlaybackMetadata({
      mediaPath:
        'http://jellyfin.local/Videos/item-2/stream?static=true&api_key=token&MediaSourceId=ms-1',
      displayTitle: 'The Beginning After the End S02E02 The Princess Begins Adventuring',
      itemTitle: 'The Princess Begins Adventuring',
      seriesTitle: 'The Beginning After the End',
      seasonNumber: 2,
      episodeNumber: 2,
      itemId: 'item-2',
    });
    tracker.handleMediaChange(
      'http://jellyfin.local/Videos/item-2/stream?static=true&api_key=token&MediaSourceId=ms-1',
      'The Beginning After the End S02E02 The Princess Begins Adventuring',
    );
    tracker.handleMediaChange(null, null);
    tracker.recordJellyfinPlaybackMetadata({
      mediaPath:
        'http://jellyfin.local/Videos/item-2/stream?static=true&api_key=token&MediaSourceId=ms-1&StartTimeTicks=12000000',
      displayTitle: 'The Beginning After the End S02E02 The Princess Begins Adventuring',
      itemTitle: 'The Princess Begins Adventuring',
      seriesTitle: 'The Beginning After the End',
      seasonNumber: 2,
      episodeNumber: 2,
      itemId: 'item-2',
    });
    tracker.handleMediaChange(
      'http://jellyfin.local/Videos/item-2/stream?static=true&api_key=token&MediaSourceId=ms-1&StartTimeTicks=12000000',
      'The Beginning After the End S02E02 The Princess Begins Adventuring',
    );
    tracker.handleMediaChange(null, null);
    tracker.recordJellyfinPlaybackMetadata({
      mediaPath:
        'http://jellyfin.local/Videos/item-3/stream?static=true&api_key=token&MediaSourceId=ms-2',
      displayTitle: 'The Beginning After the End S02E03 Dragon Has Left the Building',
      itemTitle: 'Dragon Has Left the Building',
      seriesTitle: 'The Beginning After the End',
      seasonNumber: 2,
      episodeNumber: 3,
      itemId: 'item-3',
    });
    tracker.handleMediaChange(
      'http://jellyfin.local/Videos/item-3/stream?static=true&api_key=token&MediaSourceId=ms-2&AudioStreamIndex=3&SubtitleStreamIndex=4',
      'The Beginning After the End S02E03 Dragon Has Left the Building',
    );
    await waitForPendingAnimeMetadata(tracker);

    const privateApi = tracker as unknown as { db: DatabaseSync };
    const videoRows = privateApi.db
      .prepare(
        `
          SELECT source_url, canonical_title AS video_title
          FROM imm_videos
          ORDER BY video_id
        `,
      )
      .all() as Array<{ source_url: string | null; video_title: string }>;
    assert.equal(videoRows.length, 3);
    assert.equal(
      videoRows.some(
        (row) => row.source_url?.includes('api_key=') || row.video_title.includes('api_key='),
      ),
      false,
    );

    const rows = privateApi.db
      .prepare(
        `
          SELECT
            v.source_url,
            v.canonical_title AS video_title,
            v.parsed_title,
            v.parsed_season,
            v.parsed_episode,
            v.parser_source,
            a.canonical_title AS anime_title
          FROM imm_videos v
          JOIN imm_anime a ON a.anime_id = v.anime_id
          ORDER BY v.video_id
        `,
      )
      .all() as Array<{
      source_url: string | null;
      video_title: string;
      parsed_title: string | null;
      parsed_season: number | null;
      parsed_episode: number | null;
      parser_source: string | null;
      anime_title: string;
    }>;

    assert.equal(rows.length, 3);
    assert.equal(new Set(rows.map((row) => row.anime_title)).size, 1);
    const jellyfinRow = rows.find(
      (row) => row.source_url === 'jellyfin://jellyfin.local/item/item-2',
    );
    assert.ok(jellyfinRow);
    assert.equal(
      jellyfinRow.video_title,
      'The Beginning After the End S02E02 The Princess Begins Adventuring',
    );
    assert.equal(jellyfinRow.parsed_title, 'The Beginning After the End');
    assert.equal(jellyfinRow.parsed_season, 2);
    assert.equal(jellyfinRow.parsed_episode, 2);
    assert.equal(jellyfinRow.parser_source, 'jellyfin');
    assert.equal(jellyfinRow.anime_title, 'The Beginning After the End Season 2');
    const streamVariantRow = rows.find(
      (row) => row.source_url === 'jellyfin://jellyfin.local/item/item-3',
    );
    assert.ok(streamVariantRow);
    assert.equal(
      streamVariantRow.video_title,
      'The Beginning After the End S02E03 Dragon Has Left the Building',
    );
    assert.equal(streamVariantRow.source_url?.includes('api_key='), false);
    assert.equal(streamVariantRow.video_title.includes('api_key='), false);
    assert.equal(streamVariantRow.video_title.includes('stream?'), false);
    assert.equal(streamVariantRow.parsed_title, 'The Beginning After the End');
    assert.equal(streamVariantRow.parsed_season, 2);
    assert.equal(streamVariantRow.parsed_episode, 3);
    assert.equal(streamVariantRow.parser_source, 'jellyfin');
    assert.equal(streamVariantRow.anime_title, 'The Beginning After the End Season 2');
  } finally {
    tracker?.destroy();
    cleanupDbPath(dbPath);
  }
});

test('Jellyfin metadata refresh preserves a manual episode assignment', async () => {
  const dbPath = makeDbPath();
  let tracker: ImmersionTrackerService | null = null;

  try {
    const Ctor = await loadTrackerCtor();
    tracker = new Ctor({ dbPath });
    const metadata = {
      mediaPath: 'http://jellyfin.local/Videos/item-locked/stream?api_key=token',
      displayTitle: 'Parsed Show S01E01',
      itemTitle: 'Episode 1',
      seriesTitle: 'Parsed Show',
      seasonNumber: 1,
      episodeNumber: 1,
      itemId: 'item-locked',
    };
    tracker.recordJellyfinPlaybackMetadata(metadata);

    const privateApi = tracker as unknown as { db: DatabaseSync };
    const video = privateApi.db.prepare('SELECT video_id AS videoId FROM imm_videos').get() as {
      videoId: number;
    };
    const timestamp = toDbTimestamp(trackerNowMs());
    const target = privateApi.db
      .prepare(
        `
          INSERT INTO imm_anime (
            normalized_title_key,
            canonical_title,
            CREATED_DATE,
            LAST_UPDATE_DATE
          ) VALUES ('correct show', 'Correct Show', ?, ?)
          RETURNING anime_id AS animeId
        `,
      )
      .get(timestamp, timestamp) as { animeId: number };

    await tracker.moveVideoToAnime(video.videoId, target.animeId);
    tracker.recordJellyfinPlaybackMetadata(metadata);

    const assignment = privateApi.db
      .prepare(
        `
          SELECT anime_id AS animeId, anime_assignment_locked AS locked
          FROM imm_videos
          WHERE video_id = ?
        `,
      )
      .get(video.videoId) as { animeId: number; locked: number };
    assert.equal(assignment.animeId, target.animeId);
    assert.equal(assignment.locked, 1);
    const animeCount = privateApi.db.prepare('SELECT COUNT(*) AS count FROM imm_anime').get() as {
      count: number;
    };
    assert.equal(animeCount.count, 1);
  } finally {
    tracker?.destroy();
    cleanupDbPath(dbPath);
  }
});

test('mpv media-title updates do not overwrite a Jellyfin video title', async () => {
  const dbPath = makeDbPath();
  let tracker: ImmersionTrackerService | null = null;

  try {
    const Ctor = await loadTrackerCtor();
    tracker = new Ctor({ dbPath });
    const streamUrl = 'http://jellyfin.local/Videos/item-3/stream?static=true&api_key=token';
    tracker.recordJellyfinPlaybackMetadata({
      mediaPath: streamUrl,
      displayTitle: 'Show S01E03 Third',
      itemTitle: 'Third',
      seriesTitle: 'Show',
      seasonNumber: 1,
      episodeNumber: 3,
      itemId: 'item-3',
    });
    tracker.handleMediaChange(streamUrl, 'Show S01E03 Third');
    // mpv restores the previous episode's title as it leaves this playlist entry.
    tracker.handleMediaTitleUpdate('Show S01E02 Second');
    tracker.handleMediaChange(streamUrl, 'Show S01E02 Second');

    const row = (tracker as unknown as { db: DatabaseSync }).db
      .prepare('SELECT canonical_title AS title FROM imm_videos')
      .get() as { title: string };
    assert.equal(row.title, 'Show S01E03 Third');
  } finally {
    tracker?.destroy();
    cleanupDbPath(dbPath);
  }
});

test('a URL stream links its anime once mpv reports the media title', async () => {
  const dbPath = makeDbPath();
  let tracker: ImmersionTrackerService | null = null;

  try {
    const Ctor = await loadTrackerCtor();
    tracker = new Ctor({ dbPath });
    // yt-dlp streams change path before media-title resolves.
    tracker.handleMediaChange('https://example.test/watch/pok-mon-dnb3ea', null);
    await waitForPendingAnimeMetadata(tracker);
    tracker.handleMediaTitleUpdate('Pocket Monsters - Episode 6 - Clefairy and the Moon Stone');
    await waitForPendingAnimeMetadata(tracker);

    const row = (tracker as unknown as { db: DatabaseSync }).db
      .prepare(
        `
          SELECT v.anime_id AS animeId, v.parsed_episode AS episode, a.canonical_title AS anime
          FROM imm_videos v
          LEFT JOIN imm_anime a ON a.anime_id = v.anime_id
        `,
      )
      .get() as { animeId: number | null; episode: number | null; anime: string | null };
    assert.ok(row.animeId);
    assert.equal(row.anime, 'Pocket Monsters');
    assert.equal(row.episode, 6);
  } finally {
    tracker?.destroy();
    cleanupDbPath(dbPath);
  }
});

test('a URL stream that ends before its late link still reaches the anime library', async () => {
  const dbPath = makeDbPath();
  let tracker: ImmersionTrackerService | null = null;

  try {
    const Ctor = await loadTrackerCtor();
    tracker = new Ctor({ dbPath });
    const privateApi = tracker as unknown as {
      db: DatabaseSync;
      sessionState: { videoId: number } | null;
      pendingAnimeMetadataUpdates: Map<number, Promise<void>>;
    };
    // A one-episode anime the late link will complete.
    const animeId = getOrCreateAnimeRecord(privateApi.db, {
      parsedTitle: 'Pocket Monsters',
      canonicalTitle: 'Pocket Monsters',
      seasonScope: null,
      anilistId: null,
      titleRomaji: null,
      titleEnglish: null,
      titleNative: null,
      metadataJson: null,
    });
    privateApi.db
      .prepare('UPDATE imm_anime SET episodes_total = 1 WHERE anime_id = ?')
      .run(animeId);
    tracker.handleMediaChange('https://example.test/watch/pok-mon-dnb3ea', null);
    await waitForPendingAnimeMetadata(tracker);
    tracker.handleMediaTitleUpdate('Pocket Monsters - Episode 6 - Clefairy and the Moon Stone');
    privateApi.db
      .prepare('UPDATE imm_videos SET watched = 1 WHERE video_id = ?')
      .run(privateApi.sessionState?.videoId);
    // The session finalizes while the title parse is still running.
    tracker.handleMediaChange(null, null);
    await Promise.all(privateApi.pendingAnimeMetadataUpdates.values());

    const row = privateApi.db
      .prepare(
        `
          SELECT v.anime_id AS animeId, la.total_sessions AS totalSessions,
            g.anime_completed AS animeCompleted
          FROM imm_videos v
          LEFT JOIN imm_lifetime_anime la ON la.anime_id = v.anime_id
          CROSS JOIN imm_lifetime_global g
        `,
      )
      .get() as { animeId: number | null; totalSessions: number | null; animeCompleted: number };
    assert.equal(row.animeId, animeId);
    assert.equal(row.totalSessions, 1);
    assert.equal(row.animeCompleted, 1);
  } finally {
    tracker?.destroy();
    cleanupDbPath(dbPath);
  }
});

test('a stale mpv title on the first media change keeps the Jellyfin video title', async () => {
  const dbPath = makeDbPath();
  let tracker: ImmersionTrackerService | null = null;

  try {
    const Ctor = await loadTrackerCtor();
    tracker = new Ctor({ dbPath });
    const streamUrl = 'http://jellyfin.local/Videos/item-3/stream?static=true&api_key=token';
    tracker.recordJellyfinPlaybackMetadata({
      mediaPath: streamUrl,
      displayTitle: 'Show S01E03 Third',
      itemTitle: 'Third',
      seriesTitle: 'Show',
      seasonNumber: 1,
      episodeNumber: 3,
      itemId: 'item-3',
    });
    // mpv switched to this entry but media-title still names the previous episode.
    tracker.handleMediaChange(streamUrl, 'Show S01E02 Second');

    const row = (tracker as unknown as { db: DatabaseSync }).db
      .prepare('SELECT canonical_title AS title FROM imm_videos')
      .get() as { title: string };
    assert.equal(row.title, 'Show S01E03 Third');
  } finally {
    tracker?.destroy();
    cleanupDbPath(dbPath);
  }
});

test('Jellyfin metadata arriving during title parsing wins over the guessed episode', async () => {
  const dbPath = makeDbPath();
  const Tracker = await loadTrackerCtor();
  const tracker = new Tracker({ dbPath });
  const db = new Database(dbPath);
  try {
    tracker.handleMediaChange('jellyfin://jellyfin.test/item/123', 'Wrong Series S01E09');
    tracker.recordJellyfinPlaybackMetadata({
      mediaPath: 'https://jellyfin.test/Videos/123/stream',
      itemId: '123',
      displayTitle: 'Real Series S03E04',
      itemTitle: 'The Episode',
      seriesTitle: 'Real Series',
      seasonNumber: 3,
      episodeNumber: 4,
    });
    await waitForPendingAnimeMetadata(tracker);
    assert.deepEqual(
      db.prepare('SELECT parsed_title,parsed_episode,parser_source FROM imm_videos').all(),
      [{ parsed_title: 'Real Series', parsed_episode: 4, parser_source: 'jellyfin' }],
    );
  } finally {
    tracker.destroy();
    db.close();
    cleanupDbPath(dbPath);
  }
});

test('startup repairs existing Jellyfin stream video links to metadata rows', async () => {
  const dbPath = makeDbPath();
  let tracker: ImmersionTrackerService | null = null;

  try {
    const Ctor = await loadTrackerCtor();
    tracker = new Ctor({ dbPath });
    const streamUrl =
      'http://jellyfin.local/Videos/item-9/stream?static=true&api_key=secret-token&MediaSourceId=ms-1&AudioStreamIndex=3&SubtitleStreamIndex=4';
    tracker.handleMediaChange(
      streamUrl,
      'stream?static=true&api_key=secret-token&MediaSourceId=ms-1&AudioStreamIndex=3&SubtitleStreamIndex=4',
    );
    tracker.handleMediaChange(null, null);
    const titledStreamUrl =
      'http://jellyfin.local/Videos/item-10/stream?static=true&api_key=secret-token&MediaSourceId=ms-2';
    tracker.handleMediaChange(titledStreamUrl, 'KonoSuba S01E06 Decision! Class Rep');
    tracker.handleMediaTitleUpdate('stream?static=true&api_key=secret-token');
    tracker.handleMediaChange(null, null);
    // Safety must hold before metadata registration or a startup repair can run.
    const liveDb = (tracker as unknown as { db: DatabaseSync }).db;
    const persistedRows = liveDb.prepare('SELECT * FROM imm_videos').all();
    assert.equal(JSON.stringify(persistedRows).includes('secret-token'), false);
    assert.equal(JSON.stringify(persistedRows).includes('/stream'), false);
    // Recreate the old on-disk representation to retain coverage of startup repair.
    liveDb
      .prepare(
        'UPDATE imm_videos SET video_key = ?, source_url = ?, canonical_title = ? WHERE source_url = ?',
      )
      .run(
        `remote:${streamUrl}`,
        streamUrl,
        'stream?static=true&api_key=secret-token',
        'jellyfin://jellyfin.local/item/item-9',
      );
    liveDb
      .prepare('UPDATE imm_videos SET video_key = ?, source_url = ? WHERE source_url = ?')
      .run(`remote:${titledStreamUrl}`, titledStreamUrl, 'jellyfin://jellyfin.local/item/item-10');
    tracker.recordJellyfinPlaybackMetadata({
      mediaPath: 'http://jellyfin.local/Videos/item-9/stream?static=true&api_key=secret-token',
      displayTitle: 'Frieren S01E09 Aura the Guillotine',
      itemTitle: 'Aura the Guillotine',
      seriesTitle: 'Frieren',
      seasonNumber: 1,
      episodeNumber: 9,
      itemId: 'item-9',
    });
    tracker.destroy();
    tracker = null;

    tracker = new Ctor({ dbPath });

    const privateApi = tracker as unknown as { db: DatabaseSync };
    const videoRows = privateApi.db
      .prepare(
        `
          SELECT
            video_id,
            video_key,
            source_url,
            canonical_title,
            parser_source,
            parsed_basename,
            parsed_title,
            parse_metadata_json
          FROM imm_videos
          ORDER BY video_id
        `,
      )
      .all() as Array<{
      video_id: number;
      video_key: string;
      source_url: string | null;
      canonical_title: string;
      parser_source: string | null;
      parsed_basename: string | null;
      parsed_title: string | null;
      parse_metadata_json: string | null;
    }>;
    assert.equal(videoRows.length, 3);
    const frierenRows = videoRows.filter(
      (row) => row.source_url === 'jellyfin://jellyfin.local/item/item-9',
    );
    assert.equal(frierenRows.length, 2);
    for (const row of frierenRows) {
      assert.equal(row.source_url, 'jellyfin://jellyfin.local/item/item-9');
      assert.equal(row.canonical_title, 'Frieren S01E09 Aura the Guillotine');
      assert.equal(row.parser_source, 'jellyfin');
      assert.equal(row.video_key.includes('api_key='), false);
      assert.equal(row.source_url?.includes('api_key='), false);
      assert.equal(row.canonical_title.includes('api_key='), false);
    }
    const titledRow = videoRows.find(
      (row) => row.source_url === 'jellyfin://jellyfin.local/item/item-10',
    );
    assert.ok(titledRow);
    assert.equal(titledRow.canonical_title, 'KonoSuba S01E06 Decision! Class Rep');
    assert.equal(titledRow.video_key.includes('api_key='), false);
    assert.equal(titledRow.source_url?.includes('api_key='), false);
    assert.equal(JSON.stringify(videoRows).includes('api_key='), false);
    assert.equal(JSON.stringify(videoRows).includes('secret-token'), false);

    const animeRows = privateApi.db
      .prepare(
        `
          SELECT canonical_title, normalized_title_key
          FROM imm_anime
          ORDER BY anime_id
        `,
      )
      .all() as Array<{ canonical_title: string; normalized_title_key: string }>;
    assert.equal(JSON.stringify(animeRows).includes('api_key='), false);
    assert.equal(JSON.stringify(animeRows).includes('api key'), false);
    assert.equal(JSON.stringify(animeRows).includes('secret-token'), false);

    const sessionRows = privateApi.db
      .prepare(
        `
          SELECT v.source_url, v.canonical_title
          FROM imm_sessions s
          JOIN imm_videos v ON v.video_id = s.video_id
          ORDER BY s.session_id
        `,
      )
      .all() as Array<{ source_url: string | null; canonical_title: string }>;
    assert.deepEqual(
      sessionRows.map((row) => row.canonical_title),
      ['Frieren S01E09 Aura the Guillotine', 'KonoSuba S01E06 Decision! Class Rep'],
    );
    assert.equal(
      sessionRows.some((row) => row.source_url?.includes('api_key=')),
      false,
    );
  } finally {
    tracker?.destroy();
    cleanupDbPath(dbPath);
  }
});

test('startup clears leaked parser metadata on safely titled anime without changing assignments', async () => {
  const dbPath = makeDbPath();
  let tracker: ImmersionTrackerService | null = null;
  try {
    const Ctor = await loadTrackerCtor();
    tracker = new Ctor({ dbPath });
    tracker.recordJellyfinPlaybackMetadata({
      mediaPath: 'https://jellyfin.example/Videos/item/stream?api_key=test-secret',
      displayTitle: 'My Anime S01E01',
      itemTitle: 'Episode 1',
      seriesTitle: 'My Anime',
      seasonNumber: 1,
      episodeNumber: 1,
      itemId: 'item',
    });
    const db = (tracker as unknown as { db: DatabaseSync }).db;
    db.prepare('UPDATE imm_anime SET metadata_json = ?').run(
      JSON.stringify({
        filename: 'stream?api_key=test-secret',
        source: 'guessit',
      }),
    );
    const before = db.prepare('SELECT video_id, anime_id FROM imm_videos').all();
    tracker.destroy();
    tracker = new Ctor({ dbPath });
    const repairedDb = (tracker as unknown as { db: DatabaseSync }).db;
    assert.deepEqual(repairedDb.prepare('SELECT video_id, anime_id FROM imm_videos').all(), before);
    assert.deepEqual(
      repairedDb.prepare('SELECT canonical_title, metadata_json FROM imm_anime').all(),
      [{ canonical_title: 'My Anime Season 1', metadata_json: null }],
    );
  } finally {
    tracker?.destroy();
    cleanupDbPath(dbPath);
  }
});

test('Jellyfin metadata cleanup requires both an API key and a stream marker', async () => {
  const dbPath = makeDbPath();
  let tracker: ImmersionTrackerService | null = null;
  try {
    const Ctor = await loadTrackerCtor();
    tracker = new Ctor({ dbPath });
    const db = (tracker as unknown as { db: DatabaseSync }).db;
    const timestamp = toDbTimestamp(trackerNowMs());
    const cases = [
      { filename: 'stream?api_key=secret', leaked: true },
      { filename: '/STREAM?API_KEY=secret', leaked: true },
      { filename: '/Videos/item?api_key=secret', leaked: true },
      { filename: '/Videos/item?ApiKey=secret', leaked: true },
      { filename: 'MediaSourceId=item api key secret', leaked: true },
      { filename: 'An API Key Story', leaked: false },
      { filename: 'api_key=ordinary-metadata', leaked: false },
      { filename: 'stream?quality=high', leaked: false },
      { filename: '/Videos/item', leaked: false },
      { filename: 'MediaSourceId=item', leaked: false },
    ];
    for (const [index, entry] of cases.entries()) {
      db.prepare(
        `
        INSERT INTO imm_anime (
          normalized_title_key, canonical_title, metadata_json, CREATED_DATE, LAST_UPDATE_DATE
        ) VALUES (?, ?, ?, ?, ?)
      `,
      ).run(
        `show-${index}`,
        `Show ${index}`,
        JSON.stringify({ filename: entry.filename }),
        timestamp,
        timestamp,
      );
    }
    repairJellyfinStreamVideoLinks(db);
    assert.deepEqual(
      db.prepare('SELECT metadata_json FROM imm_anime ORDER BY anime_id').all(),
      cases.map(({ filename, leaked }) => ({
        metadata_json: leaked ? null : JSON.stringify({ filename }),
      })),
    );
  } finally {
    tracker?.destroy();
    cleanupDbPath(dbPath);
  }
});

test('Jellyfin link repair removes merged leaked anime rows and sanitizes orphan video titles', async () => {
  const dbPath = makeDbPath();
  let tracker: ImmersionTrackerService | null = null;

  try {
    const Ctor = await loadTrackerCtor();
    tracker = new Ctor({ dbPath });
    const privateApi = tracker as unknown as { db: DatabaseSync };
    const db = privateApi.db;
    const timestamp = toDbTimestamp(trackerNowMs());
    const leakedTitle =
      'http://jellyfin.local/Videos/item-20/stream?static=true&api_key=secret-token&MediaSourceId=ms-1';
    const orphanLeakedTitle =
      'http://jellyfin.local/Videos/item-21/stream?static=true&api_key=secret-token&MediaSourceId=ms-2&AudioStreamIndex=3';

    const existingAnime = db
      .prepare(
        `
          INSERT INTO imm_anime (
            normalized_title_key,
            canonical_title,
            CREATED_DATE,
            LAST_UPDATE_DATE
          )
          VALUES ('frieren', 'Frieren', ?, ?)
          RETURNING anime_id
        `,
      )
      .get(timestamp, timestamp) as { anime_id: number };
    const leakedAnime = db
      .prepare(
        `
          INSERT INTO imm_anime (
            normalized_title_key,
            canonical_title,
            CREATED_DATE,
            LAST_UPDATE_DATE
          )
          VALUES ('http jellyfin local videos item 20 stream static true api key secret token mediasourceid ms 1', ?, ?, ?)
          RETURNING anime_id
        `,
      )
      .get(leakedTitle, timestamp, timestamp) as { anime_id: number };

    db.prepare(
      `
        INSERT INTO imm_videos (
          video_key,
          anime_id,
          canonical_title,
          source_type,
          source_url,
          duration_ms,
          CREATED_DATE,
          LAST_UPDATE_DATE
        )
        VALUES (?, ?, 'Frieren', 2, ?, 0, ?, ?)
      `,
    ).run(`remote:${leakedTitle}`, leakedAnime.anime_id, leakedTitle, timestamp, timestamp);
    db.prepare(
      `
        INSERT INTO imm_videos (
          video_key,
          anime_id,
          canonical_title,
          source_type,
          source_url,
          duration_ms,
          CREATED_DATE,
          LAST_UPDATE_DATE
        )
        VALUES (?, NULL, ?, 2, ?, 0, ?, ?)
      `,
    ).run(
      `remote:${orphanLeakedTitle}`,
      orphanLeakedTitle,
      orphanLeakedTitle,
      timestamp,
      timestamp,
    );

    const summary = repairJellyfinStreamVideoLinks(db);

    assert.equal(summary.repaired, 3);
    const leakedAnimeRow = db
      .prepare('SELECT anime_id FROM imm_anime WHERE anime_id = ?')
      .get(leakedAnime.anime_id);
    assert.equal(leakedAnimeRow, undefined);
    const reparentedCount = db
      .prepare('SELECT COUNT(*) AS count FROM imm_videos WHERE anime_id = ?')
      .get(existingAnime.anime_id) as { count: number };
    assert.equal(reparentedCount.count, 1);
    const orphanVideo = db
      .prepare(
        `
          SELECT canonical_title
          FROM imm_videos
          WHERE source_url = 'jellyfin://jellyfin.local/item/item-21'
        `,
      )
      .get() as { canonical_title: string };
    assert.equal(orphanVideo.canonical_title, 'Jellyfin Video');
  } finally {
    tracker?.destroy();
    cleanupDbPath(dbPath);
  }
});

test('Jellyfin link repair clears stale subtitle assignments when the repaired video is unassigned', async () => {
  const dbPath = makeDbPath();
  let tracker: ImmersionTrackerService | null = null;

  try {
    const Ctor = await loadTrackerCtor();
    tracker = new Ctor({ dbPath });
    const db = (tracker as unknown as { db: DatabaseSync }).db;
    const timestamp = toDbTimestamp(trackerNowMs());
    const legacyUrl =
      'http://jellyfin.local/Videos/item-null/stream?static=true&api_key=secret-token';
    const stableUrl = 'jellyfin://jellyfin.local/item/item-null';
    db.prepare(
      `INSERT INTO imm_anime (anime_id, normalized_title_key, canonical_title, CREATED_DATE, LAST_UPDATE_DATE)
       VALUES (1, 'stale show', 'Stale Show', ?, ?)`,
    ).run(timestamp, timestamp);
    db.prepare(
      `INSERT INTO imm_videos (
         video_id, video_key, anime_id, canonical_title, source_type, source_url,
         duration_ms, CREATED_DATE, LAST_UPDATE_DATE
       ) VALUES
         (1, ?, 1, 'Legacy Stream', 2, ?, 0, ?, ?),
         (2, ?, NULL, 'Canonical Stream', 2, ?, 0, ?, ?)`,
    ).run(
      `remote:${legacyUrl}`,
      legacyUrl,
      timestamp,
      timestamp,
      `remote:${stableUrl}`,
      stableUrl,
      timestamp,
      timestamp,
    );
    db.prepare(
      `INSERT INTO imm_sessions (
         session_id, session_uuid, video_id, started_at_ms, status, CREATED_DATE, LAST_UPDATE_DATE
       ) VALUES (1, 'jellyfin-null-assignment', 1, ?, 2, ?, ?)`,
    ).run(timestamp, timestamp, timestamp);
    db.prepare(
      `INSERT INTO imm_subtitle_lines (
         session_id, video_id, anime_id, line_index, text, CREATED_DATE, LAST_UPDATE_DATE
       ) VALUES (1, 1, 1, 1, 'stale line', ?, ?)`,
    ).run(timestamp, timestamp);

    repairJellyfinStreamVideoLinks(db);

    const video = db.prepare('SELECT anime_id FROM imm_videos WHERE video_id = 1').get() as {
      anime_id: number | null;
    };
    const line = db.prepare('SELECT anime_id FROM imm_subtitle_lines WHERE video_id = 1').get() as {
      anime_id: number | null;
    };
    assert.equal(video.anime_id, null);
    assert.equal(line.anime_id, null);
  } finally {
    tracker?.destroy();
    cleanupDbPath(dbPath);
  }
});

test('applies configurable queue, flush, and retention policy', async () => {
  const dbPath = makeDbPath();
  let tracker: ImmersionTrackerService | null = null;

  try {
    const Ctor = await loadTrackerCtor();
    tracker = new Ctor({
      dbPath,
      policy: {
        batchSize: 10,
        flushIntervalMs: 250,
        queueCap: 1500,
        payloadCapBytes: 512,
        maintenanceIntervalMs: 2 * 60 * 60 * 1000,
        retention: {
          eventsDays: 14,
          telemetryDays: 45,
          sessionsDays: 60,
          dailyRollupsDays: 730,
          monthlyRollupsDays: 3650,
          vacuumIntervalDays: 14,
        },
      },
    });

    const privateApi = tracker as unknown as {
      batchSize: number;
      flushIntervalMs: number;
      queueCap: number;
      maxPayloadBytes: number;
      maintenanceIntervalMs: number;
      eventsRetentionMs: number;
      telemetryRetentionMs: number;
      sessionsRetentionMs: number;
      dailyRollupRetentionMs: number;
      monthlyRollupRetentionMs: number;
      vacuumIntervalMs: number;
      startSession: (videoId: number) => void;
      finalizeActiveSession: () => void;
      runMaintenance: () => void;
      db: DatabaseSync;
    };

    assert.equal(privateApi.batchSize, 10);
    assert.equal(privateApi.flushIntervalMs, 250);
    assert.equal(privateApi.queueCap, 1500);
    assert.equal(privateApi.maxPayloadBytes, 512);
    assert.equal(privateApi.maintenanceIntervalMs, 7_200_000);
    assert.equal(privateApi.eventsRetentionMs, 14 * 86_400_000);
    assert.equal(privateApi.telemetryRetentionMs, 45 * 86_400_000);
    assert.equal(privateApi.sessionsRetentionMs, 60 * 86_400_000);
    assert.equal(privateApi.dailyRollupRetentionMs, 730 * 86_400_000);
    assert.equal(privateApi.monthlyRollupRetentionMs, 3650 * 86_400_000);
    assert.equal(privateApi.vacuumIntervalMs, 14 * 86_400_000);
  } finally {
    tracker?.destroy();
    cleanupDbPath(dbPath);
  }
});

test('zero retention days disables prune checks while preserving rollups', async () => {
  const dbPath = makeDbPath();
  let tracker: ImmersionTrackerService | null = null;

  try {
    const Ctor = await loadTrackerCtor();
    tracker = new Ctor({
      dbPath,
      policy: {
        retention: {
          eventsDays: 0,
          telemetryDays: 0,
          sessionsDays: 0,
          dailyRollupsDays: 0,
          monthlyRollupsDays: 0,
          vacuumIntervalDays: 0,
        },
      },
    });

    const privateApi = tracker as unknown as {
      runMaintenance: () => void;
      db: DatabaseSync;
      eventsRetentionMs: number;
      telemetryRetentionMs: number;
      sessionsRetentionMs: number;
      dailyRollupRetentionMs: number;
      monthlyRollupRetentionMs: number;
      vacuumIntervalMs: number;
    };

    assert.equal(privateApi.eventsRetentionMs, Number.POSITIVE_INFINITY);
    assert.equal(privateApi.telemetryRetentionMs, Number.POSITIVE_INFINITY);
    assert.equal(privateApi.sessionsRetentionMs, Number.POSITIVE_INFINITY);
    assert.equal(privateApi.dailyRollupRetentionMs, Number.POSITIVE_INFINITY);
    assert.equal(privateApi.monthlyRollupRetentionMs, Number.POSITIVE_INFINITY);
    assert.equal(privateApi.vacuumIntervalMs, Number.POSITIVE_INFINITY);
    assert.ok(
      !privateApi.db
        .prepare("SELECT 1 FROM imm_rollup_state WHERE state_key='last_vacuum_ms'")
        .get(),
    );

    const nowMs = trackerNowMs();
    const oldMs = nowMs - 40 * 86_400_000;
    const olderMs = nowMs - 70 * 86_400_000;
    const insertedDailyRollupKeys = [1_000_001, 1_000_002];
    const insertedMonthlyRollupKeys = [202212, 202301];

    privateApi.db.exec(`
      INSERT INTO imm_videos (
        video_id,
        video_key,
        canonical_title,
        source_type,
        duration_ms,
        CREATED_DATE,
        LAST_UPDATE_DATE
      ) VALUES (
        1,
        'local:/tmp/video.mkv',
        'Episode',
        1,
        0,
        ${olderMs},
        ${olderMs}
      )
    `);
    privateApi.db.exec(`
      INSERT INTO imm_sessions (
        session_id,
        session_uuid,
        video_id,
        started_at_ms,
        ended_at_ms,
        status,
        CREATED_DATE,
        LAST_UPDATE_DATE
      ) VALUES
      (1, 'session-1', 1, ${olderMs}, ${olderMs + 1_000}, 2, ${olderMs}, ${olderMs}),
      (2, 'session-2', 1, ${oldMs}, ${oldMs + 1_000}, 2, ${oldMs}, ${oldMs})
    `);
    privateApi.db.exec(`
      INSERT INTO imm_session_events (
        session_id,
        ts_ms,
        event_type,
        segment_start_ms,
        segment_end_ms,
        created_date,
        last_update_date
      ) VALUES
      (1, ${olderMs}, 1, 0, 1, ${olderMs}, ${olderMs}),
      (2, ${oldMs}, 1, 2, 3, ${oldMs}, ${oldMs})
    `);
    privateApi.db.exec(`
      INSERT INTO imm_session_telemetry (
        session_id,
        sample_ms,
        total_watched_ms,
        active_watched_ms,
        CREATED_DATE,
        LAST_UPDATE_DATE
      ) VALUES
      (1, ${olderMs}, 1000, 1000, ${olderMs}, ${olderMs}),
      (2, ${oldMs}, 2000, 1500, ${oldMs}, ${oldMs})
    `);
    privateApi.db.exec(`
      INSERT INTO imm_daily_rollups (
        rollup_day,
        video_id,
        total_sessions,
        total_active_min,
        total_lines_seen,
        total_tokens_seen,
        total_cards
      ) VALUES
      (${insertedDailyRollupKeys[0]}, 1, 1, 1, 1, 1, 1),
      (${insertedDailyRollupKeys[1]}, 1, 1, 1, 1, 1, 1)
    `);
    privateApi.db.exec(`
      INSERT INTO imm_monthly_rollups (
        rollup_month,
        video_id,
        total_sessions,
        total_active_min,
        total_lines_seen,
        total_tokens_seen,
        total_cards,
        CREATED_DATE,
        LAST_UPDATE_DATE
      ) VALUES
      (${insertedMonthlyRollupKeys[0]}, 1, 1, 1, 1, 1, 1, ${olderMs}, ${olderMs}),
      (${insertedMonthlyRollupKeys[1]}, 1, 1, 1, 1, 1, 1, ${oldMs}, ${oldMs})
    `);

    privateApi.runMaintenance();

    const rawEvents = privateApi.db
      .prepare('SELECT COUNT(*) as total FROM imm_session_events WHERE session_id IN (1,2)')
      .get() as { total: number };
    const rawTelemetry = privateApi.db
      .prepare('SELECT COUNT(*) as total FROM imm_session_telemetry WHERE session_id IN (1,2)')
      .get() as { total: number };
    const endedSessions = privateApi.db
      .prepare('SELECT COUNT(*) as total FROM imm_sessions WHERE session_id IN (1,2)')
      .get() as { total: number };
    const dailyRollups = privateApi.db
      .prepare(
        'SELECT COUNT(*) as total FROM imm_daily_rollups WHERE video_id = 1 AND rollup_day IN (?, ?)',
      )
      .get(insertedDailyRollupKeys[0], insertedDailyRollupKeys[1]) as { total: number };
    const monthlyRollups = privateApi.db
      .prepare(
        'SELECT COUNT(*) as total FROM imm_monthly_rollups WHERE video_id = 1 AND rollup_month IN (?, ?)',
      )
      .get(insertedMonthlyRollupKeys[0], insertedMonthlyRollupKeys[1]) as { total: number };

    assert.equal(rawEvents.total, 2);
    assert.equal(rawTelemetry.total, 2);
    assert.equal(endedSessions.total, 2);
    assert.equal(dailyRollups.total, 2);
    assert.equal(monthlyRollups.total, 2);
  } finally {
    tracker?.destroy();
    cleanupDbPath(dbPath);
  }
});

test('monthly rollups are grouped by calendar month', async () => {
  const dbPath = makeDbPath();
  let tracker: ImmersionTrackerService | null = null;

  try {
    const Ctor = await loadTrackerCtor();
    tracker = new Ctor({ dbPath });
    const privateApi = tracker as unknown as {
      db: DatabaseSync;
      runRollupMaintenance: () => void;
    };

    const januaryStartedAtMs = 1_768_478_400_000;
    const februaryStartedAtMs = 1_771_156_800_000;

    privateApi.db.exec(`
      INSERT INTO imm_videos (
        video_id,
        video_key,
        canonical_title,
        source_type,
        duration_ms,
        CREATED_DATE,
        LAST_UPDATE_DATE
      ) VALUES (
        1,
        'local:/tmp/video.mkv',
        'Episode',
        1,
        0,
        ${januaryStartedAtMs},
        ${januaryStartedAtMs}
      )
    `);

    privateApi.db.exec(`
      INSERT INTO imm_sessions (
        session_id,
        session_uuid,
        video_id,
        started_at_ms,
        status,
        CREATED_DATE,
        LAST_UPDATE_DATE,
        ended_at_ms
      ) VALUES (
        1,
        '11111111-1111-1111-1111-111111111111',
        1,
        ${januaryStartedAtMs},
        2,
        ${januaryStartedAtMs},
        ${januaryStartedAtMs},
        ${januaryStartedAtMs + 5000}
      )
    `);
    privateApi.db.exec(`
      INSERT INTO imm_session_telemetry (
        session_id,
        sample_ms,
        total_watched_ms,
        active_watched_ms,
        lines_seen,
        tokens_seen,
        cards_mined,
        lookup_count,
        lookup_hits,
        pause_count,
        pause_ms,
        seek_forward_count,
        seek_backward_count,
        media_buffer_events
      ) VALUES (
        1,
        ${januaryStartedAtMs + 1000},
        5000,
        5000,
        1,
        2,
        0,
        0,
        0,
        0,
        0,
        0,
        0,
        0
      )
    `);

    privateApi.db.exec(`
      INSERT INTO imm_sessions (
        session_id,
        session_uuid,
        video_id,
        started_at_ms,
        status,
        CREATED_DATE,
        LAST_UPDATE_DATE,
        ended_at_ms
      ) VALUES (
        2,
        '22222222-2222-2222-2222-222222222222',
        1,
        ${februaryStartedAtMs},
        2,
        ${februaryStartedAtMs},
        ${februaryStartedAtMs},
        ${februaryStartedAtMs + 5000}
      )
    `);
    privateApi.db.exec(`
      INSERT INTO imm_session_telemetry (
        session_id,
        sample_ms,
        total_watched_ms,
        active_watched_ms,
        lines_seen,
        tokens_seen,
        cards_mined,
        lookup_count,
        lookup_hits,
        pause_count,
        pause_ms,
        seek_forward_count,
        seek_backward_count,
        media_buffer_events
      ) VALUES (
        2,
        ${februaryStartedAtMs + 1000},
        4000,
        4000,
        2,
        3,
        1,
        1,
        1,
        0,
        0,
        0,
        0,
        0
      )
    `);

    privateApi.db.exec(`
      INSERT INTO imm_monthly_rollups (
        rollup_month,
        video_id,
        total_sessions,
        total_active_min,
        total_lines_seen,
        total_tokens_seen,
        total_cards,
        CREATED_DATE,
        LAST_UPDATE_DATE
      ) VALUES
      (202602, 1, 1, 1, 1, 1, 1, ${februaryStartedAtMs}, ${februaryStartedAtMs}),
      (202601, 1, 1, 1, 1, 1, 1, ${januaryStartedAtMs}, ${januaryStartedAtMs})
    `);

    const rows = await tracker.getMonthlyRollups(10);
    const videoRows = rows.filter((row) => row.videoId === 1);

    assert.equal(videoRows.length, 2);
    assert.equal(videoRows[0]!.rollupDayOrMonth, 202602);
    assert.equal(videoRows[1]!.rollupDayOrMonth, 202601);
  } finally {
    tracker?.destroy();
    cleanupDbPath(dbPath);
  }
});

test('reassignAnimeAnilist deduplicates cover blobs and getCoverArt remains compatible', async () => {
  const dbPath = makeDbPath();
  let tracker: ImmersionTrackerService | null = null;
  const originalFetch = globalThis.fetch;
  const sharedCoverBlob = Buffer.from([255, 216, 255, 1, 2, 3, 4, 5, 6, 7, 8]);

  try {
    globalThis.fetch = async () =>
      new Response(new Uint8Array(sharedCoverBlob), {
        status: 200,
        headers: { 'Content-Type': 'image/jpeg' },
      });
    const Ctor = await loadTrackerCtor();
    tracker = new Ctor({ dbPath });
    const privateApi = tracker as unknown as { db: DatabaseSync };

    privateApi.db.exec(`
      INSERT INTO imm_anime (
        anime_id,
        normalized_title_key,
        canonical_title,
        CREATED_DATE,
        LAST_UPDATE_DATE
      ) VALUES (
        1,
        'little witch academia',
        'Little Witch Academia',
        1000,
        1000
      );
      INSERT INTO imm_videos (
        video_id,
        video_key,
        canonical_title,
        source_type,
        duration_ms,
        anime_id,
        CREATED_DATE,
        LAST_UPDATE_DATE
      ) VALUES
      (
        1,
        'local:/tmp/lwa-1.mkv',
        'Little Witch Academia S01E01',
        1,
        0,
        1,
        1000,
        1000
      ),
      (
        2,
        'local:/tmp/lwa-2.mkv',
        'Little Witch Academia S01E02',
        1,
        0,
        1,
        1000,
        1000
      );
    `);

    await tracker.reassignAnimeAnilist(1, {
      anilistId: 33489,
      titleRomaji: 'Little Witch Academia',
      titleEnglish: 'Little Witch Academia',
      episodesTotal: 25,
      coverUrl: 'https://s4.anilist.co/lwa.jpg',
    });

    const blobRows = privateApi.db
      .prepare('SELECT blob_hash AS blobHash, cover_blob AS coverBlob FROM imm_cover_art_blobs')
      .all() as Array<{ blobHash: string; coverBlob: Buffer }>;
    const mediaRows = privateApi.db
      .prepare(
        `
          SELECT
            video_id AS videoId,
            cover_blob AS coverBlob,
            cover_blob_hash AS coverBlobHash
          FROM imm_media_art
          ORDER BY video_id ASC
        `,
      )
      .all() as Array<{
      videoId: number;
      coverBlob: Buffer | null;
      coverBlobHash: string | null;
    }>;

    assert.equal(blobRows.length, 1);
    assert.deepEqual(new Uint8Array(blobRows[0]!.coverBlob), new Uint8Array(sharedCoverBlob));
    assert.equal(mediaRows.length, 2);
    assert.equal(typeof mediaRows[0]?.coverBlobHash, 'string');
    assert.equal(mediaRows[0]?.coverBlobHash, mediaRows[1]?.coverBlobHash);

    const resolvedCover = await tracker.getCoverArt(2);
    assert.ok(resolvedCover?.coverBlob);
    assert.deepEqual(
      new Uint8Array(resolvedCover?.coverBlob ?? Buffer.alloc(0)),
      new Uint8Array(sharedCoverBlob),
    );
  } finally {
    globalThis.fetch = originalFetch;
    tracker?.destroy();
    cleanupDbPath(dbPath);
  }
});

test('reassignAnimeAnilist replaces stale cover blobs when the AniList cover changes', async () => {
  const dbPath = makeDbPath();
  let tracker: ImmersionTrackerService | null = null;
  const originalFetch = globalThis.fetch;
  const initialCoverBlob = Buffer.from([255, 216, 255, 1, 2, 3, 4]);
  const replacementCoverBlob = Buffer.from([255, 216, 255, 9, 8, 7, 6]);
  let fetchCallCount = 0;

  try {
    globalThis.fetch = async () => {
      fetchCallCount += 1;
      const blob = fetchCallCount === 1 ? initialCoverBlob : replacementCoverBlob;
      return new Response(new Uint8Array(blob), {
        status: 200,
        headers: { 'Content-Type': 'image/jpeg' },
      });
    };
    const Ctor = await loadTrackerCtor();
    tracker = new Ctor({ dbPath });
    const privateApi = tracker as unknown as { db: DatabaseSync };

    privateApi.db.exec(`
      INSERT INTO imm_anime (
        anime_id,
        normalized_title_key,
        canonical_title,
        CREATED_DATE,
        LAST_UPDATE_DATE
      ) VALUES (
        1,
        'little witch academia',
        'Little Witch Academia',
        1000,
        1000
      );
      INSERT INTO imm_videos (
        video_id,
        video_key,
        canonical_title,
        source_type,
        duration_ms,
        anime_id,
        CREATED_DATE,
        LAST_UPDATE_DATE
      ) VALUES
      (
        1,
        'local:/tmp/lwa-1.mkv',
        'Little Witch Academia S01E01',
        1,
        0,
        1,
        1000,
        1000
      ),
      (
        2,
        'local:/tmp/lwa-2.mkv',
        'Little Witch Academia S01E02',
        1,
        0,
        1,
        1000,
        1000
      );
    `);

    await tracker.reassignAnimeAnilist(1, {
      anilistId: 33489,
      titleRomaji: 'Little Witch Academia',
      coverUrl: 'https://s4.anilist.co/lwa-old.jpg',
    });

    await tracker.reassignAnimeAnilist(1, {
      anilistId: 100526,
      titleRomaji: 'Otome Game Sekai wa Mob ni Kibishii Sekai desu',
      coverUrl: 'https://s4.anilist.co/mobseka-new.jpg',
    });

    const mediaRows = privateApi.db
      .prepare(
        `
          SELECT
            video_id AS videoId,
            anilist_id AS anilistId,
            cover_url AS coverUrl,
            cover_blob_hash AS coverBlobHash
          FROM imm_media_art
          ORDER BY video_id ASC
        `,
      )
      .all() as Array<{
      videoId: number;
      anilistId: number | null;
      coverUrl: string | null;
      coverBlobHash: string | null;
    }>;
    const blobRows = privateApi.db
      .prepare('SELECT blob_hash AS blobHash, cover_blob AS coverBlob FROM imm_cover_art_blobs')
      .all() as Array<{ blobHash: string; coverBlob: Buffer }>;
    const resolvedCover = await tracker.getAnimeCoverArt(1);

    assert.equal(fetchCallCount, 2);
    assert.equal(mediaRows.length, 2);
    assert.equal(mediaRows[0]?.anilistId, 100526);
    assert.equal(mediaRows[0]?.coverUrl, 'https://s4.anilist.co/mobseka-new.jpg');
    assert.equal(mediaRows[0]?.coverBlobHash, mediaRows[1]?.coverBlobHash);
    assert.equal(blobRows.length, 1);
    assert.deepEqual(
      new Uint8Array(blobRows[0]?.coverBlob ?? Buffer.alloc(0)),
      new Uint8Array(replacementCoverBlob),
    );
    assert.deepEqual(
      new Uint8Array(resolvedCover?.coverBlob ?? Buffer.alloc(0)),
      new Uint8Array(replacementCoverBlob),
    );
  } finally {
    globalThis.fetch = originalFetch;
    tracker?.destroy();
    cleanupDbPath(dbPath);
  }
});

test('reassignAnimeAnilist preserves existing description when description is omitted', async () => {
  const dbPath = makeDbPath();
  let tracker: ImmersionTrackerService | null = null;

  try {
    const Ctor = await loadTrackerCtor();
    tracker = new Ctor({ dbPath });
    const privateApi = tracker as unknown as { db: DatabaseSync };

    privateApi.db.exec(`
      INSERT INTO imm_anime (
        anime_id,
        normalized_title_key,
        canonical_title,
        description,
        CREATED_DATE,
        LAST_UPDATE_DATE
      ) VALUES (
        1,
        'little witch academia',
        'Little Witch Academia',
        'Original description',
        1000,
        1000
      );
    `);

    await tracker.reassignAnimeAnilist(1, {
      anilistId: 33489,
      titleRomaji: 'Little Witch Academia',
    });

    const row = privateApi.db
      .prepare('SELECT anilist_id AS anilistId, description FROM imm_anime WHERE anime_id = ?')
      .get(1) as { anilistId: number | null; description: string | null } | null;

    assert.equal(row?.anilistId, 33489);
    assert.equal(row?.description, 'Original description');
  } finally {
    tracker?.destroy();
    cleanupDbPath(dbPath);
  }
});

test('reassignAnimeAnilist redistributes conflicting legacy combined row before assigning AniList id', async () => {
  const dbPath = makeDbPath();
  let tracker: ImmersionTrackerService | null = null;

  try {
    const Ctor = await loadTrackerCtor();
    tracker = new Ctor({ dbPath });
    const privateApi = tracker as unknown as { db: DatabaseSync };

    privateApi.db.exec(`
      INSERT INTO imm_anime (
        anime_id,
        normalized_title_key,
        canonical_title,
        anilist_id,
        title_romaji,
        CREATED_DATE,
        LAST_UPDATE_DATE
      ) VALUES
        (
          1,
          'konosuba',
          'KonoSuba',
          21202,
          'Kono Subarashii Sekai ni Shukufuku wo!',
          1000,
          1000
        ),
        (
          2,
          'konosuba season 1',
          'KonoSuba Season 1',
          NULL,
          NULL,
          1000,
          1000
        );

      INSERT INTO imm_videos (
        video_id,
        video_key,
        canonical_title,
        anime_id,
        source_type,
        source_path,
        parsed_basename,
        parsed_title,
        parsed_season,
        parsed_episode,
        parser_source,
        parser_confidence,
        watched,
        duration_ms,
        CREATED_DATE,
        LAST_UPDATE_DATE
      ) VALUES
        (
          1,
          'local:/tmp/KonoSuba S01E01.mkv',
          'KonoSuba S01E01',
          1,
          1,
          '/tmp/KonoSuba S01E01.mkv',
          'KonoSuba S01E01.mkv',
          'KonoSuba',
          1,
          1,
          'fallback',
          0.9,
          1,
          0,
          1000,
          1000
        ),
        (
          2,
          'local:/tmp/KonoSuba S02E01.mkv',
          'KonoSuba S02E01',
          1,
          1,
          '/tmp/KonoSuba S02E01.mkv',
          'KonoSuba S02E01.mkv',
          'KonoSuba',
          2,
          1,
          'fallback',
          0.9,
          1,
          0,
          1000,
          1000
        ),
        (
          3,
          'local:/tmp/KonoSuba S01E02.mkv',
          'KonoSuba S01E02',
          2,
          1,
          '/tmp/KonoSuba S01E02.mkv',
          'KonoSuba S01E02.mkv',
          'KonoSuba',
          1,
          2,
          'fallback',
          0.9,
          1,
          0,
          1000,
          1000
        );

      INSERT INTO imm_sessions (
        session_id,
        session_uuid,
        video_id,
        started_at_ms,
        ended_at_ms,
        status,
        CREATED_DATE,
        LAST_UPDATE_DATE
      ) VALUES
        (1, 'anilist-conflict-session-1', 1, 1000, 2000, 2, 1000, 2000),
        (2, 'anilist-conflict-session-2', 2, 3000, 4000, 2, 3000, 4000),
        (3, 'anilist-conflict-session-3', 3, 5000, 6000, 2, 5000, 6000);

      INSERT INTO imm_subtitle_lines (
        session_id,
        video_id,
        anime_id,
        line_index,
        text,
        CREATED_DATE,
        LAST_UPDATE_DATE
      ) VALUES
        (1, 1, 1, 0, 'season one legacy line', 1000, 1000),
        (2, 2, 1, 0, 'season two legacy line', 1000, 1000);

      INSERT INTO imm_session_telemetry (
        session_id,
        sample_ms,
        total_watched_ms,
        active_watched_ms,
        lines_seen,
        tokens_seen,
        cards_mined,
        lookup_count,
        lookup_hits,
        pause_count,
        pause_ms,
        seek_forward_count,
        seek_backward_count,
        media_buffer_events
      ) VALUES
        (1, 2000, 1000, 1000, 1, 10, 0, 0, 0, 0, 0, 0, 0, 0),
        (2, 4000, 2000, 2000, 2, 20, 0, 0, 0, 0, 0, 0, 0, 0),
        (3, 6000, 3000, 3000, 3, 30, 0, 0, 0, 0, 0, 0, 0, 0);

      -- The per-video lifetime rows those finalized sessions would have left
      -- behind; redistributing videos re-derives imm_lifetime_anime from these.
      INSERT INTO imm_lifetime_media (
        video_id,
        total_sessions,
        total_active_ms,
        completed,
        first_watched_ms,
        last_watched_ms,
        CREATED_DATE,
        LAST_UPDATE_DATE
      ) VALUES
        (1, 1, 1000, 0, '1000', '2000', 1000, 2000),
        (2, 1, 2000, 0, '3000', '4000', 3000, 4000),
        (3, 1, 3000, 0, '5000', '6000', 5000, 6000);
    `);

    await tracker.rebuildLifetimeSummaries();

    await tracker.reassignAnimeAnilist(2, {
      anilistId: 21202,
      titleRomaji: 'Kono Subarashii Sekai ni Shukufuku wo!',
    });

    const rows = privateApi.db
      .prepare(
        `
          SELECT
            a.canonical_title AS canonicalTitle,
            a.anilist_id AS anilistId,
            COUNT(DISTINCT v.video_id) AS videoCount,
            COUNT(DISTINCT sl.line_id) AS subtitleLineCount,
            COALESCE(lm.total_active_ms, 0) AS totalActiveMs
          FROM imm_anime a
          LEFT JOIN imm_videos v ON v.anime_id = a.anime_id
          LEFT JOIN imm_subtitle_lines sl ON sl.anime_id = a.anime_id
          LEFT JOIN imm_lifetime_anime lm ON lm.anime_id = a.anime_id
          GROUP BY a.anime_id
          ORDER BY a.canonical_title ASC
        `,
      )
      .all() as Array<{
      canonicalTitle: string;
      anilistId: number | null;
      videoCount: number;
      subtitleLineCount: number;
      totalActiveMs: number;
    }>;

    assert.deepEqual(rows, [
      {
        canonicalTitle: 'KonoSuba Season 1',
        anilistId: 21202,
        videoCount: 2,
        subtitleLineCount: 1,
        totalActiveMs: 4000,
      },
      {
        canonicalTitle: 'KonoSuba Season 2',
        anilistId: null,
        videoCount: 1,
        subtitleLineCount: 1,
        totalActiveMs: 2000,
      },
    ]);
  } finally {
    tracker?.destroy();
    cleanupDbPath(dbPath);
  }
});

test('a catalog-linked YouTube video without artwork can use a thumbnail', async () => {
  const dbPath = makeDbPath();
  const Tracker = await loadTrackerCtor();
  const tracker = new Tracker({ dbPath });
  const db = new Database(dbPath);
  const previous = globalThis.fetch;
  try {
    db.exec(`INSERT INTO imm_anime(anime_id,normalized_title_key,canonical_title,anilist_id)
      VALUES(1,'series','Series',42);
      INSERT INTO imm_videos(video_id,anime_id,video_key,canonical_title,source_type,source_url,duration_ms)
      VALUES(1,1,'remote:video','Video',2,'https://www.youtube.com/watch?v=abcdefghijk',0)`);
    globalThis.fetch = async (input) =>
      String(input).includes('/oembed')
        ? Response.json({ thumbnail_url: 'https://i.ytimg.com/vi/abcdefghijk/hqdefault.jpg' })
        : new Response(new Uint8Array([1, 2, 3]), { headers: { 'Content-Type': 'image/jpeg' } });
    assert.equal(await tracker.ensureCoverArt(1), true);
    assert.equal((await tracker.getCoverArt(1))?.coverBlob?.length, 3);
    assert.ok(db.prepare('SELECT 1 FROM imm_anime WHERE anilist_id=42').get());
  } finally {
    globalThis.fetch = previous;
    tracker.destroy();
    db.close();
    cleanupDbPath(dbPath);
  }
});

test('handleMediaChange stores youtube metadata for new youtube sessions', async () => {
  const dbPath = makeDbPath();
  let tracker: ImmersionTrackerService | null = null;
  const originalFetch = globalThis.fetch;
  const originalPath = process.env.PATH;
  let fakeBinDir: string | null = null;

  try {
    fakeBinDir = fs.mkdtempSync(path.join(os.tmpdir(), 'subminer-yt-dlp-bin-'));
    const ytDlpOutput =
      '{"id":"abc123","title":"Video Name","webpage_url":"https://www.youtube.com/watch?v=abc123","thumbnail":"https://i.ytimg.com/vi/abc123/hqdefault.jpg","channel_id":"UCcreator123","channel":"Creator Name","channel_url":"https://www.youtube.com/channel/UCcreator123","uploader_id":"@creator","uploader_url":"https://www.youtube.com/@creator","description":"Video description","channel_follower_count":12345,"thumbnails":[{"url":"https://i.ytimg.com/vi/abc123/hqdefault.jpg"},{"url":"https://yt3.googleusercontent.com/channel-avatar=s88"}]}';
    if (process.platform === 'win32') {
      const outputPath = path.join(fakeBinDir, 'output.json');
      fs.writeFileSync(outputPath, ytDlpOutput, 'utf8');
      fs.writeFileSync(
        path.join(fakeBinDir, 'yt-dlp.cmd'),
        '@echo off\r\ntype "%~dp0output.json"\r\n',
        'utf8',
      );
    } else {
      const scriptPath = path.join(fakeBinDir, 'yt-dlp');
      fs.writeFileSync(
        scriptPath,
        `#!/bin/sh
printf '%s\n' '${ytDlpOutput}'
`,
        { mode: 0o755 },
      );
    }
    process.env.PATH = `${fakeBinDir}${path.delimiter}${originalPath ?? ''}`;

    globalThis.fetch = async (input) => {
      const url = String(input);
      if (url.includes('/oembed')) {
        return new Response(
          JSON.stringify({
            thumbnail_url: 'https://i.ytimg.com/vi/abc123/hqdefault.jpg',
          }),
          { status: 200, headers: { 'Content-Type': 'application/json' } },
        );
      }
      return new Response(new Uint8Array([1, 2, 3]), {
        status: 200,
        headers: { 'Content-Type': 'image/jpeg' },
      });
    };

    const Ctor = await loadTrackerCtor();
    tracker = new Ctor({ dbPath });
    const privateApi = tracker as unknown as { db: DatabaseSync };
    // Finish before the channel metadata can arrive.
    tracker.handleMediaChange('https://www.youtube.com/watch?v=abc123', 'Player Title');
    tracker.recordCardsMined(2);
    tracker.handleMediaChange(null, null);
    await waitForCondition(() => {
      const stored = privateApi.db
        .prepare("SELECT 1 AS ready FROM imm_youtube_videos WHERE youtube_video_id = 'abc123'")
        .get() as { ready: number } | null;
      return stored?.ready === 1;
    }, 5_000);
    const row = privateApi.db
      .prepare(
        `
          SELECT
            youtube_video_id AS youtubeVideoId,
            video_url AS videoUrl,
            video_title AS videoTitle,
            video_thumbnail_url AS videoThumbnailUrl,
            channel_id AS channelId,
            channel_name AS channelName,
            channel_url AS channelUrl,
            channel_thumbnail_url AS channelThumbnailUrl,
            uploader_id AS uploaderId,
            uploader_url AS uploaderUrl,
            metadata_json AS rawProbe,
            description AS description
          FROM imm_youtube_videos
        `,
      )
      .get() as {
      youtubeVideoId: string;
      videoUrl: string;
      videoTitle: string;
      videoThumbnailUrl: string;
      channelId: string;
      channelName: string;
      channelUrl: string;
      channelThumbnailUrl: string;
      uploaderId: string;
      uploaderUrl: string;
      rawProbe: string | null;
      description: string;
    } | null;
    const videoRow = privateApi.db
      .prepare(
        `
          SELECT canonical_title AS canonicalTitle
          FROM imm_videos
          WHERE video_id = 1
        `,
      )
      .get() as { canonicalTitle: string } | null;
    const animeRow = privateApi.db
      .prepare(
        `
          SELECT
            a.canonical_title AS canonicalTitle,
            v.parsed_title AS parsedTitle,
            v.parser_source AS parserSource
          FROM imm_videos v
          JOIN imm_anime a ON a.anime_id = v.anime_id
          WHERE v.video_id = 1
        `,
      )
      .get() as {
      canonicalTitle: string;
      parsedTitle: string | null;
      parserSource: string | null;
    } | null;

    assert.ok(row);
    assert.ok(videoRow);
    assert.equal(row.rawProbe, null);
    assert.equal(row.youtubeVideoId, 'abc123');
    assert.equal(row.videoUrl, 'https://www.youtube.com/watch?v=abc123');
    assert.equal(row.videoTitle, 'Video Name');
    assert.equal(row.videoThumbnailUrl, 'https://i.ytimg.com/vi/abc123/hqdefault.jpg');
    assert.equal(row.channelId, 'UCcreator123');
    assert.equal(row.channelName, 'Creator Name');
    assert.equal(row.channelUrl, 'https://www.youtube.com/channel/UCcreator123');
    assert.equal(row.channelThumbnailUrl, 'https://yt3.googleusercontent.com/channel-avatar=s88');
    assert.equal(row.uploaderId, '@creator');
    assert.equal(row.uploaderUrl, 'https://www.youtube.com/@creator');
    assert.equal(row.description, 'Video description');
    assert.equal(videoRow.canonicalTitle, 'Video Name');
    assert.equal(animeRow?.canonicalTitle, 'Creator Name');
    assert.equal(animeRow?.parsedTitle, 'Creator Name');
    assert.equal(animeRow?.parserSource, 'youtube');
    assert.ok(privateApi.db.prepare('SELECT 1 FROM imm_lifetime_anime WHERE total_cards=2').get());
  } finally {
    process.env.PATH = originalPath;
    globalThis.fetch = originalFetch;
    tracker?.destroy();
    cleanupDbPath(dbPath);
    if (fakeBinDir) {
      fs.rmSync(fakeBinDir, { recursive: true, force: true });
    }
  }
});

test('getMediaLibrary lazily backfills missing youtube metadata for existing rows', async () => {
  const dbPath = makeDbPath();
  let tracker: ImmersionTrackerService | null = null;
  const originalPath = process.env.PATH;
  let fakeBinDir: string | null = null;

  try {
    fakeBinDir = fs.mkdtempSync(path.join(os.tmpdir(), 'subminer-yt-dlp-bin-'));
    const ytDlpOutput =
      '{"id":"backfill123","title":"Backfilled Video Title","webpage_url":"https://www.youtube.com/watch?v=backfill123","thumbnail":"https://i.ytimg.com/vi/backfill123/hqdefault.jpg","channel_id":"UCbackfill123","channel":"Backfill Creator","channel_url":"https://www.youtube.com/channel/UCbackfill123","uploader_id":"@backfill","uploader_url":"https://www.youtube.com/@backfill","description":"Backfilled description","thumbnails":[{"url":"https://i.ytimg.com/vi/backfill123/hqdefault.jpg"},{"url":"https://yt3.googleusercontent.com/backfill-avatar=s88"}]}';
    if (process.platform === 'win32') {
      const outputPath = path.join(fakeBinDir, 'output.json');
      fs.writeFileSync(outputPath, ytDlpOutput, 'utf8');
      fs.writeFileSync(
        path.join(fakeBinDir, 'yt-dlp.cmd'),
        '@echo off\r\ntype "%~dp0output.json"\r\n',
        'utf8',
      );
    } else {
      const scriptPath = path.join(fakeBinDir, 'yt-dlp');
      fs.writeFileSync(
        scriptPath,
        `#!/bin/sh
printf '%s\n' '${ytDlpOutput}'
`,
        { mode: 0o755 },
      );
    }
    process.env.PATH = `${fakeBinDir}${path.delimiter}${originalPath ?? ''}`;

    const Ctor = await loadTrackerCtor();
    tracker = new Ctor({ dbPath });
    const privateApi = tracker as unknown as { db: DatabaseSync };
    const nowMs = trackerNowMs();

    privateApi.db
      .prepare(
        `
          INSERT INTO imm_videos (
            video_key,
            canonical_title,
            source_type,
            source_path,
            source_url,
            duration_ms,
            file_size_bytes,
            codec_id,
            container_id,
            width_px,
            height_px,
            fps_x100,
            bitrate_kbps,
            audio_codec_id,
            hash_sha256,
            screenshot_path,
            metadata_json,
            CREATED_DATE,
            LAST_UPDATE_DATE
          ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
        `,
      )
      .run(
        'remote:https://www.youtube.com/watch?v=backfill123',
        'watch?v=backfill123',
        2,
        null,
        'https://www.youtube.com/watch?v=backfill123',
        0,
        null,
        null,
        null,
        null,
        null,
        null,
        null,
        null,
        null,
        null,
        null,
        nowMs,
        nowMs,
      );
    privateApi.db
      .prepare(
        `INSERT INTO imm_anime (
           anime_id, normalized_title_key, canonical_title, CREATED_DATE, LAST_UPDATE_DATE
         ) VALUES (1, 'manual backfill collection', 'Manual Backfill Collection', ?, ?)`,
      )
      .run(nowMs, nowMs);
    privateApi.db
      .prepare(
        `UPDATE imm_videos
         SET anime_id = 1,
             anime_assignment_locked = 1,
             parsed_title = 'Manual Backfill Collection',
             parser_source = 'manual-test'
         WHERE video_id = 1`,
      )
      .run();
    privateApi.db
      .prepare(
        `
          INSERT INTO imm_lifetime_media (
            video_id,
            total_sessions,
            total_active_ms,
            total_cards,
            total_lines_seen,
            total_tokens_seen,
            completed,
            first_watched_ms,
            last_watched_ms,
            CREATED_DATE,
            LAST_UPDATE_DATE
          ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
        `,
      )
      .run(1, 1, 5_000, 0, 0, 50, 0, nowMs, nowMs, nowMs, nowMs);

    const before = await tracker.getMediaLibrary();
    assert.equal(before[0]?.channelName ?? null, null);

    await waitForCondition(() => {
      const row = privateApi.db
        .prepare(
          `
            SELECT
              video_title AS videoTitle,
              channel_name AS channelName,
              channel_thumbnail_url AS channelThumbnailUrl
            FROM imm_youtube_videos
            WHERE video_id = 1
          `,
        )
        .get() as {
        videoTitle: string | null;
        channelName: string | null;
        channelThumbnailUrl: string | null;
      } | null;
      return (
        row?.videoTitle === 'Backfilled Video Title' &&
        row.channelName === 'Backfill Creator' &&
        row.channelThumbnailUrl === 'https://yt3.googleusercontent.com/backfill-avatar=s88'
      );
    }, 5_000);

    const after = await tracker.getMediaLibrary();
    assert.equal(after[0]?.videoTitle, 'Backfilled Video Title');
    assert.equal(after[0]?.channelName, 'Backfill Creator');
    assert.equal(
      after[0]?.channelThumbnailUrl,
      'https://yt3.googleusercontent.com/backfill-avatar=s88',
    );
    const lockedVideo = privateApi.db
      .prepare(
        `SELECT anime_id AS animeId, parsed_title AS parsedTitle
         FROM imm_videos
         WHERE video_id = 1`,
      )
      .get() as { animeId: number | null; parsedTitle: string | null };
    assert.equal(lockedVideo.animeId, 1);
    assert.equal(lockedVideo.parsedTitle, 'Manual Backfill Collection');
  } finally {
    process.env.PATH = originalPath;
    tracker?.destroy();
    cleanupDbPath(dbPath);
    if (fakeBinDir) {
      fs.rmSync(fakeBinDir, { recursive: true, force: true });
    }
  }
});

test('getAnimeLibrary lazily relinks unlocked youtube rows without moving manual assignments', async () => {
  const dbPath = makeDbPath();
  let tracker: ImmersionTrackerService | null = null;

  try {
    const Ctor = await loadTrackerCtor();
    tracker = new Ctor({ dbPath });
    const privateApi = tracker as unknown as { db: DatabaseSync };
    const nowMs = trackerNowMs();

    privateApi.db.exec(`
      INSERT INTO imm_anime (
        anime_id,
        normalized_title_key,
        canonical_title,
        CREATED_DATE,
        LAST_UPDATE_DATE
      ) VALUES
        (1, 'watch v first', 'watch?v first', ${nowMs}, ${nowMs}),
        (2, 'watch v second', 'watch?v second', ${nowMs}, ${nowMs});

      INSERT INTO imm_videos (
        video_id,
        anime_id,
        anime_assignment_locked,
        video_key,
        canonical_title,
        parsed_title,
        parser_source,
        source_type,
        source_path,
        source_url,
        duration_ms,
        file_size_bytes,
        codec_id,
        container_id,
        width_px,
        height_px,
        fps_x100,
        bitrate_kbps,
        audio_codec_id,
        hash_sha256,
        screenshot_path,
        metadata_json,
        CREATED_DATE,
        LAST_UPDATE_DATE
      ) VALUES
        (
          1,
          1,
          0,
          'remote:https://www.youtube.com/watch?v=first',
          'watch?v first',
          'watch?v first',
          'fallback',
          2,
          NULL,
          'https://www.youtube.com/watch?v=first',
          0,
          NULL,
          NULL,
          NULL,
          NULL,
          NULL,
          NULL,
          NULL,
          NULL,
          NULL,
          NULL,
          NULL,
          ${nowMs},
          ${nowMs}
        ),
        (
          2,
          2,
          1,
          'remote:https://www.youtube.com/watch?v=second',
          'watch?v second',
          'watch?v second',
          'fallback',
          2,
          NULL,
          'https://www.youtube.com/watch?v=second',
          0,
          NULL,
          NULL,
          NULL,
          NULL,
          NULL,
          NULL,
          NULL,
          NULL,
          NULL,
          NULL,
          NULL,
          ${nowMs},
          ${nowMs}
        );

      INSERT INTO imm_youtube_videos (
        video_id,
        youtube_video_id,
        video_url,
        video_title,
        video_thumbnail_url,
        channel_id,
        channel_name,
        channel_url,
        channel_thumbnail_url,
        uploader_id,
        uploader_url,
        description,
        metadata_json,
        fetched_at_ms,
        CREATED_DATE,
        LAST_UPDATE_DATE
      ) VALUES
        (
          1,
          'first',
          'https://www.youtube.com/watch?v=first',
          'First Video',
          'https://i.ytimg.com/vi/first/hqdefault.jpg',
          'UCchannel1',
          'Shared Channel',
          'https://www.youtube.com/channel/UCchannel1',
          'https://yt3.googleusercontent.com/shared=s88',
          '@shared',
          'https://www.youtube.com/@shared',
          NULL,
          '{}',
          ${nowMs},
          ${nowMs},
          ${nowMs}
        ),
        (
          2,
          'second',
          'https://www.youtube.com/watch?v=second',
          'Second Video',
          'https://i.ytimg.com/vi/second/hqdefault.jpg',
          'UCchannel1',
          'Shared Channel',
          'https://www.youtube.com/channel/UCchannel1',
          'https://yt3.googleusercontent.com/shared=s88',
          '@shared',
          'https://www.youtube.com/@shared',
          NULL,
          '{}',
          ${nowMs},
          ${nowMs},
          ${nowMs}
        );

      INSERT INTO imm_sessions (
        session_id,
        session_uuid,
        video_id,
        started_at_ms,
        ended_at_ms,
        status,
        total_watched_ms,
        active_watched_ms,
        lines_seen,
        tokens_seen,
        cards_mined,
        lookup_count,
        lookup_hits,
        yomitan_lookup_count,
        CREATED_DATE,
        LAST_UPDATE_DATE
      ) VALUES
        (
          1,
          'session-youtube-1',
          1,
          ${nowMs - 70000},
          ${nowMs - 10000},
          2,
          65000,
          60000,
          0,
          100,
          0,
          0,
          0,
          0,
          ${nowMs},
          ${nowMs}
        ),
        (
          2,
          'session-youtube-2',
          2,
          ${nowMs - 50000},
          ${nowMs - 5000},
          2,
          35000,
          30000,
          0,
          50,
          0,
          0,
          0,
          0,
          ${nowMs},
          ${nowMs}
        );

      INSERT INTO imm_lifetime_anime (
        anime_id,
        total_sessions,
        total_active_ms,
        total_cards,
        total_lines_seen,
        total_tokens_seen,
        episodes_started,
        episodes_completed,
        first_watched_ms,
        last_watched_ms,
        CREATED_DATE,
        LAST_UPDATE_DATE
      ) VALUES
        (1, 1, 60000, 0, 0, 100, 1, 0, ${nowMs}, ${nowMs}, ${nowMs}, ${nowMs}),
        (2, 1, 30000, 0, 0, 50, 1, 0, ${nowMs}, ${nowMs}, ${nowMs}, ${nowMs});

      INSERT INTO imm_lifetime_media (
        video_id,
        total_sessions,
        total_active_ms,
        total_cards,
        total_lines_seen,
        total_tokens_seen,
        completed,
        first_watched_ms,
        last_watched_ms,
        CREATED_DATE,
        LAST_UPDATE_DATE
      ) VALUES
        (1, 1, 60000, 0, 0, 100, 0, ${nowMs}, ${nowMs}, ${nowMs}, ${nowMs}),
        (2, 1, 30000, 0, 0, 50, 0, ${nowMs}, ${nowMs}, ${nowMs}, ${nowMs});
    `);

    const blocker = new Database(dbPath);
    try {
      blocker.exec('BEGIN IMMEDIATE');
      await Promise.all([
        tracker.getAnimeLibrary(),
        tracker.getAnimeLibraryGroups(),
        tracker.getAnimeDetail(1),
      ]);
      blocker.exec(
        "UPDATE imm_youtube_videos SET channel_name='Renamed Channel' WHERE video_id=1; COMMIT",
      );
    } finally {
      blocker.close();
    }
    await waitForCondition(() =>
      Boolean(
        privateApi.db
          .prepare(
            "SELECT 1 FROM imm_videos v JOIN imm_anime a USING(anime_id) WHERE v.video_id=1 AND a.canonical_title='Renamed Channel'",
          )
          .get(),
      ),
    );
    const rows = await tracker.getAnimeLibrary();
    const sharedRows = rows.filter((row) => row.canonicalTitle === 'Renamed Channel');

    assert.equal(sharedRows.length, 1);
    assert.equal(sharedRows[0]?.episodeCount, 1);

    const relinked = privateApi.db
      .prepare(
        `
          SELECT a.canonical_title AS canonicalTitle, COUNT(*) AS total
          FROM imm_videos v
          JOIN imm_anime a ON a.anime_id = v.anime_id
          GROUP BY a.anime_id, a.canonical_title
          ORDER BY total DESC, a.anime_id ASC
        `,
      )
      .all() as Array<{ canonicalTitle: string; total: number }>;

    assert.equal(relinked.find((row) => row.canonicalTitle === 'Renamed Channel')?.total, 1);
    assert.equal(relinked.find((row) => row.canonicalTitle === 'watch?v second')?.total, 1);
    const lockedVideo = privateApi.db
      .prepare(
        `SELECT anime_id AS animeId, parsed_title AS parsedTitle
         FROM imm_videos
         WHERE video_id = 2`,
      )
      .get() as { animeId: number | null; parsedTitle: string | null };
    assert.equal(lockedVideo.animeId, 2);
    assert.equal(lockedVideo.parsedTitle, 'watch?v second');
  } finally {
    tracker?.destroy();
    cleanupDbPath(dbPath);
  }
});

test('reassignAnimeAnilist clears description when description is explicitly null', async () => {
  const dbPath = makeDbPath();
  let tracker: ImmersionTrackerService | null = null;

  try {
    const Ctor = await loadTrackerCtor();
    tracker = new Ctor({ dbPath });
    const privateApi = tracker as unknown as { db: DatabaseSync };

    privateApi.db.exec(`
      INSERT INTO imm_anime (
        anime_id,
        normalized_title_key,
        canonical_title,
        description,
        CREATED_DATE,
        LAST_UPDATE_DATE
      ) VALUES (
        1,
        'little witch academia',
        'Little Witch Academia',
        'Original description',
        1000,
        1000
      );
    `);

    await tracker.reassignAnimeAnilist(1, {
      anilistId: 33489,
      description: null,
    });

    const row = privateApi.db
      .prepare('SELECT description FROM imm_anime WHERE anime_id = ?')
      .get(1) as { description: string | null } | null;

    assert.equal(row?.description, null);
  } finally {
    tracker?.destroy();
    cleanupDbPath(dbPath);
  }
});

test('ensureCoverArt returns false when fetcher reports success without storing art', async () => {
  const dbPath = makeDbPath();
  let tracker: ImmersionTrackerService | null = null;
  let fetchCalls = 0;

  try {
    const Ctor = await loadTrackerCtor();
    tracker = new Ctor({ dbPath });
    const privateApi = tracker as unknown as { db: DatabaseSync };

    privateApi.db.exec(`
      INSERT INTO imm_videos (
        video_id,
        video_key,
        canonical_title,
        source_type,
        duration_ms,
        CREATED_DATE,
        LAST_UPDATE_DATE
      ) VALUES (
        1,
        'local:/tmp/lwa-1.mkv',
        'Little Witch Academia S01E01',
        1,
        0,
        1000,
        1000
      );
      INSERT INTO imm_lifetime_media (
        video_id,
        total_sessions,
        total_active_ms,
        total_cards,
        total_tokens_seen,
        total_lines_seen,
        CREATED_DATE,
        LAST_UPDATE_DATE
      ) VALUES (
        1,
        0,
        0,
        0,
        0,
        0,
        1000,
        1000
      );
    `);

    tracker.setCoverArtFetcher({
      fetchIfMissing: async () => {
        fetchCalls += 1;
        return true;
      },
    });

    const storedBefore = await tracker.getCoverArt(1);
    assert.equal(storedBefore?.coverBlob ?? null, null);

    const result = await tracker.ensureCoverArt(1);

    assert.equal(fetchCalls, 1);
    assert.equal(result, false);
    assert.equal((await tracker.getCoverArt(1))?.coverBlob ?? null, null);
  } finally {
    tracker?.destroy();
    cleanupDbPath(dbPath);
  }
});

test('markActiveVideoWatched marks current session video as watched', async () => {
  const dbPath = makeDbPath();
  let tracker: ImmersionTrackerService | null = null;

  try {
    const Ctor = await loadTrackerCtor();
    tracker = new Ctor({ dbPath });
    tracker.handleMediaChange('/tmp/test-mark-active.mkv', 'Test Mark Active');
    await waitForPendingAnimeMetadata(tracker);

    const privateApi = tracker as unknown as {
      db: DatabaseSync;
      sessionState: { videoId: number; markedWatched: boolean } | null;
    };
    const videoId = privateApi.sessionState?.videoId;
    assert.ok(videoId);

    const result = await tracker.markActiveVideoWatched();
    assert.equal(result, true);
    assert.equal(privateApi.sessionState?.markedWatched, true);

    const row = privateApi.db
      .prepare('SELECT watched FROM imm_videos WHERE video_id = ?')
      .get(videoId) as { watched: number } | null;
    assert.equal(row?.watched, 1);
  } finally {
    tracker?.destroy();
    cleanupDbPath(dbPath);
  }
});

test('markActiveVideoWatched returns false when no active session', async () => {
  const dbPath = makeDbPath();
  let tracker: ImmersionTrackerService | null = null;

  try {
    const Ctor = await loadTrackerCtor();
    tracker = new Ctor({ dbPath });
    const result = await tracker.markActiveVideoWatched();
    assert.equal(result, false);
  } finally {
    tracker?.destroy();
    cleanupDbPath(dbPath);
  }
});

test('handleMediaChange prefetches cover art at session start', async () => {
  const dbPath = makeDbPath();
  let tracker: ImmersionTrackerService | null = null;

  try {
    const Ctor = await loadTrackerCtor();
    tracker = new Ctor({ dbPath });

    const fetchedVideoIds: number[] = [];
    tracker.setCoverArtFetcher({
      fetchIfMissing: async (_db, videoId) => {
        fetchedVideoIds.push(videoId);
        return false;
      },
    });

    tracker.handleMediaChange('/tmp/Little Witch Academia S02E05.mkv', 'Episode 5');
    await waitForPendingAnimeMetadata(tracker);
    await waitForCondition(() => fetchedVideoIds.length > 0);

    const privateApi = tracker as unknown as {
      sessionState: { videoId: number } | null;
    };
    assert.deepEqual(fetchedVideoIds, [privateApi.sessionState?.videoId]);
  } finally {
    tracker?.destroy();
    cleanupDbPath(dbPath);
  }
});

test('ensureAnimeCoverArt fetches art via the latest video of the anime', async () => {
  const dbPath = makeDbPath();
  let tracker: ImmersionTrackerService | null = null;

  try {
    const Ctor = await loadTrackerCtor();
    tracker = new Ctor({ dbPath });
    const privateApi = tracker as unknown as { db: DatabaseSync };

    privateApi.db.exec(`
      INSERT INTO imm_anime (
        anime_id,
        normalized_title_key,
        canonical_title,
        CREATED_DATE,
        LAST_UPDATE_DATE
      ) VALUES (
        1,
        'little witch academia',
        'Little Witch Academia',
        1000,
        1000
      );
      INSERT INTO imm_videos (
        video_id,
        video_key,
        canonical_title,
        source_type,
        duration_ms,
        anime_id,
        CREATED_DATE,
        LAST_UPDATE_DATE
      ) VALUES
      (1, 'local:/tmp/lwa-1.mkv', 'Little Witch Academia S01E01', 1, 0, 1, 1000, 1000),
      (2, 'local:/tmp/lwa-2.mkv', 'Little Witch Academia S01E02', 1, 0, 1, 1000, 1000);
    `);

    const fetchedVideoIds: number[] = [];
    tracker.setCoverArtFetcher({
      fetchIfMissing: async (_db, videoId) => {
        fetchedVideoIds.push(videoId);
        return false;
      },
    });

    const result = await tracker.ensureAnimeCoverArt(1);
    assert.equal(result, false);
    assert.deepEqual(fetchedVideoIds, [2]);

    const missing = await tracker.ensureAnimeCoverArt(999);
    assert.equal(missing, false);
    assert.deepEqual(fetchedVideoIds, [2]);
  } finally {
    tracker?.destroy();
    cleanupDbPath(dbPath);
  }
});

test('getVocabularySummary coalesces concurrent requests into one worker task', async () => {
  const dbPath = makeDbPath();
  let tracker: ImmersionTrackerService | null = null;
  let taskRuns = 0;
  let releaseTask: (() => void) | null = null;
  const seenKnownWords: Array<KnownWordSource | null> = [];
  const summary = {
    uniqueWords: 1,
    uniqueWordsWithoutNames: 1,
    uniqueKanji: 0,
    newThisWeek: 0,
    newThisWeekWithoutNames: 0,
    knownWordCount: null,
    totalWordsSeen: 1,
    knownWordsSeen: null,
  };

  try {
    const Ctor = await loadTrackerCtor();
    tracker = new Ctor(
      { dbPath },
      {
        runVocabularySummaryTask: async (_dbPath, knownWords) => {
          taskRuns += 1;
          seenKnownWords.push(knownWords);
          await new Promise<void>((resolve) => {
            releaseTask = resolve;
          });
          return summary;
        },
        destroyVocabularySummaryRunner: () => {},
      },
    );

    const knownWordsSnapshot = knownWordSource('猫');
    const first = tracker.getVocabularySummary(knownWordsSnapshot);
    const second = tracker.getVocabularySummary(knownWordsSnapshot);
    await waitForCondition(() => releaseTask !== null);
    let release = releaseTask as (() => void) | null;
    assert.ok(release);
    release();
    assert.deepEqual(await first, summary);
    assert.equal(await second, await first);
    assert.equal(taskRuns, 1);
    assert.deepEqual(seenKnownWords, [knownWordsSnapshot]);

    releaseTask = null;
    const third = tracker.getVocabularySummary(null);
    await waitForCondition(() => releaseTask !== null);
    release = releaseTask as (() => void) | null;
    assert.ok(release);
    release();
    assert.deepEqual(await third, summary);
    assert.equal(taskRuns, 2);
  } finally {
    tracker?.destroy();
    cleanupDbPath(dbPath);
  }
});

test('getVocabularySummary coalesces equivalent known-word snapshots by value', async () => {
  const dbPath = makeDbPath();
  let tracker: ImmersionTrackerService | null = null;
  let taskRuns = 0;
  const releases: Array<() => void> = [];

  try {
    const Ctor = await loadTrackerCtor();
    tracker = new Ctor(
      { dbPath },
      {
        runVocabularySummaryTask: async () => {
          taskRuns += 1;
          await new Promise<void>((resolve) => releases.push(resolve));
          return {
            uniqueWords: 2,
            uniqueWordsWithoutNames: 2,
            uniqueKanji: 2,
            newThisWeek: 0,
            newThisWeekWithoutNames: 0,
            knownWordCount: 2,
            totalWordsSeen: 2,
            knownWordsSeen: 2,
          };
        },
        destroyVocabularySummaryRunner: () => {},
      },
    );

    const first = tracker.getVocabularySummary(knownWordSource('猫', '犬'));
    const second = tracker.getVocabularySummary(knownWordSource('猫', '犬'));
    await waitForCondition(() => releases.length > 0);
    const observedTaskRuns = taskRuns;
    for (const release of releases) release();
    await Promise.all([first, second]);

    assert.equal(observedTaskRuns, 1);

    const third = tracker.getVocabularySummary(knownWordSource('猫', '犬'));
    await waitForCondition(() => releases.length === 2);
    releases[1]!();
    await third;
    assert.equal(taskRuns, 2, 'a settled snapshot must be evicted from the in-flight map');
  } finally {
    tracker?.destroy();
    cleanupDbPath(dbPath);
  }
});

test('getVocabularySummary keeps different known-word snapshots independent', async () => {
  const dbPath = makeDbPath();
  let tracker: ImmersionTrackerService | null = null;
  const releases: Array<() => void> = [];

  try {
    const Ctor = await loadTrackerCtor();
    tracker = new Ctor(
      { dbPath },
      {
        runVocabularySummaryTask: async (_dbPath, knownWords) => {
          await new Promise<void>((resolve) => releases.push(resolve));
          return {
            uniqueWords: 1,
            uniqueWordsWithoutNames: 1,
            uniqueKanji: 0,
            newThisWeek: 0,
            newThisWeekWithoutNames: 0,
            knownWordCount: knownWords ? 1 : null,
            totalWordsSeen: 1,
            knownWordsSeen: knownWords ? 1 : null,
          };
        },
        destroyVocabularySummaryRunner: () => {},
      },
    );

    const withoutKnownWords = tracker.getVocabularySummary(null);
    const withKnownWords = tracker.getVocabularySummary(knownWordSource('猫'));
    await waitForCondition(() => releases.length === 2);
    for (const release of releases) release();

    assert.equal((await withoutKnownWords).knownWordCount, null);
    assert.equal((await withKnownWords).knownWordCount, 1);
  } finally {
    tracker?.destroy();
    cleanupDbPath(dbPath);
  }
});

for (const provider of ['anilist', 'tmdb'] as const) {
  test(`${provider} reassignment keeps metadata and artwork on download failure, then replaces or clears both`, async () => {
    const dbPath = makeDbPath();
    const originalFetch = globalThis.fetch;
    let tracker: ImmersionTrackerService | null = null;
    try {
      const Ctor = await loadTrackerCtor();
      tracker = new Ctor({ dbPath });
      const { db } = tracker as unknown as { db: DatabaseSync };
      db.exec(`
        INSERT INTO imm_anime(anime_id, normalized_title_key, canonical_title, CREATED_DATE, LAST_UPDATE_DATE)
          VALUES (1, 'show', 'Show', 1000, 1000);
        INSERT INTO imm_videos(video_id, video_key, canonical_title, source_type, anime_id, duration_ms, CREATED_DATE, LAST_UPDATE_DATE)
          VALUES (1, 'local:/tmp/show.mkv', 'Show', 1, 1, 0, 1000, 1000);
      `);
      const tmdb = {
        tmdbId: 12,
        tmdbType: 'tv' as const,
        titleEnglish: 'Drama',
        titleNative: null,
        description: 'New description',
        episodesTotal: 10,
      };
      globalThis.fetch = async () => new Response(new Uint8Array([255, 216, 255, 1]));
      if (provider === 'anilist') {
        await tracker.reassignAnimeTmdb(1, { ...tmdb, posterUrl: 'https://image.tmdb.org/old' });
      } else {
        await tracker.reassignAnimeAnilist(1, {
          anilistId: 42,
          coverUrl: 'https://s4.anilist.co/old',
        });
      }
      assert.equal(await tracker.hasAnime(1), true);
      assert.equal(await tracker.hasAnime(999), false);
      const readMetadata = () =>
        db.prepare('SELECT * FROM imm_anime WHERE anime_id = 1').get() as {
          media_kind: string;
          anilist_id: number | null;
          tmdb_id: number | null;
        };
      const before = readMetadata();
      const oldArt = await tracker.getAnimeCoverArt(1);
      const snapshot = (value: unknown) =>
        JSON.stringify(value, (key, item: unknown) => (key === '_metadata' ? undefined : item));
      const reassign = (url: string | null) =>
        provider === 'anilist'
          ? tracker!.reassignAnimeAnilist(1, { anilistId: 99, coverUrl: url })
          : tracker!.reassignAnimeTmdb(1, { ...tmdb, posterUrl: url });
      const url =
        provider === 'anilist' ? 'https://s4.anilist.co/new' : 'https://image.tmdb.org/new';
      for (const failure of ['http', 'network', 'invalid', 'oversized']) {
        globalThis.fetch = async () => {
          if (failure === 'invalid')
            return new Response('not an image', { headers: { 'Content-Type': 'image/png' } });
          if (failure === 'oversized')
            return new Response(new Uint8Array([255, 216, 255]), {
              headers: { 'Content-Length': '15000000' },
            });
          if (failure === 'network') throw new Error('offline');
          return new Response(null, { status: 503 });
        };
        await assert.rejects(reassign(url));
        assert.equal(snapshot(readMetadata()), snapshot(before));
        assert.equal(snapshot(await tracker.getAnimeCoverArt(1)), snapshot(oldArt));
      }
      globalThis.fetch = async () => new Response(new Uint8Array([255, 216, 255, 9]));
      if (provider === 'anilist') {
        // Retained sessions without lifetime summaries exercise the bootstrap
        // inside the reassignment transaction.
        db.exec(`INSERT INTO imm_sessions(session_uuid, video_id, started_at_ms, ended_at_ms,
          status, active_watched_ms, CREATED_DATE, LAST_UPDATE_DATE)
          VALUES ('retained-session', 1, '1000', '2000', 2, 1000, 1000, 2000)`);
      }
      await reassign(url);
      const detail = readMetadata();
      assert.equal(detail.media_kind, provider === 'anilist' ? 'anime' : 'live_action');
      assert.equal(detail.anilist_id, provider === 'anilist' ? 99 : null);
      assert.equal(detail.tmdb_id, provider === 'tmdb' ? 12 : null);
      if (provider === 'anilist') {
        assert.equal((await tracker.getAnimeDetail(1))?.totalActiveMs, 1000);
      }
      assert.deepEqual(
        new Uint8Array((await tracker.getAnimeCoverArt(1))!.coverBlob!),
        new Uint8Array([255, 216, 255, 9]),
      );
      await reassign(null);
      assert.equal(await tracker.getAnimeCoverArt(1), null);
      assert.equal(readMetadata().media_kind, detail.media_kind);
    } finally {
      globalThis.fetch = originalFetch;
      tracker?.destroy();
      cleanupDbPath(dbPath);
    }
  });
}

test('a busy writer preserves each episode and its events through title and playlist changes', async () => {
  const dbPath = makeDbPath();
  const Tracker = await loadTrackerCtor();
  const tracker = new Tracker({ dbPath });
  const writer = new Database(dbPath);
  try {
    writer.exec('BEGIN IMMEDIATE');
    const before = performance.now();
    tracker.handleMediaChange('/first.mkv', 'First');
    tracker.recordLookup(true);
    tracker.recordSubtitleLine('first line', 0, 1);
    tracker.recordYomitanLookup();
    tracker.recordPauseState(true);
    tracker.recordCardsMined(2);
    tracker.handleMediaChange('/first.mkv', 'New title');
    tracker.handleMediaChange('/second.mkv', 'Second');
    assert.ok(performance.now() - before < 500, 'main thread waited for the busy timeout');
    await new Promise((resolve) => setTimeout(resolve, 150));
    assert.equal(writer.prepare('SELECT 1 FROM imm_sessions').get(), undefined);
    writer.exec('ROLLBACK');
    await waitForCondition(() => !!writer.prepare('SELECT 1 FROM imm_sessions').get());
    tracker.handleMediaChange('/second.mkv', 'Second');
    assert.deepEqual(
      writer
        .prepare(
          `SELECT canonical_title, lines_seen,cards_mined,lookup_hits,yomitan_lookup_count,pause_count
        FROM imm_sessions JOIN imm_videos USING(video_id) WHERE status<>1`,
        )
        .all(),
      [
        {
          canonical_title: 'New title',
          lines_seen: 1,
          cards_mined: 2,
          lookup_hits: 1,
          yomitan_lookup_count: 1,
          pause_count: 1,
        },
      ],
    );
    assert.ok(writer.prepare('SELECT 1 FROM imm_subtitle_lines WHERE video_id=1').get());
    assert.deepEqual(
      writer
        .prepare(
          'SELECT source_path FROM imm_videos JOIN imm_sessions USING(video_id) WHERE status=1',
        )
        .all(),
      [{ source_path: '/second.mkv' }],
    );
    tracker.handleMediaChange(null, null);
    assert.ok(
      writer
        .prepare('SELECT 1 FROM imm_sessions WHERE status<>1 AND ended_at_ms IS NOT NULL')
        .get(),
    );
    writer.exec('BEGIN IMMEDIATE');
    tracker.handleMediaChange('/cancelled.mkv', 'Cancelled');
    tracker.handleMediaChange(null, null);
    writer.exec('ROLLBACK');
    await new Promise((resolve) => setTimeout(resolve, 150));
    assert.equal(writer.prepare('SELECT 1 FROM imm_sessions WHERE status=1').get(), undefined);
  } finally {
    writer.close();
    tracker.destroy();
    cleanupDbPath(dbPath);
  }
});

test('lookup-only telemetry flushes when delete maintenance releases the write lock', async () => {
  const dbPath = makeDbPath();
  const Tracker = await loadTrackerCtor();
  const tracker = new Tracker(
    { dbPath, policy: { flushIntervalMs: 50 } },
    {
      runDeleteMaintenanceTask: async () => {
        tracker.recordLookup(true);
      },
    },
  );
  const reader = new Database(dbPath);
  try {
    tracker.handleMediaChange('/old.mkv', 'Old');
    tracker.handleMediaChange('/active.mkv', 'Active');
    const row = reader.prepare('SELECT session_id FROM imm_sessions WHERE status<>1').get() as {
      session_id: number;
    };
    await waitForCondition(
      () =>
        !!reader
          .prepare(
            'SELECT 1 FROM imm_session_telemetry t JOIN imm_sessions s USING(session_id) WHERE s.status=1',
          )
          .get(),
    );
    await tracker.deleteSession(row.session_id);
    await waitForCondition(
      () =>
        !!reader
          .prepare(
            'SELECT 1 FROM imm_session_telemetry t JOIN imm_sessions s USING(session_id) WHERE s.status=1 AND t.lookup_count=1 AND t.lookup_hits=1',
          )
          .get(),
    );
    tracker.handleMediaChange(null, null);
    assert.ok(
      reader.prepare('SELECT 1 FROM imm_sessions WHERE lookup_count=1 AND lookup_hits=1').get(),
    );
  } finally {
    reader.close();
    tracker.destroy();
    cleanupDbPath(dbPath);
  }
});

test('ending a session and editing the library during a write lock neither blocks nor drops writes', async () => {
  const dbPath = makeDbPath();
  const Tracker = await loadTrackerCtor();
  const tracker = new Tracker({ dbPath });
  const writer = new Database(dbPath);
  try {
    tracker.handleMediaChange('/episode.mkv', 'Episode');
    const peer = new Tracker({ dbPath });
    peer.destroy();
    assert.ok(
      writer.prepare('SELECT 1 FROM imm_sessions WHERE status=1').get(),
      'a second tracker finalized live playback',
    );
    writer.exec('BEGIN IMMEDIATE');
    const before = performance.now();
    const edit = tracker.setVideoWatched(1, true);
    tracker.recordCardsMined(3);
    tracker.recordSubtitleLine('save this line', 1, 2);
    tracker.handleMediaChange(null, null);
    assert.ok(performance.now() - before < 500);
    assert.throws(() => new Tracker({ dbPath }), /busy|locked/i);
    assert.ok(performance.now() - before < 500);
    await new Promise((resolve) => setTimeout(resolve, 150));
    assert.ok(writer.prepare('SELECT 1 FROM imm_sessions WHERE status=1').get());
    writer.exec('ROLLBACK');
    await edit;
    await waitForCondition(
      () => !!writer.prepare('SELECT 1 FROM imm_sessions WHERE status<>1').get(),
    );
    assert.ok(writer.prepare('SELECT 1 FROM imm_videos WHERE watched=1').get());
    assert.ok(
      writer.prepare('SELECT 1 FROM imm_sessions WHERE cards_mined=3 AND lines_seen=1').get(),
    );
    assert.ok(writer.prepare('SELECT 1 FROM imm_subtitle_lines WHERE video_id=1').get());
    assert.ok(writer.prepare('SELECT 1 FROM imm_lifetime_global WHERE total_sessions=1').get());
    tracker.handleMediaChange('/next.mkv', 'Next');
    assert.ok(writer.prepare('SELECT 1 FROM imm_sessions WHERE status=1').get());
  } finally {
    writer.close();
    tracker.destroy();
    cleanupDbPath(dbPath);
  }
});

test('locked shutdown recovers active and provisional sessions exactly once, including a replay after commit', async () => {
  const dbPath = makeDbPath();
  const Tracker = await loadTrackerCtor();
  let tracker = new Tracker({ dbPath });
  const writer = new Database(dbPath);
  try {
    tracker.handleMediaChange('/started.mkv', 'Started');
    writer.exec('BEGIN IMMEDIATE');
    tracker.recordCardsMined(2);
    tracker.handleMediaChange('/waiting.mkv', 'Waiting');
    tracker.recordSubtitleLine('waiting', 1, 2);
    tracker.recordLookup(true);
    tracker.destroy();
    const dir = dbPath + '.pending';
    const file = path.join(dir, fs.readdirSync(dir)[0]!);
    const saved = fs.readFileSync(file);
    writer.exec('ROLLBACK');
    tracker = new Tracker({ dbPath });
    assert.equal(fs.existsSync(file), false);
    tracker.destroy();
    fs.writeFileSync(file, saved);
    tracker = new Tracker({ dbPath });
    assert.deepEqual(
      writer
        .prepare(
          'SELECT cards_mined,lines_seen,lookup_hits FROM imm_sessions WHERE status<>1 ORDER BY session_id',
        )
        .all(),
      [
        { cards_mined: 2, lines_seen: 0, lookup_hits: 0 },
        { cards_mined: 0, lines_seen: 1, lookup_hits: 1 },
      ],
    );
    assert.deepEqual(writer.prepare('SELECT count(*) AS n FROM imm_subtitle_lines').all(), [
      { n: 1 },
    ]);
    assert.ok(writer.prepare('SELECT 1 FROM imm_lifetime_global WHERE total_sessions=2').get());
    assert.equal(
      writer.prepare("SELECT 1 FROM imm_rollup_state WHERE state_key LIKE 'active_owner:%'").get(),
      undefined,
    );
  } finally {
    writer.close();
    tracker.destroy();
    cleanupDbPath(dbPath);
  }
});

test('a lock arriving during a cover download delays the write without breaking subsequent dashboard edits', async () => {
  const dbPath = makeDbPath();
  const Tracker = await loadTrackerCtor();
  const tracker = new Tracker({ dbPath });
  const db = new Database(dbPath);
  const original = globalThis.fetch;
  try {
    db.exec(
      "INSERT INTO imm_videos(video_id,video_key,canonical_title,source_type,duration_ms) VALUES(1,'local:/episode','Episode',1,0)",
    );
    upsertCoverArt(db, 1, {
      anilistId: 1,
      coverUrl: 'https://s4.anilist.co/cover.jpg',
      coverBlob: null,
      titleRomaji: null,
      titleEnglish: null,
      episodesTotal: null,
    });
    tracker.setCoverArtFetcher(
      createCoverArtFetcher({ acquire: async () => {}, recordResponse: () => {} }, console),
    );
    globalThis.fetch = (async () => {
      db.exec('BEGIN IMMEDIATE');
      setTimeout(() => db.exec('ROLLBACK'), 100);
      return new Response(new Uint8Array([255, 216, 255]));
    }) as typeof fetch;
    assert.equal(await tracker.ensureCoverArt(1), true);
    await tracker.setVideoWatched(1, true);
    await tracker.replaceStatsExcludedWords([]);
    assert.ok(db.prepare('SELECT 1 FROM imm_videos WHERE watched=1').get());
  } finally {
    globalThis.fetch = original;
    db.close();
    tracker.destroy();
    cleanupDbPath(dbPath);
  }
});

test('delete waits for a writer and checks live session ownership after expanding video targets', async () => {
  const dbPath = makeDbPath();
  const Tracker = await loadTrackerCtor();
  const deps = {
    runDeleteMaintenanceTask: async (...args: Parameters<typeof executeDeleteMaintenanceTask>) =>
      executeDeleteMaintenanceTask(...args),
  };
  const tracker = new Tracker({ dbPath }, deps);
  const db = new Database(dbPath);
  let peer: ImmersionTrackerService | undefined;
  try {
    tracker.handleMediaChange('/old.mkv', 'Old');
    tracker.handleMediaChange('/live.mkv', 'Live');
    peer = new Tracker({ dbPath }, deps);
    tracker.handleMediaChange('/unused.mkv', 'Unused');
    tracker.handleMediaChange('/live.mkv', 'Live');
    await Promise.all([
      assert.rejects(peer.deleteVideo(2), /playing in another tracker/),
      peer.deleteVideo(3),
    ]);
    assert.equal(db.prepare('SELECT 1 FROM imm_videos WHERE video_id=3').get(), undefined);
    await assert.rejects(peer.deleteSession(4), /playing in another tracker/);
    db.exec('BEGIN IMMEDIATE');
    tracker.recordCardsMined(3);
    const deletion = tracker.deleteSession(1);
    await new Promise((resolve) => setTimeout(resolve, 75));
    db.exec('ROLLBACK');
    await deletion;
    tracker.handleMediaChange(null, null);
    assert.deepEqual(db.prepare('SELECT session_id,cards_mined FROM imm_sessions').all(), [
      { session_id: 2, cards_mined: 0 },
      { session_id: 4, cards_mined: 3 },
    ]);
  } finally {
    peer?.destroy();
    db.close();
    tracker.destroy();
    cleanupDbPath(dbPath);
  }
});

test('an external session deletion cannot block later episodes', async () => {
  const dbPath = makeDbPath();
  const Tracker = await loadTrackerCtor();
  const tracker = new Tracker({ dbPath });
  const db = new Database(dbPath);
  try {
    tracker.handleMediaChange('/gone.mkv', 'Gone');
    db.exec('PRAGMA foreign_keys=ON; DELETE FROM imm_sessions');
    tracker.handleMediaTitleUpdate('New title');
    assert.equal((tracker as unknown as { flushScheduled: boolean }).flushScheduled, false);
    tracker.recordCardsMined(3);
    tracker.handleMediaChange('/after.mkv', 'After');
    tracker.recordCardsMined(2);
    tracker.handleMediaChange(null, null);
    assert.deepEqual(db.prepare('SELECT cards_mined FROM imm_sessions').all(), [
      { cards_mined: 2 },
    ]);
  } finally {
    db.close();
    tracker.destroy();
    cleanupDbPath(dbPath);
  }
});

test('shutdown drains an ended session if the writer was released before the retry timer', async () => {
  const dbPath = makeDbPath();
  const Tracker = await loadTrackerCtor();
  const tracker = new Tracker({ dbPath });
  const db = new Database(dbPath);
  try {
    tracker.handleMediaChange('/finished.mkv', 'Finished');
    db.exec('BEGIN IMMEDIATE');
    tracker.recordCardsMined(2);
    tracker.handleMediaChange(null, null);
    db.exec('ROLLBACK');
    tracker.destroy();
    assert.ok(db.prepare('SELECT 1 FROM imm_sessions WHERE status=2 AND cards_mined=2').get());
    assert.equal(fs.existsSync(dbPath + '.pending'), false);
  } finally {
    db.close();
    tracker.destroy();
    cleanupDbPath(dbPath);
  }
});

test('a local episode ending before title parsing still contributes cards and vocabulary', async () => {
  const dbPath = makeDbPath();
  const Tracker = await loadTrackerCtor();
  const tracker = new Tracker({ dbPath });
  const db = new Database(dbPath);
  try {
    tracker.handleMediaChange('/tmp/Little Witch Academia S02E05.mkv', 'Episode 5');
    const linked = waitForPendingAnimeMetadata(tracker);
    tracker.recordSubtitleLine('猫', 0, 1, [
      makeMergedToken({
        surface: '猫',
        headword: '猫',
        reading: 'ねこ',
        partOfSpeech: PartOfSpeech.noun,
        pos1: '名詞',
        pos2: '一般',
      }),
    ]);
    tracker.recordCardsMined(3);
    tracker.handleMediaChange(null, null);
    await linked;
    assert.deepEqual(db.prepare('SELECT total_cards FROM imm_lifetime_anime').all(), [
      { total_cards: 3 },
    ]);
    assert.equal((await tracker.getAnimeWords(1)).length, 1);
    assert.equal((await tracker.getWordAnimeAppearances(1)).length, 1);
  } finally {
    tracker.destroy();
    db.close();
    cleanupDbPath(dbPath);
  }
});

test('buffered playback finishing after a later session refreshes trends and counts one active day', async () => {
  const dbPath = makeDbPath();
  const Tracker = await loadTrackerCtor();
  const tracker = new Tracker({ dbPath });
  const other = new Tracker({ dbPath });
  const db = new Database(dbPath);
  const previous = globalThis.__subminerTestNowMs;
  try {
    globalThis.__subminerTestNowMs = Date.UTC(2026, 0, 12, 12);
    db.exec('BEGIN IMMEDIATE');
    tracker.handleMediaChange('/earlier.mkv', 'Earlier');
    tracker.recordCardsMined(5);
    tracker.handleMediaChange(null, null);
    db.exec('ROLLBACK');
    globalThis.__subminerTestNowMs += 60000;
    other.handleMediaChange('/later.mkv', 'Later');
    other.recordCardsMined(2);
    other.handleMediaChange(null, null);
    db.exec(
      "INSERT OR REPLACE INTO imm_rollup_state(state_key,state_value) VALUES('last_rollup_sample_ms','9999999999999')",
    );
    await waitForCondition(
      () => !!db.prepare('SELECT 1 FROM imm_lifetime_global WHERE total_sessions=2').get(),
      3000,
    );
    assert.ok(
      db.prepare('SELECT 1 FROM imm_lifetime_global WHERE active_days=1 AND total_cards=7').get(),
    );
    assert.deepEqual(db.prepare('SELECT SUM(total_cards) AS cards FROM imm_daily_rollups').all(), [
      { cards: 7 },
    ]);
    assert.deepEqual(
      db.prepare('SELECT SUM(total_cards) AS cards FROM imm_monthly_rollups').all(),
      [{ cards: 7 }],
    );
  } finally {
    globalThis.__subminerTestNowMs = previous;
    db.close();
    tracker.destroy();
    other.destroy();
    cleanupDbPath(dbPath);
  }
});

test('sync remembers expired sessions and keeps monthly history after daily retention', async () => {
  const dbPath = makeDbPath();
  const peerPath = dbPath + '.peer';
  const Tracker = await loadTrackerCtor();
  const previous = globalThis.__subminerTestNowMs;
  const day = 86400000;
  const jan5 = Date.UTC(2026, 0, 5, 12);
  const db = new Database(dbPath);
  const play = (file: string, at: number, cards: number) => {
    globalThis.__subminerTestNowMs = at;
    const tracker = new Tracker({ dbPath: file });
    try {
      tracker.handleMediaChange('/same.mkv', 'Same');
      tracker.recordCardsMined(cards);
      tracker.handleMediaChange(null, null);
    } finally {
      tracker.destroy();
    }
  };
  const expire = (file: DatabaseSync, now: number) => {
    file.exec('PRAGMA foreign_keys=ON');
    pruneRawRetention(file, now, {
      eventsRetentionMs: Infinity,
      telemetryRetentionMs: Infinity,
      sessionsRetentionMs: day,
    });
  };
  try {
    play(peerPath, jan5, 3);
    new Tracker({ dbPath }).destroy();
    for (let i = 0; i < 3; i++) {
      assert.equal(mergeSnapshotIntoDb(dbPath, peerPath).sessionsMerged, i === 0 ? 1 : 0);
      expire(db, jan5 + 2 * day);
      for (const table of ['imm_lifetime_global', 'imm_daily_rollups', 'imm_monthly_rollups']) {
        assert.deepEqual(db.prepare('SELECT total_sessions,total_cards FROM ' + table).all(), [
          { total_sessions: 1, total_cards: 3 },
        ]);
      }
    }
    play(dbPath, jan5 + 15 * day, 5);
    expire(db, jan5 + 20 * day);
    pruneRollupRetention(db, jan5 + 35 * day, {
      dailyRollupRetentionMs: 30 * day,
      monthlyRollupRetentionMs: 365 * day,
    });
    runRollupMaintenance(db, true);
    assert.deepEqual(db.prepare('SELECT total_cards FROM imm_daily_rollups').all(), [
      { total_cards: 5 },
    ]);
    assert.deepEqual(db.prepare('SELECT total_cards FROM imm_monthly_rollups').all(), [
      { total_cards: 8 },
    ]);
    pruneRollupRetention(db, jan5 + 60 * day, {
      dailyRollupRetentionMs: 30 * day,
      monthlyRollupRetentionMs: 365 * day,
    });
    play(peerPath, jan5 + 12 * day, 2);
    const peer = new Database(peerPath);
    try {
      expire(peer, jan5 + 60 * day);
    } finally {
      peer.close();
    }
    // January 5 is already folded locally. January 17 is a different
    // session, even though it falls before the same monthly cutoff.
    assert.equal(mergeSnapshotIntoDb(dbPath, peerPath).dailyRollupsCopied, 1);
    assert.deepEqual(db.prepare('SELECT total_cards FROM imm_daily_rollups').all(), [
      { total_cards: 2 },
    ]);
    pruneRollupRetention(db, jan5 + 60 * day, {
      dailyRollupRetentionMs: 30 * day,
      monthlyRollupRetentionMs: 365 * day,
    });
    assert.equal(mergeSnapshotIntoDb(dbPath, peerPath).dailyRollupsCopied, 0);
    runRollupMaintenance(db, true);
    assert.deepEqual(db.prepare('SELECT total_cards FROM imm_daily_rollups').all(), []);
    assert.deepEqual(
      db.prepare('SELECT total_cards,total_sessions FROM imm_monthly_rollups').all(),
      [{ total_cards: 10, total_sessions: 3 }],
    );
  } finally {
    globalThis.__subminerTestNowMs = previous;
    db.close();
    cleanupDbPath(dbPath);
  }
});

test('startup schedules a timezone rebuild outside the tracker and leaves cleanup idle', async () => {
  const dbPath = makeDbPath();
  const Tracker = await loadTrackerCtor();
  const db = new Database(dbPath);
  let tracker: ImmersionTrackerService | undefined;
  try {
    new Tracker({ dbPath }).destroy();
    db.exec(`UPDATE imm_rollup_state SET state_value='Previous/Zone' WHERE state_key='rollup_timezone';
    INSERT OR REPLACE INTO imm_rollup_state VALUES('v29_lookup_cleanup_pending','1')`);
    const pending = () =>
      Boolean(
        db
          .prepare(
            "SELECT 1 FROM imm_rollup_state WHERE state_key='rollup_timezone' AND state_value='Previous/Zone'",
          )
          .get(),
      );
    // Playback can start before the scheduled child and quit with mpv.
    // Its finalized totals must be visible even before the next idle run.
    tracker = new Tracker({ dbPath });
    tracker.handleMediaChange('/same.mkv', 'Same');
    tracker.recordCardsMined(3);
    tracker.destroy();
    assert.ok(pending());
    const checkTotals = () => {
      for (const table of ['imm_daily_rollups', 'imm_monthly_rollups']) {
        assert.deepEqual(db.prepare(`SELECT total_sessions,total_cards FROM ${table}`).all(), [
          { total_sessions: 1, total_cards: 3 },
        ]);
      }
    };
    checkTotals();
    tracker = new Tracker({ dbPath });
    await waitForCondition(() => !pending(), 4500);
    checkTotals();
    assert.ok(
      db
        .prepare(
          "SELECT 1 FROM imm_rollup_state WHERE state_key='v29_lookup_cleanup_pending' AND state_value='1'",
        )
        .get(),
    );
  } finally {
    tracker?.destroy();
    db.close();
    cleanupDbPath(dbPath);
  }
});

test('monthly totals retain earlier days after the underlying sessions expire', async () => {
  const dbPath = makeDbPath();
  const Tracker = await loadTrackerCtor();
  const tracker = new Tracker({ dbPath });
  const db = new Database(dbPath);
  const previous = globalThis.__subminerTestNowMs;
  try {
    globalThis.__subminerTestNowMs = Date.UTC(2026, 0, 5, 12);
    tracker.handleMediaChange('/same.mkv', 'Same');
    tracker.recordCardsMined(3);
    tracker.handleMediaChange(null, null);
    db.exec('PRAGMA foreign_keys=ON');
    pruneRawRetention(db, trackerNowMs() + 1000, {
      eventsRetentionMs: Infinity,
      telemetryRetentionMs: Infinity,
      sessionsRetentionMs: 500,
    });
    assert.equal(db.prepare('SELECT 1 FROM imm_sessions').get(), undefined);
    globalThis.__subminerTestNowMs = Date.UTC(2026, 0, 5, 13);
    tracker.handleMediaChange('/same.mkv', 'Same');
    tracker.recordCardsMined(2);
    tracker.handleMediaChange(null, null);
    runRollupMaintenance(db);
    runRollupMaintenance(db);
    assert.ok(db.prepare('SELECT 1 FROM imm_lifetime_global WHERE active_days=1').get());
    assert.deepEqual(db.prepare('SELECT total_sessions,total_cards FROM imm_daily_rollups').all(), [
      { total_sessions: 2, total_cards: 5 },
    ]);
    globalThis.__subminerTestNowMs = Date.UTC(2026, 0, 12, 12);
    tracker.handleMediaChange('/same.mkv', 'Same');
    tracker.recordCardsMined(5);
    tracker.handleMediaChange(null, null);
    assert.deepEqual(
      db.prepare('SELECT total_sessions,total_cards FROM imm_monthly_rollups').all(),
      [{ total_sessions: 3, total_cards: 10 }],
    );
    const peerPath = dbPath + '.peer';
    new Tracker({ dbPath: peerPath }).destroy();
    assert.equal(mergeSnapshotIntoDb(peerPath, dbPath).dailyRollupsCopied, 1);
    assert.equal(mergeSnapshotIntoDb(peerPath, dbPath).dailyRollupsCopied, 0);
    const peer = new Database(peerPath);
    try {
      assert.deepEqual(
        peer.prepare('SELECT total_sessions,total_cards FROM imm_monthly_rollups').all(),
        [{ total_sessions: 3, total_cards: 10 }],
      );
      assert.ok(peer.prepare('SELECT 1 FROM imm_lifetime_global WHERE active_days=2').get());
    } finally {
      peer.close();
    }
  } finally {
    globalThis.__subminerTestNowMs = previous;
    tracker.destroy();
    db.close();
    cleanupDbPath(dbPath);
  }
});

test('recovery isolates invalid entries, restores library links and includes pending activity in a snapshot', async () => {
  const dbPath = makeDbPath();
  const Tracker = await loadTrackerCtor();
  let tracker = new Tracker({ dbPath });
  const db = new Database(dbPath);
  try {
    db.exec("INSERT INTO home_folders(path) VALUES('/private/home-index')");
    db.exec('BEGIN IMMEDIATE');
    tracker.handleMediaChange('/tmp/Little Witch Academia S02E05.mkv', 'Episode 5');
    await tracker.markActiveVideoWatched();
    tracker.recordSubtitleLine('猫', 0, 1, [
      makeMergedToken({
        surface: '猫',
        headword: '猫',
        reading: 'ねこ',
        partOfSpeech: PartOfSpeech.noun,
        pos1: '名詞',
        pos2: '一般',
      }),
    ]);
    tracker.recordCardsMined(4);
    tracker.destroy();
    db.exec('ROLLBACK');
    const dir = dbPath + '.pending';
    const file = path.join(dir, fs.readdirSync(dir)[0]!);
    const snapshot = dbPath + '.snapshot';
    createDbSnapshot(dbPath, snapshot);
    const copy = new Database(snapshot);
    try {
      assert.ok(copy.prepare('SELECT 1 FROM imm_sessions WHERE status=2 AND cards_mined=4').get());
      assert.ok(!copy.prepare("SELECT 1 FROM sqlite_master WHERE name='home_folders'").get());
      assert.ok(db.prepare("SELECT 1 FROM home_folders WHERE path='/private/home-index'").get());
      const [pending] = JSON.parse(fs.readFileSync(file, 'utf8'));
      assert.ok(
        copy
          .prepare('SELECT 1 FROM imm_videos WHERE watched=1 AND watched_updated_at_ms=?')
          .get(pending.watchedAtMs),
      );
      assert.ok(fs.existsSync(file));
      assert.equal(db.prepare('SELECT 1 FROM imm_sessions').get(), undefined);
    } finally {
      copy.close();
    }
    const peer = dbPath + '.peer';
    new Tracker({ dbPath: peer }).destroy();
    mergeSnapshotIntoDb(peer, snapshot);
    const [good] = JSON.parse(fs.readFileSync(file, 'utf8'));
    const line = good.writes.find((row: { kind: string }) => row.kind === 'subtitleLine');
    assert.ok(line?.wordOccurrences.length);
    // As saved by a version before schema 31.
    for (const word of line.wordOccurrences) {
      delete word.headwordReading;
      delete word.isName;
    }
    const bad = { ...good, uuid: 'invalid', writes: [{ kind: 'telemetry', sessionId: 0 }] };
    fs.writeFileSync(
      file,
      JSON.stringify([
        bad,
        { ...good, uuid: 'bad-index', writes: [{ ...line, lineIndex: 'bad' }] },
        { ...good, uuid: 'bad-segment', writes: [{ ...line, segmentStartMs: 'x' }] },
        {
          ...good,
          uuid: 'bad-rank',
          writes: [
            { ...line, wordOccurrences: [{ ...line.wordOccurrences[0], frequencyRank: 'x' }] },
          ],
        },
        ...['word', 'headword', 'reading', 'partOfSpeech', 'pos1', 'pos2', 'pos3'].map((field) => ({
          ...good,
          uuid: 'bad-' + field,
          writes: [{ ...line, wordOccurrences: [{ ...line.wordOccurrences[0], [field]: true }] }],
        })),
        {
          ...good,
          uuid: 'bad-kanji',
          writes: [{ ...line, kanjiOccurrences: [{ kanji: true, occurrenceCount: 1 }] }],
        },
        {
          ...good,
          uuid: 'bad-payload',
          writes: [{ kind: 'event', sessionId: 0, eventType: 9, sampleMs: 1, payloadJson: true }],
        },
        { ...good, uuid: 'bad-jellyfin', jellyfin: true },
        { ...good, uuid: 'bad-count', state: { ...good.state, totalWatchedMs: 'bad' } },
        { ...good, uuid: 'bad-duration', durationMs: 'bad' },
        { ...good, uuid: 'bad-event', writes: [{ kind: 'bogus', sessionId: 0 }] },
        good,
      ]),
    );
    db.exec(
      "INSERT OR REPLACE INTO imm_rollup_state(state_key,state_value) VALUES('last_rollup_sample_ms','9999999999999')",
    );
    tracker = new Tracker({ dbPath });
    assert.ok(fs.existsSync(file + '.bad'));
    assert.ok(db.prepare('SELECT 1 FROM imm_daily_rollups WHERE total_cards=4').get());
    assert.ok(db.prepare('SELECT 1 FROM imm_monthly_rollups WHERE total_cards=4').get());
    await waitForCondition(
      () => !!db.prepare('SELECT 1 FROM imm_videos WHERE anime_id IS NOT NULL').get(),
      4000,
    );
    assert.equal((await tracker.getAnimeLibrary()).length, 1);
    assert.equal((await tracker.getAnimeWords(1)).length, 1);
    tracker.destroy();
    createDbSnapshot(dbPath, snapshot + '.linked');
    mergeSnapshotIntoDb(peer, snapshot + '.linked');
    mergeSnapshotIntoDb(peer, snapshot + '.linked');
    const peerDb = new Database(peer);
    try {
      assert.ok(
        peerDb.prepare('SELECT 1 FROM imm_subtitle_lines WHERE anime_id IS NOT NULL').get(),
      );
      assert.deepEqual(
        peerDb
          .prepare(
            'SELECT parsed_episode, total_cards FROM imm_videos JOIN imm_lifetime_anime USING(anime_id)',
          )
          .all(),
        [{ parsed_episode: 5, total_cards: 4 }],
      );
    } finally {
      peerDb.close();
    }
    tracker = new Tracker({ dbPath });
    assert.deepEqual(
      db.prepare('SELECT total_sessions,total_cards FROM imm_lifetime_global').all(),
      [{ total_sessions: 1, total_cards: 4 }],
    );
  } finally {
    db.close();
    tracker.destroy();
    cleanupDbPath(dbPath);
  }
});

test('tracker releases resources if backfill fails during startup', async () => {
  const dbPath = makeDbPath();
  const Tracker = await loadTrackerCtor();
  new Tracker({ dbPath }).destroy();
  const db = new Database(dbPath);
  try {
    db.exec(
      "UPDATE imm_rollup_state SET state_value='0' WHERE state_key='lexical_daily_rollups_version'",
    );
    let cleaned = false;
    assert.throws(
      () =>
        new Tracker(
          { dbPath },
          {
            runLexicalRollupBackfillTask: () => {
              throw new Error('backfill startup failure');
            },
            destroyLexicalRollupBackfillRunner: () => {
              cleaned = true;
            },
          },
        ),
      /backfill startup failure/,
    );
    assert.ok(cleaned);
    db.exec('BEGIN IMMEDIATE; ROLLBACK');
  } finally {
    db.close();
    cleanupDbPath(dbPath);
  }
});

for (const started of [false, true]) {
  test(`recovery notices a shutdown published during reconciliation with a ${started ? 'persisted' : 'buffered'} session`, async () => {
    const dbPath = makeDbPath();
    const Tracker = await loadTrackerCtor();
    const tracker = new Tracker({ dbPath });
    const db = new Database(dbPath);
    try {
      if (!started) db.exec('BEGIN IMMEDIATE');
      tracker.handleMediaChange('/tmp/race.mkv', 'Race');
      if (started) db.exec('BEGIN IMMEDIATE');
      tracker.recordCardsMined(7);
      // Pause precisely between the initial directory listing and BEGIN.
      let first = true;
      const recovering: DatabaseSync = {
        prepare: (sql) => db.prepare(sql),
        close: () => db.close(),
        exec(sql) {
          if (first && sql === 'BEGIN IMMEDIATE') {
            first = false;
            tracker.destroy();
            db.exec('ROLLBACK');
          }
          return db.exec(sql);
        },
      };
      recoverPlayback(dbPath, recovering);
      assert.deepEqual(db.prepare('SELECT status,cards_mined FROM imm_sessions').all(), [
        { status: 2, cards_mined: 7 },
      ]);
      assert.deepEqual(db.prepare('SELECT total_cards FROM imm_lifetime_global').all(), [
        { total_cards: 7 },
      ]);
    } finally {
      tracker.destroy();
      db.close();
      cleanupDbPath(dbPath);
    }
  });
}

test('locked shutdown preserves authoritative Jellyfin metadata without storing stream credentials', async () => {
  const dbPath = makeDbPath();
  const Tracker = await loadTrackerCtor();
  let tracker = new Tracker({ dbPath });
  const db = new Database(dbPath);
  const mediaPath = 'https://jellyfin.test/Videos/123/stream?api_key=private-token';
  try {
    db.exec('BEGIN IMMEDIATE');
    tracker.recordJellyfinPlaybackMetadata({
      mediaPath,
      itemId: '123',
      displayTitle: 'Real Series S03E04',
      itemTitle: 'The Episode',
      seriesTitle: 'Real Series',
      seasonNumber: 3,
      episodeNumber: 4,
    });
    tracker.handleMediaChange(mediaPath, 'Wrong Title - 09');
    tracker.handleMediaTitleUpdate('Stale Title - 10');
    tracker.recordCardsMined(3);
    tracker.destroy();
    db.exec('ROLLBACK');
    const dir = dbPath + '.pending';
    assert.doesNotMatch(
      fs.readFileSync(path.join(dir, fs.readdirSync(dir)[0]!), 'utf8'),
      /private-token/,
    );
    tracker = new Tracker({ dbPath });
    assert.deepEqual(
      db
        .prepare(
          'SELECT parsed_title,parsed_season,parsed_episode,parser_source,total_cards FROM imm_videos JOIN imm_lifetime_anime USING(anime_id)',
        )
        .all(),
      [
        {
          parsed_title: 'Real Series',
          parsed_season: 3,
          parsed_episode: 4,
          parser_source: 'jellyfin',
          total_cards: 3,
        },
      ],
    );
  } finally {
    tracker.destroy();
    db.close();
    cleanupDbPath(dbPath);
  }
});

test('subtitle cleanup waits until a buffered episode is persisted', async () => {
  const dbPath = makeDbPath();
  const Tracker = await loadTrackerCtor();
  const tracker = new Tracker({ dbPath });
  const db = new Database(dbPath);
  try {
    db.exec('BEGIN IMMEDIATE');
    tracker.handleMediaChange('/tmp/karaoke.mkv', 'Karaoke');
    for (let n = 0; n < 12; n++) tracker.recordSubtitleLine('飛び上がる', n * 0.04, (n + 1) * 0.04);
    tracker.handleMediaChange(null, null);
    const cleanup = tracker.cleanupDuplicateSubtitleLines();
    db.exec('ROLLBACK');
    assert.equal((await cleanup).removedLines, 11);
  } finally {
    tracker.destroy();
    db.close();
    cleanupDbPath(dbPath);
  }
});

test('a second delete waits for local playback to finish during maintenance', async () => {
  const dbPath = makeDbPath();
  const Tracker = await loadTrackerCtor();
  let release = () => {};
  const gate = new Promise<void>((resolve) => {
    release = resolve;
  });
  let busy = false;
  const tracker = new Tracker(
    { dbPath },
    {
      runDeleteMaintenanceTask: async (file, task) => {
        busy = true;
        await gate;
        executeDeleteMaintenanceTask(file, task);
      },
    },
  );
  const db = new Database(dbPath);
  try {
    tracker.handleMediaChange('/tmp/playing.mkv', 'Playing');
    const first = tracker.deleteSession(999);
    await waitForCondition(() => busy);
    tracker.handleMediaChange(null, null);
    const second = tracker.deleteVideo(1);
    release();
    await Promise.all([first, second]);
    assert.equal(db.prepare('SELECT 1 FROM imm_videos').get(), undefined);
  } finally {
    release();
    tracker.destroy();
    db.close();
    cleanupDbPath(dbPath);
  }
});
