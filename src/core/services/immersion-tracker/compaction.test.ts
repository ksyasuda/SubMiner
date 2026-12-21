import assert from 'node:assert/strict';
import fs from 'node:fs';
import os from 'node:os';
import path from 'node:path';
import test from 'node:test';
import { cleanupPending, compactStats, vacuumDue } from './compaction';
import { withCompactionLock } from './compaction-file';
import { IdleCompaction, runCompactionWorker } from './idle-compaction';
import { Database } from './sqlite';
import { reconcileStaleActiveSessions } from './lifetime';
import { holdPlaybackOwner } from './session-owner';
import { applyPragmas, ensureSchema } from './storage';

const day = 86_400_000;

test('idle cleanup resumes after interruption, preserves counters and persists the vacuum interval', async () => {
  const dir = fs.mkdtempSync(path.join(os.tmpdir(), 'sm-compact-'));
  const file = path.join(dir, 'stats.sqlite');
  let db = new Database(file);
  try {
    applyPragmas(db);
    ensureSchema(db);
    db.exec(`
      UPDATE imm_schema_version SET schema_version=29;
      DROP TABLE imm_archived_daily;
      DROP TABLE imm_archived_sessions;
      DROP TABLE imm_archived_monthly;
      INSERT INTO home_folders(path) VALUES('/library');
      INSERT INTO imm_videos(video_id,video_key,canonical_title,source_type,duration_ms,watched,watched_updated_at_ms)
        VALUES(1,'local:/test','test',1,0,1,1700);
      INSERT INTO imm_sessions(session_id,session_uuid,video_id,started_at_ms,status,lookup_count,lookup_hits)
        VALUES(1,'session',1,1000,1,12000,3000);
      INSERT INTO imm_session_events(session_id,ts_ms,event_type) VALUES(1,1010,9),(1,1020,4);
      WITH RECURSIVE samples(i) AS (SELECT 1 UNION ALL SELECT i+1 FROM samples WHERE i<12000)
        INSERT INTO imm_session_events(session_id,ts_ms,event_type) SELECT 1,i,3 FROM samples;
    `);
    ensureSchema(db);
    const { signal } = new AbortController();
    const owner = holdPlaybackOwner(file);
    try {
      db.prepare("INSERT INTO imm_rollup_state VALUES('active_owner:1',?)").run(owner.id);
      assert.equal(await runCompactionWorker(file, 0, signal), false);
    } finally {
      owner.close();
    }
    // A crash leaves a file behind but the kernel releases the writer lock.
    fs.writeFileSync(file + '.owner-' + owner.id, '');
    assert.equal(reconcileStaleActiveSessions(db), 1);
    assert.equal(fs.existsSync(file + '.owner-' + owner.id), false);
    withCompactionLock(file, 'launcher', () => {
      assert.throws(() => withCompactionLock(file, 'idle', () => true), /locked|busy/i);
      return true;
    });
    let paused = false;
    assert.equal(
      compactStats(db, {
        intervalMs: 0,
        interrupted: () => paused,
        report: () => {
          paused = true;
        },
      }),
      false,
    );
    const count = () =>
      (
        db.prepare('SELECT count(*) AS n FROM imm_session_events WHERE event_type=3').get() as {
          n: number;
        }
      ).n;
    assert.ok(count() > 0 && count() < 12000);
    assert.equal(cleanupPending(db), true);
    db.close();
    assert.equal(await runCompactionWorker(file, 0, signal), true);
    db = new Database(file);
    assert.equal(cleanupPending(db), false);
    assert.ok(db.prepare("SELECT 1 FROM home_folders WHERE path='/library'").get());
    assert.ok(
      db.prepare('SELECT 1 FROM imm_videos WHERE watched=1 AND watched_updated_at_ms=1700').get(),
    );
    assert.equal(count(), 0);
    assert.ok(
      db.prepare('SELECT 1 FROM imm_sessions WHERE lookup_count=12000 AND lookup_hits=3000').get(),
    );
    assert.ok(db.prepare('SELECT 1 FROM imm_session_events WHERE event_type=9').get());
    assert.ok(db.prepare('SELECT 1 FROM imm_session_events WHERE event_type=4').get());
    assert.deepEqual(db.prepare('PRAGMA foreign_key_check').all(), []);
    assert.equal(vacuumDue(db, 7 * day, Date.now() + 6 * day), false);
    assert.equal(vacuumDue(db, 7 * day, Date.now() + 8 * day), true);
    assert.equal(vacuumDue(db, Infinity, Date.now() + 8 * day), false);
  } finally {
    db.close();
    fs.rmSync(dir, { recursive: true, force: true });
  }
});

test('routine maintenance checks a small database only once per day and skips VACUUM', () => {
  const db = new Database(':memory:');
  try {
    ensureSchema(db);
    const messages: string[] = [];
    compactStats(db, { intervalMs: day, report: (message) => messages.push(message) });
    assert.deepEqual(messages, []);
    assert.equal(vacuumDue(db, day, Date.now()), false);
    assert.equal(vacuumDue(db, day, Date.now() + day), true);
  } finally {
    db.close();
  }
});

test('interrupted scheduled vacuum remains due on the next idle opportunity', () => {
  const db = new Database(':memory:');
  try {
    ensureSchema(db);
    db.exec(
      'CREATE TABLE scratch(data BLOB); INSERT INTO scratch VALUES(zeroblob(52428800)); DROP TABLE scratch',
    );
    let checks = 0;
    assert.equal(compactStats(db, { intervalMs: day, interrupted: () => ++checks === 3 }), false);
    assert.equal(vacuumDue(db, day, Date.now() + 300000), true);
    assert.equal(compactStats(db, { intervalMs: day }), true);
    assert.equal(vacuumDue(db, day, Date.now()), false);
  } finally {
    db.close();
  }
});

test('idle cleanup waits for sync and retries after another process releases maintenance', async () => {
  const dir = fs.mkdtempSync(path.join(os.tmpdir(), 'sm-idle-'));
  const dbPath = path.join(dir, 'stats.sqlite');
  const db = new Database(dbPath);
  const lock = new Database(dbPath + '.maintenance');
  const warnings: unknown[] = [];
  let idleChecks = 0;
  const idle = new IdleCompaction({
    db,
    dbPath,
    intervalMs: 0,
    idleMs: 10,
    idle: () => {
      idleChecks++;
      return true;
    },
    warn: (error) => warnings.push(error),
  });
  const waitUntil = async (ready: () => boolean) => {
    const deadline = Date.now() + 5000;
    while (!ready() && Date.now() < deadline)
      await new Promise((resolve) => setTimeout(resolve, 10));
    assert.ok(ready(), String(warnings));
  };
  try {
    applyPragmas(db);
    ensureSchema(db);
    db.exec("INSERT INTO imm_rollup_state VALUES('v29_lookup_cleanup_pending','1')");
    lock.exec('BEGIN IMMEDIATE');
    idle.schedule();
    const resume = idle.pauseForSync();
    await new Promise((resolve) => setTimeout(resolve, 30));
    assert.equal(idleChecks, 0);
    resume();
    resume();
    await waitUntil(() => idleChecks >= 2);
    assert.equal(cleanupPending(db), true);
    lock.exec('ROLLBACK');
    await waitUntil(() => !cleanupPending(db));
    assert.deepEqual(warnings, []);
  } finally {
    idle.destroy();
    lock.close();
    db.close();
    fs.rmSync(dir, { recursive: true, force: true });
  }
});
