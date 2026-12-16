import assert from 'node:assert/strict';
import fs from 'node:fs';
import os from 'node:os';
import path from 'node:path';
import test from 'node:test';
import { cleanupPending, compactStats, vacuumDue } from './compaction';
import { withCompactionLock } from './compaction-file';
import { runCompactionWorker } from './idle-compaction';
import { Database } from './sqlite';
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
      INSERT INTO imm_videos(video_id,video_key,canonical_title,source_type,duration_ms)
        VALUES(1,'local:/test','test',1,0);
      INSERT INTO imm_sessions(session_id,session_uuid,video_id,started_at_ms,status,lookup_count,lookup_hits)
        VALUES(1,'session',1,1000,1,12000,3000);
      INSERT INTO imm_session_events(session_id,ts_ms,event_type) VALUES(1,1010,9),(1,1020,4);
      WITH RECURSIVE samples(i) AS (SELECT 1 UNION ALL SELECT i+1 FROM samples WHERE i<12000)
        INSERT INTO imm_session_events(session_id,ts_ms,event_type) SELECT 1,i,3 FROM samples;
    `);
    const interrupt = new Int32Array(new SharedArrayBuffer(4));
    assert.equal(await runCompactionWorker(file, 0, interrupt), false);
    db.exec('UPDATE imm_sessions SET status=2,ended_at_ms=15000');
    withCompactionLock(file, 'launcher', () => {
      assert.equal(
        withCompactionLock(file, 'idle', () => true),
        false,
      );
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
    assert.equal(await runCompactionWorker(file, 0, interrupt), true);
    db = new Database(file);
    assert.equal(cleanupPending(db), false);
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
