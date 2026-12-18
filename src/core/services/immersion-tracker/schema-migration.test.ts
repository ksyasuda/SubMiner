import assert from 'node:assert/strict';
import test from 'node:test';
import { Database, type DatabaseSync } from './sqlite';
import { ensureSchema } from './storage';
import { SCHEMA_VERSION } from './types';

function eventHistory() {
  const db = new Database(':memory:');
  ensureSchema(db);
  db.exec(`
    PRAGMA foreign_keys = OFF;
    INSERT INTO imm_videos(video_key, canonical_title, source_type, duration_ms)
      VALUES ('key', 'Title', 1, 100);
    INSERT INTO imm_sessions(session_uuid, video_id, started_at_ms, status)
      VALUES ('old', 1, '100', 1), ('later', 1, '200', 1);
    INSERT INTO imm_session_events(session_id, ts_ms, event_type) VALUES (1, '123', 1);
    INSERT INTO imm_subtitle_lines(session_id, event_id, video_id, line_index, text)
      VALUES (1, 1, 1, 1, 'old');
  `);
  return db;
}

// Reproduce the interval after DROP, keeping the subtitle FK pointed at the
// missing live table. Older builds recreated it on the next startup.
function strandEvents(db: DatabaseSync) {
  db.exec(`PRAGMA legacy_alter_table=ON;
    ALTER TABLE imm_session_events RENAME TO imm_session_events_new;
    PRAGMA legacy_alter_table=OFF;`);
}

function restartedHistory() {
  const db = eventHistory();
  const { sql } = db
    .prepare("SELECT sql FROM sqlite_master WHERE name='imm_session_events'")
    .get() as { sql: string };
  strandEvents(db);
  db.exec(sql);
  return db;
}

function restoreIntegerEvents(db: DatabaseSync) {
  db.exec(`
    UPDATE imm_schema_version SET schema_version = 16;
    DROP TABLE IF EXISTS imm_session_events;
    CREATE TABLE imm_session_events(
      event_id INTEGER PRIMARY KEY AUTOINCREMENT, session_id INTEGER NOT NULL,
      ts_ms INTEGER NOT NULL, event_type INTEGER NOT NULL
    );
    INSERT INTO imm_session_events VALUES (1, 1, 123, 1), (10, 1, 456, 1);
    DELETE FROM imm_session_events WHERE event_id=10;
    PRAGMA foreign_keys = ON;
  `);
}

function assertRecovered(db: DatabaseSync, timestamps: string[]) {
  ensureSchema(db);
  ensureSchema(db);
  assert.deepEqual(db.prepare('PRAGMA foreign_key_check').all(), []);
  assert.ok(!db.prepare("SELECT 1 FROM sqlite_master WHERE name='imm_session_events_new'").get());
  assert.ok(
    db.prepare('SELECT 1 FROM imm_schema_version WHERE schema_version=?').get(SCHEMA_VERSION),
  );
  const rows = db
    .prepare(
      `SELECT e.ts_ms FROM imm_session_events e
    JOIN imm_subtitle_lines l USING(session_id, event_id)
    ORDER BY e.session_id, l.line_index`,
    )
    .all() as { ts_ms: string }[];
  assert.deepEqual(
    rows.map((row) => row.ts_ms),
    timestamps,
  );
  assert.equal(db.prepare('SELECT * FROM imm_session_events').all().length, timestamps.length);
  assert.ok(
    db
      .prepare(
        "SELECT 1 FROM sqlite_sequence WHERE name='imm_session_events' AND seq >= (SELECT MAX(event_id) FROM imm_session_events)",
      )
      .get(),
  );
}

test('failed event replacement restores the original table, version and foreign keys before retry', () => {
  const db = eventHistory();
  try {
    restoreIntegerEvents(db);
    const interrupted: DatabaseSync = {
      prepare: (sql) => db.prepare(sql),
      close: () => db.close(),
      exec(sql) {
        if (sql.startsWith('ALTER TABLE imm_session_events_new')) throw new Error('interrupted');
        return db.exec(sql);
      },
    };
    assert.throws(() => ensureSchema(interrupted), /interrupted/);
    assert.ok(db.prepare('SELECT 1 FROM pragma_foreign_keys WHERE foreign_keys=1').get());
    assert.ok(db.prepare("SELECT 1 FROM imm_session_events WHERE typeof(ts_ms)='integer'").get());
    assert.ok(!db.prepare("SELECT 1 FROM sqlite_master WHERE name='imm_session_events_new'").get());
    assert.ok(
      db
        .prepare('SELECT MAX(schema_version) FROM imm_schema_version HAVING MAX(schema_version)=16')
        .get(),
    );
    assertRecovered(db, ['123']);
    const next = db
      .prepare("INSERT INTO imm_session_events(session_id,ts_ms,event_type) VALUES(1,'789',1)")
      .run();
    assert.equal(Number(next.lastInsertRowid), 11);
  } finally {
    db.close();
  }
});

for (const stage of ['before drop', 'after drop'] as const) {
  test(`event recovery preserves subtitle links after interruption ${stage}`, () => {
    const db = eventHistory();
    try {
      strandEvents(db);
      db.exec('UPDATE imm_schema_version SET schema_version=16');
      if (stage === 'before drop') restoreIntegerEvents(db);
      db.exec('PRAGMA foreign_keys=ON');
      assertRecovered(db, ['123']);
    } finally {
      db.close();
    }
  });
}

test('an incomplete original cannot replace the only copy of a stranded event', () => {
  const db = eventHistory();
  try {
    strandEvents(db);
    restoreIntegerEvents(db);
    db.exec("INSERT INTO imm_session_events_new(session_id,ts_ms,event_type) VALUES(1,'124',1)");
    assert.throws(() => ensureSchema(db), /events missing from the original/);
    assert.ok(db.prepare("SELECT 1 FROM imm_session_events_new WHERE ts_ms='124'").get());
    assert.ok(db.prepare("SELECT 1 FROM imm_session_events WHERE typeof(ts_ms)='integer'").get());
  } finally {
    db.close();
  }
});

for (const retiredFrom of ['imm_session_events', 'imm_session_events_new']) {
  test(`recovery moves only colliding events above IDs retired from ${retiredFrom}`, () => {
    const db = restartedHistory();
    try {
      db.exec(`INSERT INTO imm_session_events_new(event_id,session_id,ts_ms,event_type) VALUES (3,1,'124',1);
        INSERT INTO imm_subtitle_lines(session_id,event_id,video_id,line_index,text) VALUES (1,3,1,2,'old 2');
        PRAGMA foreign_keys=ON;
        INSERT INTO imm_session_events(session_id,ts_ms,event_type)
          VALUES (2,'201',1),(2,'202',1),(2,'203',1);
        INSERT INTO imm_subtitle_lines(session_id,event_id,video_id,line_index,text)
          VALUES (2,1,1,1,'a'),(2,2,1,2,'b'),(2,3,1,3,'c');
        INSERT INTO imm_sessions(session_uuid,video_id,started_at_ms,status) VALUES ('pruned',1,'300',1);
        INSERT INTO ${retiredFrom}(event_id,session_id,ts_ms,event_type) VALUES (100,3,'301',1);
        DELETE FROM imm_sessions WHERE session_id=3;`);
      assertRecovered(db, ['123', '124', '201', '202', '203']);
      const lines = db
        .prepare('SELECT event_id FROM imm_subtitle_lines ORDER BY line_id')
        .all() as { event_id: number }[];
      assert.deepEqual(
        lines.map((line) => line.event_id),
        [1, 3, 101, 2, 102],
      );
      const next = db
        .prepare("INSERT INTO imm_session_events(session_id,ts_ms,event_type) VALUES(2,'204',1)")
        .run();
      assert.equal(Number(next.lastInsertRowid), 103);
    } finally {
      db.close();
    }
  });
}

test('an empty replacement keeps the stranded sequence and defaults for new columns', () => {
  const db = restartedHistory();
  try {
    db.exec(`ALTER TABLE imm_session_events ADD COLUMN extra TEXT NOT NULL DEFAULT 'default';
      INSERT INTO imm_session_events_new(event_id,session_id,ts_ms,event_type) VALUES (100,1,'124',1);
      DELETE FROM imm_session_events_new WHERE event_id=100;`);
    assertRecovered(db, ['123']);
    assert.ok(db.prepare("SELECT 1 FROM imm_session_events WHERE extra='default'").get());
    const next = db
      .prepare("INSERT INTO imm_session_events(session_id,ts_ms,event_type) VALUES(2,'204',1)")
      .run();
    assert.equal(Number(next.lastInsertRowid), 101);
  } finally {
    db.close();
  }
});

for (const [problem, corruption] of [
  [
    'an orphaned event',
    "INSERT INTO imm_session_events_new(event_id,session_id,ts_ms,event_type) VALUES(3,99,'333',1)",
  ],
  ['a mismatched subtitle', 'UPDATE imm_subtitle_lines SET session_id=2'],
] as const) {
  test(`recovery rolls back both tables on ${problem}`, () => {
    const db = restartedHistory();
    try {
      db.exec(`${corruption};
        INSERT INTO imm_session_events(event_id,session_id,ts_ms,event_type) VALUES(2,2,'234',1);
        PRAGMA foreign_keys=ON;`);
      assert.throws(() => ensureSchema(db), /broken session or subtitle links/);
      assert.ok(db.prepare("SELECT 1 FROM imm_session_events_new WHERE ts_ms='123'").get());
      assert.ok(db.prepare("SELECT 1 FROM imm_session_events WHERE ts_ms='234'").get());
      assert.ok(!db.prepare('SELECT 1 FROM imm_session_events WHERE event_id=1').get());
      assert.ok(db.prepare('SELECT 1 FROM pragma_foreign_keys WHERE foreign_keys=1').get());
    } finally {
      db.close();
    }
  });
}

test('ambiguous event ownership leaves both histories intact', () => {
  const db = restartedHistory();
  try {
    db.exec("INSERT INTO imm_session_events(session_id,ts_ms,event_type) VALUES(1,'234',1)");
    assert.throws(() => ensureSchema(db), /conflicting session events/);
    assert.ok(db.prepare("SELECT 1 FROM imm_session_events_new WHERE ts_ms='123'").get());
    assert.ok(db.prepare("SELECT 1 FROM imm_session_events WHERE ts_ms='234'").get());
  } finally {
    db.close();
  }
});

test('a failed version stamp rolls back earlier repairs and preserves the SQLite error', () => {
  const db = eventHistory();
  try {
    db.exec(`UPDATE imm_schema_version SET schema_version=1;
      DROP INDEX idx_subtitle_lines_event_id;
      CREATE TRIGGER stop_upgrade BEFORE INSERT ON imm_schema_version
        BEGIN SELECT RAISE(ROLLBACK,'version write failed'); END;`);
    assert.throws(() => ensureSchema(db), /version write failed/);
    assert.ok(
      !db.prepare("SELECT 1 FROM sqlite_master WHERE name='idx_subtitle_lines_event_id'").get(),
    );
    db.exec('DROP TRIGGER stop_upgrade');
    assertRecovered(db, ['123']);
    assert.ok(db.prepare('SELECT 1 FROM pragma_foreign_keys WHERE foreign_keys=0').get());
  } finally {
    db.close();
  }
});

test('a future schema is rejected before repairs and preserves the caller foreign key setting', () => {
  const db = eventHistory();
  try {
    db.exec(`UPDATE imm_schema_version SET schema_version=${SCHEMA_VERSION + 1};
      DROP INDEX idx_subtitle_lines_event_id;`);
    assert.throws(() => ensureSchema(db), /newer version/);
    assert.ok(
      !db.prepare("SELECT 1 FROM sqlite_master WHERE name='idx_subtitle_lines_event_id'").get(),
    );
    assert.ok(db.prepare('SELECT 1 FROM pragma_foreign_keys WHERE foreign_keys=0').get());
  } finally {
    db.close();
  }
});
