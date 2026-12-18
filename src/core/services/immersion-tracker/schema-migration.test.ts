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
    ORDER BY e.session_id`,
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

for (const stage of ['before drop', 'after drop', 'after a later startup'] as const) {
  test(`event recovery preserves subtitle links after interruption ${stage}`, () => {
    const db = eventHistory();
    try {
      if (stage === 'after a later startup') {
        db.exec(`CREATE TABLE imm_session_events_new AS SELECT * FROM imm_session_events;
          UPDATE imm_session_events SET session_id=2, ts_ms='234';
          INSERT INTO imm_subtitle_lines(session_id,event_id,video_id,line_index,text)
            VALUES (2,1,1,1,'later');`);
      } else {
        db.exec(`UPDATE imm_schema_version SET schema_version=16;
          PRAGMA legacy_alter_table=ON;
          ALTER TABLE imm_session_events RENAME TO imm_session_events_new;
          PRAGMA legacy_alter_table=OFF;`);
        if (stage === 'before drop') {
          restoreIntegerEvents(db);
        }
      }
      db.exec('PRAGMA foreign_keys=ON');
      assertRecovered(db, stage === 'after a later startup' ? ['123', '234'] : ['123']);
    } finally {
      db.close();
    }
  });
}

test('ambiguous event ownership leaves both histories intact', () => {
  const db = eventHistory();
  try {
    db.exec(`CREATE TABLE imm_session_events_new AS SELECT * FROM imm_session_events;
      UPDATE imm_session_events SET ts_ms='234';`);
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
