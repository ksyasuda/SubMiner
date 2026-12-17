import test from 'node:test';
import assert from 'node:assert/strict';
import fs from 'node:fs';
import os from 'node:os';
import path from 'node:path';
import { Database } from 'bun:sqlite';
import { migrateBeforePlayback, needsStatsMigration } from './stats-migration.js';
import {
  createImmersionDbFixture,
  insertFixtureSession,
} from './test-support/immersion-db-fixture.js';
import { withEnv } from './test-support/env.js';
import { migratePlaybackStats } from '../src/main/stats-migration.js';

test('cold CLI upgrades a custom database and retries pending compaction before playback', async () => {
  const home = fs.mkdtempSync(path.join(os.tmpdir(), 'sm-cli-migration-'));
  try {
    const config = path.join(home, 'SubMiner');
    fs.mkdirSync(config);
    const file = path.join(home, 'custom.sqlite');
    fs.writeFileSync(
      path.join(config, 'config.jsonc'),
      JSON.stringify({ immersionTracking: { dbPath: file } }),
    );
    await withEnv(
      {
        HOME: home,
        XDG_CONFIG_HOME: home,
        APPDATA: home,
        SUBMINER_DISABLE_IMMERSION_TRACKING: undefined,
      },
      () => {
        assert.equal(needsStatsMigration(file), false);
        createImmersionDbFixture(file);
        assert.equal(needsStatsMigration(file), false);
        insertFixtureSession(file, {
          uuid: 'interrupted',
          videoKey: 'local:old',
          startedAtMs: Date.now() - 3000,
          endedAtMs: null,
        });
        const db = new Database(file);
        db.run(
          "UPDATE imm_sessions SET status=1,ended_at_ms=NULL WHERE session_uuid='interrupted'",
        );
        db.run('UPDATE imm_schema_version SET schema_version=28');
        db.run("INSERT INTO imm_rollup_state VALUES('v29_lookup_cleanup_pending','1')");
        db.close();
        assert.equal(needsStatsMigration(file), true);
        const progress: string[] = [];
        migratePlaybackStats((message) => progress.push(message));
        assert.match(progress.join(' '), /schema 29.*Compacting.*complete/);
        const reopened = new Database(file);
        assert.ok(
          reopened
            .query(
              "SELECT 1 FROM imm_sessions WHERE session_uuid='interrupted' AND status<>1 AND ended_at_ms IS NOT NULL",
            )
            .get(),
        );
        reopened.close();
        assert.equal(needsStatsMigration(file), false);
      },
    );
  } finally {
    fs.rmSync(home, { recursive: true, force: true });
  }
});

test('cold CLI finishes a pending history rebuild even after compaction already completed', async () => {
  const home = fs.mkdtempSync(path.join(os.tmpdir(), 'sm-cli-history-'));
  try {
    const config = path.join(home, 'SubMiner');
    fs.mkdirSync(config);
    const file = path.join(home, 'custom.sqlite');
    fs.writeFileSync(
      path.join(config, 'config.jsonc'),
      JSON.stringify({
        immersionTracking: {
          dbPath: file,
          retentionPreset: 'minimal',
          retention: { monthlyRollupsDays: 0 },
        },
      }),
    );
    await withEnv(
      {
        HOME: home,
        XDG_CONFIG_HOME: home,
        APPDATA: home,
        SUBMINER_DISABLE_IMMERSION_TRACKING: undefined,
      },
      () => {
        createImmersionDbFixture(file);
        insertFixtureSession(file, {
          uuid: 'older',
          videoKey: 'local:older',
          startedAtMs: Date.UTC(2020, 0, 15),
          cardsMined: 5,
        });
        const db = new Database(file);
        db.run("INSERT INTO imm_rollup_state VALUES('rollup_timezone','unknown')");
        db.close();
        assert.equal(needsStatsMigration(file), true);
        const progress: string[] = [];
        migratePlaybackStats((message) => progress.push(message));
        assert.match(progress.join(' '), /Rebuilding.*complete/);
        assert.doesNotMatch(progress.join(' '), /Compacting/);
        const result = new Database(file);
        try {
          assert.equal(result.query('SELECT 1 FROM imm_daily_rollups').get(), null);
          assert.deepEqual(
            result.query('SELECT rollup_month,total_cards FROM imm_monthly_rollups').all(),
            [{ rollup_month: 202001, total_cards: 5 }],
          );
        } finally {
          result.close();
        }
        assert.equal(needsStatsMigration(file), false);
      },
    );
  } finally {
    fs.rmSync(home, { recursive: true, force: true });
  }
});

test(
  'cold CLI tolerates a broken Stats probe and older apps but respects cancellation',
  { skip: process.platform === 'win32' },
  async () => {
    const home = fs.mkdtempSync(path.join(os.tmpdir(), 'sm-cli-fallback-'));
    try {
      const dir = path.join(home, 'SubMiner');
      fs.mkdirSync(dir);
      const file = path.join(dir, 'immersion.sqlite');
      fs.writeFileSync(
        path.join(dir, 'config.jsonc'),
        JSON.stringify({ immersionTracking: { dbPath: file } }),
      );
      const app = path.join(home, 'app');
      await withEnv(
        {
          HOME: home,
          XDG_CONFIG_HOME: home,
          APPDATA: home,
          SUBMINER_DISABLE_IMMERSION_TRACKING: undefined,
        },
        () => {
          createImmersionDbFixture(file);
          const db = new Database(file);
          db.run('UPDATE imm_schema_version SET schema_version=28');
          db.close();
          fs.writeFileSync(app, '#!/bin/sh\nexit 2\n', { mode: 0o755 });
          assert.doesNotThrow(() => migrateBeforePlayback(app));
          assert.equal(needsStatsMigration(file), true);
          fs.writeFileSync(app, '#!/bin/sh\nexit 130\n');
          assert.throws(() => migrateBeforePlayback(app), /cancelled/);
          const malformed = new Database(file);
          malformed.run(
            'ALTER TABLE imm_schema_version RENAME COLUMN schema_version TO invalid_version',
          );
          malformed.close();
          assert.throws(() => needsStatsMigration(file));
          assert.doesNotThrow(() => migrateBeforePlayback(app));
        },
      );
    } finally {
      fs.rmSync(home, { recursive: true, force: true });
    }
  },
);
