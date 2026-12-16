import test from 'node:test';
import assert from 'node:assert/strict';
import fs from 'node:fs';
import os from 'node:os';
import path from 'node:path';
import { Database } from 'bun:sqlite';
import { needsStatsMigration } from './stats-migration.js';
import { createImmersionDbFixture } from './test-support/immersion-db-fixture.js';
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
        const db = new Database(file);
        db.run('UPDATE imm_schema_version SET schema_version=28');
        db.run("INSERT INTO imm_rollup_state VALUES('v29_lookup_cleanup_pending','1')");
        db.close();
        assert.equal(needsStatsMigration(file), true);
        const progress: string[] = [];
        migratePlaybackStats((message) => progress.push(message));
        assert.match(progress.join(' '), /schema 29.*Compacting.*complete/);
        assert.equal(needsStatsMigration(file), false);
      },
    );
  } finally {
    fs.rmSync(home, { recursive: true, force: true });
  }
});
