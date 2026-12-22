import assert from 'node:assert/strict';
import test from 'node:test';
import fs from 'node:fs';
import os from 'node:os';
import path from 'node:path';
import { createJellyfinSubtitleCacheIo } from './jellyfin-subtitle-cache-io';

test('cleanup preserves mpv tracks across a restart until the player releases them', async (t) => {
  const root = fs.mkdtempSync(path.join(os.tmpdir(), 'jellyfin-cache-test-'));
  t.after(() => fs.rmSync(root, { recursive: true, force: true }));
  const openCache = () =>
    createJellyfinSubtitleCacheIo({
      userDataPath: root,
      fetch: async () => ({
        ok: true,
        status: 200,
        arrayBuffer: async () => new TextEncoder().encode('subtitle body').buffer,
      }),
    });
  const cache = openCache();
  const track = await cache.cacheSubtitleTrack({
    index: 3,
    deliveryUrl: 'https://example.test/sub.ass?api_key=secret',
  });
  assert.equal(path.basename(track.path), 'track-3.ass');
  assert.equal(fs.readFileSync(track.path, 'utf8'), 'subtitle body');
  const unused = await cache.cacheSubtitleTrack({
    index: 4,
    deliveryUrl: 'https://example.test/sub.srt',
  });
  const tracks = [{ type: 'sub', 'external-filename': track.path, selected: false }];
  cache.handleTrackListChange(tracks);
  cache.cleanupCachedSubtitles();
  assert.ok(fs.existsSync(track.path));
  assert.ok(!fs.existsSync(unused.path));

  const reattached = openCache();
  reattached.cleanupCachedSubtitles();
  assert.ok(fs.existsSync(track.path));
  reattached.handleTrackListChange(tracks);
  reattached.handleTrackListChange(null);
  reattached.cleanupCachedSubtitles();
  assert.ok(fs.existsSync(track.path));
  reattached.handleTrackListChange([]);
  reattached.cleanupCachedSubtitles();
  assert.ok(!fs.existsSync(track.path));
});

test('failed downloads leave no cache directory', async (t) => {
  const root = fs.mkdtempSync(path.join(os.tmpdir(), 'jellyfin-cache-test-'));
  t.after(() => fs.rmSync(root, { recursive: true, force: true }));
  const cacheIo = createJellyfinSubtitleCacheIo({
    userDataPath: root,
    fetch: async () => ({
      ok: false,
      status: 500,
      arrayBuffer: async () => new ArrayBuffer(0),
    }),
  });
  await assert.rejects(
    () => cacheIo.cacheSubtitleTrack({ index: 1, deliveryUrl: 'https://example.test/sub.srt' }),
    /HTTP 500/,
  );
  assert.deepEqual(fs.readdirSync(root), []);
});
