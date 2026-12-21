import assert from 'node:assert/strict';
import { EventEmitter } from 'node:events';
import test from 'node:test';
import type { WebContents } from 'electron';
import { loadWebPage } from './load-web-page';

test('aborted redirects may finish on another document, but blocked loads reject and detach', async () => {
  const contents = Object.assign(new EventEmitter(), {
    isDestroyed: (): boolean => false,
    loadURL: async () => {
      throw Object.assign(new Error('aborted'), { code: 'ERR_ABORTED' });
    },
  });
  const page = contents as unknown as WebContents;
  const redirected = loadWebPage(page, 'https://example.test');
  contents.emit('did-fail-load', {}, -3, 'aborted', '', true);
  contents.emit('did-finish-load');
  await redirected;
  const controller = new AbortController();
  const blocked = loadWebPage(page, 'https://example.test', controller.signal);
  controller.abort();
  await assert.rejects(blocked, /blocked/);
  assert.deepEqual(contents.eventNames(), []);
  contents.isDestroyed = () => true;
  await assert.rejects(loadWebPage(page, 'https://example.test'), /closed/);
});
