import assert from 'node:assert/strict';
import { EventEmitter } from 'node:events';
import test from 'node:test';
import type { BrowserWindow, WebContents } from 'electron';
import {
  allowYoutubeNavigation,
  buildYoutubeBrowserUserAgent,
  createYoutubeBrowserWindowRuntime,
} from './youtube-browser-window';

test('buildYoutubeBrowserUserAgent strips Electron and app tokens from the user agent', () => {
  assert.equal(
    buildYoutubeBrowserUserAgent(
      'Mozilla/5.0 (X11; Linux x86_64) AppleWebKit/537.36 (KHTML, like Gecko) SubMiner/0.19.6 Chrome/140.0.7339.41 Electron/42.6.0 Safari/537.36',
    ),
    'Mozilla/5.0 (X11; Linux x86_64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/140.0.7339.41 Safari/537.36',
  );
});

test('YouTube keeps Google sign-in and CAPTCHA redirects in the same session', () => {
  for (const url of [
    'https://www.youtube.com/',
    'https://accounts.google.com/ServiceLogin',
    'https://consent.google.com/m',
    'https://gds.google.com/prompt',
    'https://www.google.com/sorry/index?continue=https://www.youtube.com/',
  ])
    assert.equal(allowYoutubeNavigation(url), true, url);
  for (const url of [
    'https://www.google.com/sorry-other',
    'https://www.google.com/search',
    'https://accounts.google.com.example.org/',
    'https://user@gds.google.com/',
    'http://www.google.com/sorry/',
    'https://www.google.com:444/sorry/',
  ])
    assert.equal(allowYoutubeNavigation(url), false, url);
});

test('an initial watch redirect hands off to mpv and finishes without a document or load error', async () => {
  const url = 'https://www.youtube.com/watch?v=abcdefghijk';
  const played: string[] = [];
  const warnings: string[] = [];
  let failures = 0;
  const runtime = createYoutubeBrowserWindowRuntime({
    createBrowserWindow: () => assert.fail('using an embedded view'),
    preloadPath: '',
    showContextMenu() {},
    openExternal: () => assert.fail('unexpected external navigation'),
    async openVideo(request) {
      played.push(request.url);
      return { ok: true, message: 'Playing' };
    },
    logWarn: (message) => warnings.push(message),
    logDebug() {},
  });
  let prevented = false;
  let notice = '';
  const contents = Object.assign(new EventEmitter(), {
    session: { getUserAgent: () => '', setUserAgent() {}, setPermissionRequestHandler() {} },
    ipc: new EventEmitter(),
    isDestroyed: () => false,
    getURL: () => '',
    setWindowOpenHandler() {},
    send() {},
    async loadURL(target: string) {
      if (target.startsWith('data:')) {
        notice = decodeURIComponent(target);
        return;
      }
      contents.emit('will-redirect', {
        isMainFrame: true,
        url,
        preventDefault() {
          prevented = true;
        },
      });
      throw Object.assign(new Error('aborted'), { code: 'ERR_ABORTED' });
    },
  });
  const attached = runtime.attach(
    {} as BrowserWindow,
    contents as unknown as WebContents,
    () => failures++,
  );
  assert.ok(prevented);
  assert.deepEqual(played, [url]);
  assert.equal(contents.listenerCount('did-finish-load'), 0);
  await attached;
  assert.match(notice, /href="https:\/\/www\.youtube\.com\/"/);
  assert.equal(failures, 0);
  assert.deepEqual(warnings, []);
});
