import assert from 'node:assert/strict';
import test from 'node:test';
import { allowYoutubeNavigation, buildYoutubeBrowserUserAgent } from './youtube-browser-window';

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
