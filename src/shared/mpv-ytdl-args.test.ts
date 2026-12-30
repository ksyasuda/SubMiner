import assert from 'node:assert/strict';
import test from 'node:test';
import { buildMpvYtdlPathArgs } from './mpv-ytdl-args';

test('buildMpvYtdlPathArgs lists the configured yt-dlp before mpv default lookup', () => {
  assert.deepEqual(buildMpvYtdlPathArgs(' C:\\tools\\yt-dlp.exe ', 'win32'), [
    '--script-opts-append=ytdl_hook-ytdl_path=C:\\tools\\yt-dlp.exe;yt-dlp;yt-dlp_x86;youtube-dl',
  ]);
  assert.deepEqual(buildMpvYtdlPathArgs('/opt/yt-dlp', 'linux'), [
    '--script-opts-append=ytdl_hook-ytdl_path=/opt/yt-dlp:yt-dlp:yt-dlp_x86:youtube-dl',
  ]);
});

test('buildMpvYtdlPathArgs leaves mpv lookup alone without a configured yt-dlp', () => {
  assert.deepEqual(buildMpvYtdlPathArgs(undefined, 'win32'), []);
  assert.deepEqual(buildMpvYtdlPathArgs('  ', 'linux'), []);
});
