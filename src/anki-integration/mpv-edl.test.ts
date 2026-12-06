import assert from 'node:assert/strict';
import test from 'node:test';

import { extractFileUrlsFromMpvEdlSource, resolveRemoteSubtitleUrl } from './mpv-edl';
import { toMpvEdlValue } from './mpv-edl-test-utils';

test('extractFileUrlsFromMpvEdlSource honors length-guarded file values', () => {
  const url =
    'https://rr1---sn.example.googlevideo.com/videoplayback?mime=video%2Fmp4&mn=sn-a,sn-b&lsig=abc%3D';
  const source = `edl://!new_stream;${toMpvEdlValue(url)},title=clip,length=73`;

  assert.deepEqual(extractFileUrlsFromMpvEdlSource(source), [url]);
});

test('extractFileUrlsFromMpvEdlSource reads file parameters', () => {
  const initUrl = 'https://init.example/init.mp4';
  const fileUrl = 'https://video.example/videoplayback?mime=video%2Fmp4';
  const source = `edl://!mp4_dash,init=${toMpvEdlValue(initUrl)};file=${toMpvEdlValue(
    fileUrl,
  )},length=42`;

  assert.deepEqual(extractFileUrlsFromMpvEdlSource(source), [fileUrl]);
});

test('extractFileUrlsFromMpvEdlSource aggregates file URLs across entries', () => {
  const audioUrl = 'https://audio.example/videoplayback?mime=audio%2Fwebm';
  const videoUrl = 'https://video.example/videoplayback?mime=video%2Fmp4';
  const source = [
    'edl://!new_stream',
    toMpvEdlValue(audioUrl),
    '!new_stream',
    `file=${toMpvEdlValue(videoUrl)},length=50`,
    '!global_tags,title=test',
  ].join(';');

  assert.deepEqual(extractFileUrlsFromMpvEdlSource(source), [audioUrl, videoUrl]);
});

const SUBTITLE_URL = 'https://subs.example.test/abc/abc_und_2.ass';
// What mpv's ytdl_hook passes to sub-add for a yt-dlp subtitle.
const YTDL_SUBTITLE_EDL = `edl://!no_clip;!delay_open,media_type=sub,codec=ass;%${SUBTITLE_URL.length}%${SUBTITLE_URL}`;

test('resolveRemoteSubtitleUrl unwraps yt-dlp edl subtitles and plain URLs only', () => {
  assert.equal(resolveRemoteSubtitleUrl(YTDL_SUBTITLE_EDL), SUBTITLE_URL);
  assert.equal(resolveRemoteSubtitleUrl(SUBTITLE_URL), SUBTITLE_URL);
  assert.equal(resolveRemoteSubtitleUrl('/media/ep01.ja.srt'), null);
  assert.equal(
    resolveRemoteSubtitleUrl(
      `edl://%${SUBTITLE_URL.length}%${SUBTITLE_URL};%${SUBTITLE_URL.length}%${SUBTITLE_URL}`,
    ),
    null,
    'a multi-file EDL is not one subtitle',
  );
});
