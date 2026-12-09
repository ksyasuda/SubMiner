import test from 'node:test';
import assert from 'node:assert/strict';
import { gatherSubsyncContext } from './subsync-context';
import type { MpvClientLike } from './subsync-shared';

const SUBTITLE_URL = 'https://subs.example.test/abc/abc_und_2.ass';
const YTDL_SUBTITLE_EDL = `edl://!no_clip;!delay_open,media_type=sub,codec=ass;%${SUBTITLE_URL.length}%${SUBTITLE_URL}`;

function createClient(properties: Record<string, unknown>): MpvClientLike {
  return {
    connected: true,
    currentAudioStreamIndex: null,
    send: () => {},
    requestProperty: async (name: string) => properties[name] ?? null,
  };
}

test('gatherSubsyncContext keeps the stream headers ytdl_hook set for streamed subtitles', async () => {
  const context = await gatherSubsyncContext(
    createClient({
      path: 'https://reanime.example.test/watch/show?ep=4',
      sid: 1,
      'track-list': [
        { id: 1, type: 'sub', external: true, 'external-filename': YTDL_SUBTITLE_EDL },
      ],
      'file-local-options/user-agent': 'Mozilla/5.0 test',
      'file-local-options/http-header-fields': [
        'Referer: https://player.example.test/',
        'Cookie: session=secret',
      ],
    }),
  );

  assert.deepEqual(context.httpHeaders, {
    Referer: 'https://player.example.test/',
    'User-Agent': 'Mozilla/5.0 test',
  });
});

test('gatherSubsyncContext skips stream headers when no subtitle track is streamed', async () => {
  const context = await gatherSubsyncContext(
    createClient({
      path: '/media/ep04.mkv',
      sid: 1,
      'track-list': [
        { id: 1, type: 'sub', external: true, 'external-filename': '/media/ep04.ja.srt' },
      ],
      'user-agent': 'libmpv',
    }),
  );

  assert.equal(context.httpHeaders, undefined);
});

test('gatherSubsyncContext keeps a header-field User-Agent over the user-agent property', async () => {
  const context = await gatherSubsyncContext(
    createClient({
      path: 'https://reanime.example.test/watch/show?ep=4',
      sid: 1,
      'track-list': [
        { id: 1, type: 'sub', external: true, 'external-filename': YTDL_SUBTITLE_EDL },
      ],
      'file-local-options/user-agent': 'libmpv',
      'file-local-options/http-header-fields': ['user-agent: Browser/1'],
    }),
  );

  assert.deepEqual(context.httpHeaders, { 'user-agent': 'Browser/1' });
});

test('gatherSubsyncContext refuses stream headers read after playback moved on', async () => {
  const paths = [
    'https://reanime.example.test/watch/show?ep=4',
    'https://reanime.example.test/watch/show?ep=5',
  ];
  const client = createClient({
    sid: 1,
    'track-list': [{ id: 1, type: 'sub', external: true, 'external-filename': YTDL_SUBTITLE_EDL }],
    'file-local-options/http-header-fields': ['X-Api-Key: next-episode-key'],
  });
  const requestProperty = client.requestProperty;
  client.requestProperty = async (name: string) =>
    name === 'path' ? (paths.shift() ?? null) : requestProperty(name);

  await assert.rejects(gatherSubsyncContext(client), /Playback changed/);
});
