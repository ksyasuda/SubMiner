import test from 'node:test';
import assert from 'node:assert/strict';
import * as fs from 'fs';
import * as os from 'os';
import * as path from 'path';
import { pathToFileURL } from 'url';
import {
  cleanupTemporaryFile,
  extractSubtitleTrackToFile,
  pruneRetainedSubsyncTempDirs,
} from './subsync-files';

test('synced embedded-track temp dirs keep only the loaded file and go away once mpv drops it', () => {
  const isolatedTmp = fs.mkdtempSync(path.join(os.tmpdir(), 'subsync-files-test-'));
  try {
    // Left behind by a crashed session two days ago.
    const staleDir = fs.mkdtempSync(path.join(isolatedTmp, 'subminer-subsync-'));
    const twoDaysAgo = (Date.now() - 2 * 24 * 60 * 60 * 1000) / 1000;
    fs.utimesSync(staleDir, twoDaysAgo, twoDaysAgo);

    // Extraction of an embedded target plus the retimed copy mpv loaded.
    const runDir = fs.mkdtempSync(path.join(isolatedTmp, 'subminer-subsync-'));
    const extractedPath = path.join(runDir, 'track_2.ass');
    const retimedPath = path.join(runDir, 'track_2_retimed.ass');
    fs.writeFileSync(extractedPath, 'original');
    fs.writeFileSync(retimedPath, 'retimed');

    cleanupTemporaryFile({ path: extractedPath, temporary: true });
    assert.deepEqual(fs.readdirSync(runDir), ['track_2_retimed.ass']);

    // An old dir whose file mpv still plays survives the sweep.
    const playingDir = fs.mkdtempSync(path.join(isolatedTmp, 'subminer-subsync-'));
    const playingPath = path.join(playingDir, 'track_4_retimed.srt');
    fs.writeFileSync(playingPath, 'still loaded');
    fs.utimesSync(playingDir, twoDaysAgo, twoDaysAgo);

    pruneRetainedSubsyncTempDirs([retimedPath, playingPath], { tmpRoot: isolatedTmp });
    assert.equal(fs.existsSync(runDir), true, 'mpv still lists the retimed file');
    assert.equal(fs.existsSync(staleDir), false, 'stale dirs from old sessions are swept');
    assert.equal(fs.existsSync(playingDir), true, 'stale but referenced dirs are kept');

    pruneRetainedSubsyncTempDirs(['/media/ep02.ja.srt'], { tmpRoot: isolatedTmp });
    assert.equal(fs.existsSync(runDir), false, 'dropped once mpv no longer lists it');
  } finally {
    fs.rmSync(isolatedTmp, { recursive: true, force: true });
  }
});

test('cleanupTemporaryFile removes a reference extraction and its dir entirely', () => {
  const dir = fs.mkdtempSync(path.join(os.tmpdir(), 'subminer-subsync-'));
  const extractedPath = path.join(dir, 'track_3.srt');
  fs.writeFileSync(extractedPath, 'reference');

  cleanupTemporaryFile({ path: extractedPath, temporary: true });
  assert.equal(fs.existsSync(dir), false);
});

const SUBTITLE_URL = 'https://subs.example.test/abc/abc_und_2.ass';
// What mpv's ytdl_hook passes to sub-add for a yt-dlp subtitle.
const YTDL_SUBTITLE_EDL = `edl://!no_clip;!delay_open,media_type=sub,codec=ass;%${SUBTITLE_URL.length}%${SUBTITLE_URL}`;

test('extractSubtitleTrackToFile downloads a streamed external subtitle with the stream headers', async () => {
  const body = '[Script Info]\nScriptType: v4.00+\n';
  const requested: Array<{ url: string; headers: HeadersInit | undefined }> = [];
  const httpHeaders = { Referer: 'https://player.example.test/' };
  const extraction = await extractSubtitleTrackToFile(
    'ffmpeg',
    { videoPath: 'https://reanime.example.test/watch/show?ep=4', httpHeaders },
    { id: 3, type: 'sub', external: true, codec: 'ass', 'external-filename': YTDL_SUBTITLE_EDL },
    {
      fetchImpl: (async (url: string | URL | Request, init?: RequestInit) => {
        requested.push({ url: String(url), headers: init?.headers });
        return new Response(body);
      }) as typeof fetch,
    },
  );
  try {
    assert.deepEqual(requested, [{ url: SUBTITLE_URL, headers: httpHeaders }]);
    assert.equal(extraction.temporary, true);
    assert.equal(path.basename(extraction.path), 'track_3.ass');
    assert.equal(fs.readFileSync(extraction.path, 'utf8'), body);
  } finally {
    cleanupTemporaryFile(extraction);
  }
});

test('extractSubtitleTrackToFile stops downloading a streamed subtitle past the size cap', async () => {
  const chunk = new Uint8Array(1024 * 1024);
  let chunksSent = 0;
  const endless = new ReadableStream<Uint8Array>({
    pull(controller) {
      chunksSent += 1;
      controller.enqueue(chunk);
    },
  });
  await assert.rejects(
    extractSubtitleTrackToFile(
      'ffmpeg',
      { videoPath: 'https://reanime.example.test/watch/show?ep=4' },
      { id: 3, type: 'sub', external: true, codec: 'ass', 'external-filename': YTDL_SUBTITLE_EDL },
      { fetchImpl: (async () => new Response(endless)) as typeof fetch },
    ),
    /response too large/,
  );
  assert.ok(chunksSent < 70, `read ${chunksSent} MiB before stopping`);
});

test('extractSubtitleTrackToFile resolves a file:// external subtitle to the file in place', async () => {
  const dir = fs.mkdtempSync(path.join(os.tmpdir(), 'subsync-file-url-'));
  try {
    const subtitlePath = path.join(dir, 'ep01.srt');
    fs.writeFileSync(subtitlePath, '1\n00:00:01,000 --> 00:00:02,000\nhi\n');
    const media = { videoPath: path.join(dir, 'ep01.mkv') };
    const extraction = await extractSubtitleTrackToFile('ffmpeg', media, {
      id: 2,
      type: 'sub',
      external: true,
      codec: 'subrip',
      'external-filename': pathToFileURL(subtitlePath).href,
    });
    assert.deepEqual(extraction, { path: subtitlePath, temporary: false });
  } finally {
    fs.rmSync(dir, { recursive: true, force: true });
  }
});

test('extractSubtitleTrackToFile reports a failed subtitle download with its status, not its URL', async () => {
  await assert.rejects(
    extractSubtitleTrackToFile(
      'ffmpeg',
      { videoPath: 'https://reanime.example.test/watch/show?ep=4' },
      { id: 3, type: 'sub', external: true, codec: 'ass', 'external-filename': YTDL_SUBTITLE_EDL },
      { fetchImpl: (async () => new Response('', { status: 403 })) as typeof fetch },
    ),
    (error: Error) => error.message.includes('HTTP 403') && !error.message.includes(SUBTITLE_URL),
  );
});
