import test from 'node:test';
import assert from 'node:assert/strict';
import * as fs from 'fs';
import * as os from 'os';
import * as path from 'path';
import { pathToFileURL } from 'url';
import {
  TriggerSubsyncFromConfigDeps,
  openSubsyncManualPicker,
  runSubsyncManual,
  triggerSubsyncFromConfig,
} from './subsync';
import { clearAudioSpeechCache, getCachedEmbeddedSubtitles } from '../../subsync/audio-speech';
import type { SubsyncManualPayload } from '../../types';

function makeDeps(
  overrides: Partial<TriggerSubsyncFromConfigDeps> = {},
): TriggerSubsyncFromConfigDeps {
  const mpvClient = {
    connected: true,
    currentAudioStreamIndex: null,
    send: () => {},
    requestProperty: async (name: string) => {
      if (name === 'path') return '/tmp/video.mkv';
      if (name === 'sid') return 1;
      if (name === 'secondary-sid') return null;
      if (name === 'track-list') {
        return [
          { id: 1, type: 'sub', selected: true, lang: 'jpn' },
          {
            id: 2,
            type: 'sub',
            selected: false,
            external: true,
            lang: 'eng',
            'external-filename': '/tmp/ref.srt',
          },
          { id: 3, type: 'audio', selected: true, 'ff-index': 1 },
        ];
      }
      return null;
    },
  };

  return {
    getMpvClient: () => mpvClient,
    getResolvedConfig: () => ({
      alassPath: '/usr/bin/alass',
      ffsubsyncPath: '/usr/bin/ffsubsync',
      ffmpegPath: '/usr/bin/ffmpeg',
    }),
    isSubsyncInProgress: () => false,
    setSubsyncInProgress: () => {},
    showMpvOsd: () => {},
    runWithSubsyncSpinner: async <T>(task: () => Promise<T>) => task(),
    openManualPicker: () => {},
    ...overrides,
  };
}

test('triggerSubsyncFromConfig returns early when already in progress', async () => {
  const osd: string[] = [];
  await triggerSubsyncFromConfig(
    makeDeps({
      isSubsyncInProgress: () => true,
      showMpvOsd: (text) => {
        osd.push(text);
      },
    }),
  );
  assert.deepEqual(osd, ['Subsync already running']);
});

test('triggerSubsyncFromConfig opens manual picker', async () => {
  const osd: string[] = [];
  let payloadTrackCount = 0;
  let ffsubsyncAvailable: boolean | null = null;
  let payloadMediaPath: string | null | undefined = undefined;
  let inProgressState: boolean | null = null;

  await triggerSubsyncFromConfig(
    makeDeps({
      getResolvedConfig: () => ({
        mode: 'manual',
        alassPath: process.execPath,
        ffsubsyncPath: process.execPath,
        ffmpegPath: process.execPath,
      }),
      openManualPicker: (payload) => {
        payloadTrackCount = payload.subtitleTracks.length;
        ffsubsyncAvailable = payload.ffsubsyncAvailable;
        payloadMediaPath = payload.mediaPath;
      },
      showMpvOsd: (text) => {
        osd.push(text);
      },
      setSubsyncInProgress: (value) => {
        inProgressState = value;
      },
    }),
  );

  assert.equal(payloadTrackCount, 2);
  assert.equal(ffsubsyncAvailable, true);
  assert.equal(payloadMediaPath, '/tmp/video.mkv');
  assert.ok(osd.includes('Subsync: choose engine and subtitles'));
  assert.equal(inProgressState, false);
});

test('triggerSubsyncFromConfig marks ffsubsync unavailable for remote media paths', async () => {
  let ffsubsyncAvailable: boolean | null = null;

  await triggerSubsyncFromConfig(
    makeDeps({
      getMpvClient: () => ({
        connected: true,
        currentAudioStreamIndex: null,
        send: () => {},
        requestProperty: async (name: string) => {
          if (name === 'path') return 'https://jellyfin.example/Videos/movie/stream.mkv';
          if (name === 'sid') return 1;
          if (name === 'secondary-sid') return null;
          if (name === 'track-list') {
            return [
              { id: 1, type: 'sub', selected: true, lang: 'jpn' },
              {
                id: 2,
                type: 'sub',
                selected: false,
                external: true,
                lang: 'eng',
                'external-filename': 'https://jellyfin.example/subs/eng.srt',
              },
            ];
          }
          return null;
        },
      }),
      openManualPicker: (payload) => {
        ffsubsyncAvailable = payload.ffsubsyncAvailable;
      },
    }),
  );

  assert.equal(ffsubsyncAvailable, false);
});

test('triggerSubsyncFromConfig dedupes repeated subtitle source tracks', async () => {
  let payloadTrackCount = 0;

  await triggerSubsyncFromConfig(
    makeDeps({
      getMpvClient: () => ({
        connected: true,
        currentAudioStreamIndex: null,
        send: () => {},
        requestProperty: async (name: string) => {
          if (name === 'path') return '/tmp/video.mkv';
          if (name === 'sid') return 1;
          if (name === 'secondary-sid') return 2;
          if (name === 'track-list') {
            return [
              { id: 1, type: 'sub', selected: true, lang: 'jpn' },
              {
                id: 2,
                type: 'sub',
                selected: true,
                external: true,
                lang: 'eng',
                'external-filename': '/tmp/ref.srt',
              },
              {
                id: 3,
                type: 'sub',
                selected: false,
                external: true,
                lang: 'eng',
                'external-filename': '/tmp/ref.srt',
              },
            ];
          }
          return null;
        },
      }),
      openManualPicker: (payload) => {
        payloadTrackCount = payload.subtitleTracks.length;
      },
    }),
  );

  assert.equal(payloadTrackCount, 2);
});

test('triggerSubsyncFromConfig keeps both active tracks when they share a file', async () => {
  let payload: SubsyncManualPayload | null = null;

  await triggerSubsyncFromConfig(
    makeDeps({
      getMpvClient: () => ({
        connected: true,
        currentAudioStreamIndex: null,
        send: () => {},
        requestProperty: async (name: string) => {
          if (name === 'path') return '/tmp/video.mkv';
          if (name === 'sid') return 1;
          if (name === 'secondary-sid') return 2;
          if (name === 'track-list') {
            // mpv appends a duplicate entry when the same file is re-added, so
            // the primary and secondary slots can point at one path.
            return [
              {
                id: 1,
                type: 'sub',
                selected: true,
                external: true,
                'external-filename': '/tmp/ref.srt',
              },
              {
                id: 2,
                type: 'sub',
                selected: true,
                external: true,
                'external-filename': '/tmp/ref.srt',
              },
              {
                id: 3,
                type: 'sub',
                selected: false,
                external: true,
                'external-filename': '/tmp/ref.srt',
              },
            ];
          }
          return null;
        },
      }),
      openManualPicker: (nextPayload) => {
        payload = nextPayload;
      },
    }),
  );

  assert.ok(payload);
  const resolved = payload as SubsyncManualPayload;
  assert.deepEqual(
    resolved.subtitleTracks.map((track) => track.id),
    [1, 2],
  );
  assert.equal(resolved.defaultReferenceTrackId, 2);
  assert.equal(resolved.defaultTargetTrackId, 1);
});

test('triggerSubsyncFromConfig reports failures to OSD', async () => {
  const osd: string[] = [];
  await triggerSubsyncFromConfig(
    makeDeps({
      getMpvClient: () => null,
      showMpvOsd: (text) => {
        osd.push(text);
      },
    }),
  );

  assert.ok(osd.some((line) => line.startsWith('Subsync failed: MPV not connected')));
});

test('runSubsyncManual requires a reference track for alass', async () => {
  const result = await runSubsyncManual({ engine: 'alass', referenceTrackId: null }, makeDeps());

  assert.deepEqual(result, {
    ok: false,
    message: 'Select a reference subtitle track for alass',
  });
});

test('runSubsyncManual rejects alass when reference and target are the same track', async () => {
  const result = await runSubsyncManual(
    { engine: 'alass', referenceTrackId: 2, targetTrackId: 2 },
    makeDeps(),
  );

  assert.deepEqual(result, {
    ok: false,
    message: 'Reference and out-of-sync subtitles must be different tracks',
  });
});

test('runSubsyncManual rejects an unknown target track', async () => {
  const result = await runSubsyncManual(
    { engine: 'alass', referenceTrackId: 2, targetTrackId: 99 },
    makeDeps(),
  );

  assert.deepEqual(result, {
    ok: false,
    message: 'Select the out-of-sync subtitle track to retime',
  });
});

test('runSubsyncManual rejects the video reference for remote media', async () => {
  const result = await runSubsyncManual(
    { engine: 'alass', referenceMode: 'video' },
    makeDeps({
      getMpvClient: () => ({
        connected: true,
        currentAudioStreamIndex: null,
        send: () => {},
        requestProperty: async (name: string) => {
          if (name === 'path') return 'https://jellyfin.example/Videos/movie/stream.mkv';
          if (name === 'sid') return 1;
          if (name === 'secondary-sid') return null;
          if (name === 'track-list') {
            return [{ id: 1, type: 'sub', selected: true, lang: 'jpn' }];
          }
          return null;
        },
      }),
    }),
  );

  assert.equal(result.ok, false);
  assert.match(result.message, /cannot use a stream URL as reference/);
});

test('openSubsyncManualPicker defaults the reference to the secondary subtitle track', async () => {
  let payload: SubsyncManualPayload | null = null;

  await triggerSubsyncFromConfig(
    makeDeps({
      getMpvClient: () => ({
        connected: true,
        currentAudioStreamIndex: null,
        send: () => {},
        requestProperty: async (name: string) => {
          if (name === 'path') return '/tmp/video.mkv';
          if (name === 'sid') return 1;
          if (name === 'secondary-sid') return 3;
          if (name === 'track-list') {
            return [
              { id: 1, type: 'sub', selected: true, lang: 'jpn' },
              {
                id: 2,
                type: 'sub',
                selected: false,
                external: true,
                lang: 'eng',
                'external-filename': '/tmp/other.srt',
              },
              {
                id: 3,
                type: 'sub',
                selected: true,
                external: true,
                lang: 'eng',
                'external-filename': '/tmp/secondary.srt',
              },
            ];
          }
          return null;
        },
      }),
      openManualPicker: (nextPayload) => {
        payload = nextPayload;
      },
    }),
  );

  assert.ok(payload);
  const resolved = payload as SubsyncManualPayload;
  assert.deepEqual(
    resolved.subtitleTracks.map((track) => track.id),
    [1, 2, 3],
  );
  assert.equal(resolved.defaultReferenceTrackId, 3);
  assert.equal(resolved.defaultTargetTrackId, 1);
  assert.equal(resolved.videoReferenceAvailable, true);
});

test('openSubsyncManualPicker never defaults to a reference missing from the track list', async () => {
  let payload: SubsyncManualPayload | null = null;

  await triggerSubsyncFromConfig(
    makeDeps({
      getMpvClient: () => ({
        connected: true,
        currentAudioStreamIndex: null,
        send: () => {},
        requestProperty: async (name: string) => {
          if (name === 'path') return '/tmp/video.mkv';
          if (name === 'sid') return 1;
          if (name === 'secondary-sid') return 2;
          if (name === 'track-list') {
            return [
              { id: 1, type: 'sub', selected: true, lang: 'jpn' },
              // Secondary track with no usable file path: filtered out of the picker.
              { id: 2, type: 'sub', selected: true, external: true, 'external-filename': '' },
              { id: 3, type: 'sub', selected: false, lang: 'eng' },
            ];
          }
          return null;
        },
      }),
      openManualPicker: (nextPayload) => {
        payload = nextPayload;
      },
    }),
  );

  assert.ok(payload);
  const resolved = payload as SubsyncManualPayload;
  assert.deepEqual(
    resolved.subtitleTracks.map((track) => track.id),
    [1, 3],
  );
  assert.equal(resolved.defaultReferenceTrackId, 3);
});

test('triggerSubsyncFromConfig does not validate sync tool paths before manual selection', async () => {
  const osd: string[] = [];
  const inProgress: boolean[] = [];
  let payloadTrackCount = 0;

  await triggerSubsyncFromConfig(
    makeDeps({
      getResolvedConfig: () => ({
        alassPath: '/missing/alass',
        ffsubsyncPath: '/missing/ffsubsync',
        ffmpegPath: '/missing/ffmpeg',
      }),
      setSubsyncInProgress: (value) => {
        inProgress.push(value);
      },
      openManualPicker: (payload) => {
        payloadTrackCount = payload.subtitleTracks.length;
      },
      showMpvOsd: (text) => {
        osd.push(text);
      },
    }),
  );

  assert.deepEqual(inProgress, [true, false]);
  assert.equal(payloadTrackCount, 2);
  assert.deepEqual(osd, ['Subsync: choose engine and subtitles']);
});

function writeExecutableScript(filePath: string, content: string): void {
  fs.writeFileSync(filePath, content, { encoding: 'utf8', mode: 0o755 });
  fs.chmodSync(filePath, 0o755);
}

function toShellPath(filePath: string): string {
  if (process.platform !== 'win32') {
    return filePath;
  }

  return filePath.replace(/\\/g, '/').replace(/^([A-Za-z]):\//, (_, driveLetter: string) => {
    return `/mnt/${driveLetter.toLowerCase()}/`;
  });
}

function fromShellPath(filePath: string): string {
  if (process.platform !== 'win32') {
    return filePath;
  }

  return filePath
    .replace(/^\/mnt\/([a-z])\//, (_, driveLetter: string) => {
      return `${driveLetter.toUpperCase()}:/`;
    })
    .replace(/\//g, '\\');
}

test('runSubsyncManual keeps the original when an external engine writes an empty file', async () => {
  const tmpDir = fs.mkdtempSync(path.join(os.tmpdir(), 'subsync-empty-engine-output-'));
  const ffsubsyncPath = path.join(tmpDir, 'ffsubsync.sh');
  const videoPath = path.join(tmpDir, 'video.mkv');
  const primaryPath = path.join(tmpDir, 'primary.srt');
  const original = '1\n00:00:05,000 --> 00:00:06,000\noriginal\n';
  fs.writeFileSync(videoPath, 'video');
  fs.writeFileSync(primaryPath, original);
  writeExecutableScript(
    ffsubsyncPath,
    `#!/bin/sh\nout=""\nprev=""\nfor arg in "$@"; do\n  if [ "$prev" = "-o" ]; then out="$arg"; fi\n  prev="$arg"\ndone\n: > "$out"\nexit 0\n`,
  );
  const sentCommands: Array<Array<string | number>> = [];
  const deps = makeDeps({
    getMpvClient: () => ({
      connected: true,
      currentAudioStreamIndex: null,
      send: (payload) => {
        sentCommands.push(payload.command);
      },
      requestProperty: async (name: string) => {
        if (name === 'path') return videoPath;
        if (name === 'sid') return 1;
        if (name === 'secondary-sid') return null;
        if (name === 'track-list') {
          return [
            {
              id: 1,
              type: 'sub',
              selected: true,
              external: true,
              'external-filename': primaryPath,
            },
          ];
        }
        return null;
      },
    }),
    getResolvedConfig: () => ({
      alassPath: '/missing/alass',
      ffsubsyncPath,
      ffmpegPath: '/missing/ffmpeg',
      replace: true,
    }),
  });

  const result = await runSubsyncManual({ engine: 'ffsubsync' }, deps);
  assert.equal(result.ok, false);
  assert.match(result.message, /no readable subtitle cues/);
  assert.equal(fs.readFileSync(primaryPath, 'utf8'), original);
  assert.equal(sentCommands.length, 0);
});

test('runSubsyncManual ignores the ff-index of an external audio track', async () => {
  const tmpDir = fs.mkdtempSync(path.join(os.tmpdir(), 'subsync-external-audio-'));
  const ffsubsyncLogPath = path.join(tmpDir, 'ffsubsync-args.log');
  const ffsubsyncPath = path.join(tmpDir, 'ffsubsync.sh');
  const videoPath = path.join(tmpDir, 'video.mkv');
  const primaryPath = path.join(tmpDir, 'primary.srt');
  fs.writeFileSync(videoPath, 'video');
  fs.writeFileSync(primaryPath, 'sub');
  writeExecutableScript(
    ffsubsyncPath,
    `#!/bin/sh\n: > "${toShellPath(ffsubsyncLogPath)}"\nfor arg in "$@"; do printf '%s\\n' "$arg" >> "${toShellPath(ffsubsyncLogPath)}"; done\nout=""\nprev=""\nfor arg in "$@"; do\n  if [ "$prev" = "-o" ]; then out="$arg"; fi\n  prev="$arg"\ndone\nif [ -n "$out" ]; then printf "1\\n00:00:01,000 --> 00:00:02,000\\nhi\\n" > "$out"; fi\nexit 0\n`,
  );

  const deps = makeDeps({
    getMpvClient: () => ({
      connected: true,
      // ff-index 1 inside the dub file, not inside video.mkv
      currentAudioStreamIndex: 1,
      send: () => {},
      requestProperty: async (name: string) => {
        if (name === 'path') return videoPath;
        if (name === 'sid') return 1;
        if (name === 'secondary-sid') return null;
        if (name === 'track-list') {
          return [
            {
              id: 1,
              type: 'sub',
              selected: true,
              external: true,
              'external-filename': primaryPath,
            },
            {
              id: 3,
              type: 'audio',
              selected: true,
              external: true,
              'ff-index': 1,
              'external-filename': path.join(tmpDir, 'dub.mka'),
            },
          ];
        }
        return null;
      },
    }),
    getResolvedConfig: () => ({
      alassPath: '/missing/alass',
      ffsubsyncPath,
      ffmpegPath: '/missing/ffmpeg',
    }),
  });

  const result = await runSubsyncManual({ engine: 'ffsubsync' }, deps);
  assert.equal(result.ok, true);
  const ffArgs = fs.readFileSync(ffsubsyncLogPath, 'utf8').trim().split('\n');
  assert.equal(ffArgs.includes('--reference-stream'), false);
});

test('runSubsyncManual constructs ffsubsync command and returns success', async () => {
  const tmpDir = fs.mkdtempSync(path.join(os.tmpdir(), 'subsync-ffsubsync-'));
  const ffsubsyncLogPath = path.join(tmpDir, 'ffsubsync-args.log');
  const ffsubsyncPath = path.join(tmpDir, 'ffsubsync.sh');
  const ffmpegPath = path.join(tmpDir, 'ffmpeg.sh');
  const alassPath = path.join(tmpDir, 'alass.sh');
  const videoPath = path.join(tmpDir, 'video.mkv');
  const primaryPath = path.join(tmpDir, 'primary.srt');

  fs.writeFileSync(videoPath, 'video');
  fs.writeFileSync(primaryPath, 'sub');
  writeExecutableScript(ffmpegPath, '#!/bin/sh\nexit 0\n');
  writeExecutableScript(alassPath, '#!/bin/sh\nexit 0\n');
  writeExecutableScript(
    ffsubsyncPath,
    `#!/bin/sh\n: > "${toShellPath(ffsubsyncLogPath)}"\nfor arg in "$@"; do printf '%s\\n' "$arg" >> "${toShellPath(ffsubsyncLogPath)}"; done\nout=\"\"\nprev=\"\"\nfor arg in \"$@\"; do\n  if [ \"$prev\" = \"-o\" ]; then out=\"$arg\"; fi\n  prev=\"$arg\"\ndone\nif [ -n \"$out\" ]; then printf \"1\\n00:00:01,000 --> 00:00:02,000\\nhi\\n\" > \"$out\"; fi\nexit 0\n`,
  );

  const sentCommands: Array<Array<string | number>> = [];
  const deps = makeDeps({
    getMpvClient: () => ({
      connected: true,
      currentAudioStreamIndex: 2,
      send: (payload) => {
        sentCommands.push(payload.command);
      },
      requestProperty: async (name: string) => {
        if (name === 'path') return videoPath;
        if (name === 'sid') return 1;
        if (name === 'secondary-sid') return null;
        if (name === 'track-list') {
          return [
            {
              id: 1,
              type: 'sub',
              selected: true,
              external: true,
              'external-filename': primaryPath,
            },
          ];
        }
        return null;
      },
    }),
    getResolvedConfig: () => ({
      alassPath,
      ffsubsyncPath,
      ffmpegPath,
    }),
  });

  const result = await runSubsyncManual({ engine: 'ffsubsync' }, deps);

  assert.equal(result.ok, true);
  assert.equal(result.message, 'Subtitle synchronized with ffsubsync');
  const ffArgs = fs.readFileSync(ffsubsyncLogPath, 'utf8').trim().split('\n');
  assert.equal(ffArgs[0], toShellPath(videoPath));
  assert.ok(ffArgs.includes('-i'));
  assert.ok(ffArgs.includes(toShellPath(primaryPath)));
  assert.ok(ffArgs.includes('--reference-stream'));
  assert.ok(ffArgs.includes('0:2'));
  const ffOutputFlagIndex = ffArgs.indexOf('-o');
  assert.equal(ffOutputFlagIndex >= 0, true);
  const stagedArg = ffArgs[ffOutputFlagIndex + 1]!;
  assert.equal(path.dirname(fromShellPath(stagedArg)), tmpDir);
  assert.equal(path.extname(stagedArg), '.srt');
  assert.notEqual(stagedArg, toShellPath(primaryPath));
  assert.equal(fs.existsSync(fromShellPath(stagedArg)), false);
  assert.equal(fs.existsSync(primaryPath), true);
  assert.deepEqual(sentCommands[0], ['sub-add', primaryPath]);
  assert.deepEqual(sentCommands[1], ['set_property', 'sub-delay', 0]);
});

test('runSubsyncManual writes deterministic _retimed filename when replace is false', async () => {
  const tmpDir = fs.mkdtempSync(path.join(os.tmpdir(), 'subsync-ffsubsync-no-replace-'));
  const ffsubsyncLogPath = path.join(tmpDir, 'ffsubsync-args.log');
  const ffsubsyncPath = path.join(tmpDir, 'ffsubsync.sh');
  const ffmpegPath = path.join(tmpDir, 'ffmpeg.sh');
  const alassPath = path.join(tmpDir, 'alass.sh');
  const videoPath = path.join(tmpDir, 'video.mkv');
  const primaryPath = path.join(tmpDir, 'episode.ja.srt');

  fs.writeFileSync(videoPath, 'video');
  fs.writeFileSync(primaryPath, 'sub');
  writeExecutableScript(ffmpegPath, '#!/bin/sh\nexit 0\n');
  writeExecutableScript(alassPath, '#!/bin/sh\nexit 0\n');
  writeExecutableScript(
    ffsubsyncPath,
    `#!/bin/sh\n: > "${toShellPath(ffsubsyncLogPath)}"\nfor arg in "$@"; do printf '%s\\n' "$arg" >> "${toShellPath(ffsubsyncLogPath)}"; done\nout=\"\"\nprev=\"\"\nfor arg in \"$@\"; do\n  if [ \"$prev\" = \"-o\" ]; then out=\"$arg\"; fi\n  prev=\"$arg\"\ndone\nif [ -n \"$out\" ]; then printf \"1\\n00:00:01,000 --> 00:00:02,000\\nhi\\n\" > \"$out\"; fi\nexit 0\n`,
  );

  const deps = makeDeps({
    getMpvClient: () => ({
      connected: true,
      currentAudioStreamIndex: null,
      send: () => {},
      requestProperty: async (name: string) => {
        if (name === 'path') return videoPath;
        if (name === 'sid') return 1;
        if (name === 'secondary-sid') return null;
        if (name === 'track-list') {
          return [
            {
              id: 1,
              type: 'sub',
              selected: true,
              external: true,
              'external-filename': primaryPath,
            },
          ];
        }
        return null;
      },
    }),
    getResolvedConfig: () => ({
      alassPath,
      ffsubsyncPath,
      ffmpegPath,
      replace: false,
    }),
  });

  const result = await runSubsyncManual({ engine: 'ffsubsync' }, deps);

  assert.equal(result.ok, true);
  const ffArgs = fs.readFileSync(ffsubsyncLogPath, 'utf8').trim().split('\n');
  const ffOutputFlagIndex = ffArgs.indexOf('-o');
  assert.equal(ffOutputFlagIndex >= 0, true);
  const stagedOutputArg = ffArgs[ffOutputFlagIndex + 1]!;
  const expectedRetimedPath = path.join(tmpDir, 'episode.ja_retimed.srt');
  assert.equal(path.dirname(fromShellPath(stagedOutputArg)), tmpDir);
  assert.equal(path.extname(stagedOutputArg), '.srt');
  assert.equal(fs.existsSync(fromShellPath(stagedOutputArg)), false);
  assert.equal(fs.existsSync(expectedRetimedPath), true);
});

test('runSubsyncManual reports ffsubsync command failures with details', async () => {
  const tmpDir = fs.mkdtempSync(path.join(os.tmpdir(), 'subsync-ffsubsync-failure-'));
  const ffsubsyncPath = path.join(tmpDir, 'ffsubsync.sh');
  const ffmpegPath = path.join(tmpDir, 'ffmpeg.sh');
  const alassPath = path.join(tmpDir, 'alass.sh');
  const videoPath = path.join(tmpDir, 'video.mkv');
  const primaryPath = path.join(tmpDir, 'primary.srt');

  fs.writeFileSync(videoPath, 'video');
  fs.writeFileSync(primaryPath, 'sub');
  writeExecutableScript(ffmpegPath, '#!/bin/sh\nexit 0\n');
  writeExecutableScript(alassPath, '#!/bin/sh\nexit 0\n');
  writeExecutableScript(ffsubsyncPath, '#!/bin/sh\necho "reference audio missing" >&2\nexit 1\n');

  const deps = makeDeps({
    getMpvClient: () => ({
      connected: true,
      currentAudioStreamIndex: null,
      send: () => {},
      requestProperty: async (name: string) => {
        if (name === 'path') return videoPath;
        if (name === 'sid') return 1;
        if (name === 'secondary-sid') return null;
        if (name === 'track-list') {
          return [
            {
              id: 1,
              type: 'sub',
              selected: true,
              external: true,
              'external-filename': primaryPath,
            },
          ];
        }
        return null;
      },
    }),
    getResolvedConfig: () => ({
      alassPath,
      ffsubsyncPath,
      ffmpegPath,
    }),
  });

  const result = await runSubsyncManual({ engine: 'ffsubsync' }, deps);

  assert.equal(result.ok, false);
  assert.equal(result.message.startsWith('ffsubsync synchronization failed'), true);
  assert.match(result.message, /code=1/);
  assert.match(result.message, /reference audio missing/);
});

test('runSubsyncManual constructs alass command and returns failure on non-zero exit', async () => {
  const tmpDir = fs.mkdtempSync(path.join(os.tmpdir(), 'subsync-alass-'));
  const alassLogPath = path.join(tmpDir, 'alass-args.log');
  const alassPath = path.join(tmpDir, 'alass.sh');
  const ffmpegPath = path.join(tmpDir, 'ffmpeg.sh');
  const ffsubsyncPath = path.join(tmpDir, 'ffsubsync.sh');
  const videoPath = path.join(tmpDir, 'video.mkv');
  const primaryPath = path.join(tmpDir, 'primary.srt');
  const sourcePath = path.join(tmpDir, 'source.srt');

  fs.writeFileSync(videoPath, 'video');
  fs.writeFileSync(primaryPath, 'sub');
  fs.writeFileSync(sourcePath, 'sub2');
  writeExecutableScript(ffmpegPath, '#!/bin/sh\nexit 0\n');
  writeExecutableScript(ffsubsyncPath, '#!/bin/sh\nexit 0\n');
  writeExecutableScript(
    alassPath,
    `#!/bin/sh\n: > "${toShellPath(alassLogPath)}"\nfor arg in "$@"; do printf '%s\\n' "$arg" >> "${toShellPath(alassLogPath)}"; done\nexit 1\n`,
  );

  const deps = makeDeps({
    getMpvClient: () => ({
      connected: true,
      currentAudioStreamIndex: null,
      send: () => {},
      requestProperty: async (name: string) => {
        if (name === 'path') return videoPath;
        if (name === 'sid') return 1;
        if (name === 'secondary-sid') return null;
        if (name === 'track-list') {
          return [
            {
              id: 1,
              type: 'sub',
              selected: true,
              external: true,
              'external-filename': primaryPath,
            },
            {
              id: 2,
              type: 'sub',
              selected: false,
              external: true,
              'external-filename': sourcePath,
            },
          ];
        }
        return null;
      },
    }),
    getResolvedConfig: () => ({
      alassPath,
      ffsubsyncPath,
      ffmpegPath,
    }),
  });

  const result = await runSubsyncManual({ engine: 'alass', referenceTrackId: 2 }, deps);

  assert.equal(result.ok, false);
  assert.equal(typeof result.message, 'string');
  assert.equal(result.message.startsWith('alass synchronization failed'), true);
  const alassArgs = fs.readFileSync(alassLogPath, 'utf8').trim().split('\n');
  assert.equal(alassArgs[0], toShellPath(sourcePath));
  assert.equal(alassArgs[1], toShellPath(primaryPath));
});

function makeAlassSelectionDeps(tmpDir: string): {
  deps: TriggerSubsyncFromConfigDeps;
  alassLogPath: string;
  videoPath: string;
  primaryPath: string;
  sourcePath: string;
  sentCommands: Array<Array<string | number>>;
} {
  const alassLogPath = path.join(tmpDir, 'alass-args.log');
  const alassPath = path.join(tmpDir, 'alass.sh');
  const ffmpegPath = path.join(tmpDir, 'ffmpeg.sh');
  const ffsubsyncPath = path.join(tmpDir, 'ffsubsync.sh');
  const videoPath = path.join(tmpDir, 'video.mkv');
  const primaryPath = path.join(tmpDir, 'primary.srt');
  const sourcePath = path.join(tmpDir, 'source.srt');

  fs.writeFileSync(videoPath, 'video');
  fs.writeFileSync(primaryPath, 'sub');
  fs.writeFileSync(sourcePath, 'sub2');
  writeExecutableScript(ffmpegPath, '#!/bin/sh\nexit 0\n');
  writeExecutableScript(ffsubsyncPath, '#!/bin/sh\nexit 0\n');
  writeExecutableScript(
    alassPath,
    `#!/bin/sh\n: > "${toShellPath(alassLogPath)}"\nfor arg in "$@"; do printf '%s\\n' "$arg" >> "${toShellPath(alassLogPath)}"; done\nprintf "1\\n00:00:01,000 --> 00:00:02,000\\nhi\\n" > "$3"\nexit 0\n`,
  );

  const trackList: Array<Record<string, unknown>> = [
    { id: 1, type: 'sub', selected: true, external: true, 'external-filename': primaryPath },
    { id: 2, type: 'sub', selected: true, external: true, 'external-filename': sourcePath },
  ];
  const sentCommands: Array<Array<string | number>> = [];
  const deps = makeDeps({
    getMpvClient: () => ({
      connected: true,
      currentAudioStreamIndex: null,
      send: (payload) => {
        sentCommands.push(payload.command);
        if (payload.command[0] === 'sub-add' || payload.command[0] === 'sub_add') {
          trackList.push({
            id: trackList.length + 1,
            type: 'sub',
            selected: false,
            external: true,
            'external-filename': payload.command[1],
          });
        }
      },
      requestProperty: async (name: string) => {
        if (name === 'path') return videoPath;
        if (name === 'sid') return 1;
        if (name === 'secondary-sid') return 2;
        if (name === 'track-list') return trackList;
        return null;
      },
    }),
    getResolvedConfig: () => ({
      alassPath,
      ffsubsyncPath,
      ffmpegPath,
      replace: false,
    }),
  });

  return { deps, alassLogPath, videoPath, primaryPath, sourcePath, sentCommands };
}

test('runSubsyncManual uses the video file as alass reference when requested', async () => {
  const tmpDir = fs.mkdtempSync(path.join(os.tmpdir(), 'subsync-alass-video-ref-'));
  const { deps, alassLogPath, videoPath, primaryPath } = makeAlassSelectionDeps(tmpDir);

  const result = await runSubsyncManual({ engine: 'alass', referenceMode: 'video' }, deps);

  assert.equal(result.ok, true);
  const alassArgs = fs.readFileSync(alassLogPath, 'utf8').trim().split('\n');
  assert.equal(alassArgs[0], toShellPath(videoPath));
  assert.equal(alassArgs[1], toShellPath(primaryPath));
});

test('runSubsyncManual retimes the selected target track instead of the primary', async () => {
  const tmpDir = fs.mkdtempSync(path.join(os.tmpdir(), 'subsync-alass-target-'));
  const { deps, alassLogPath, primaryPath, sourcePath, sentCommands } =
    makeAlassSelectionDeps(tmpDir);

  const result = await runSubsyncManual(
    { engine: 'alass', referenceTrackId: 1, targetTrackId: 2 },
    deps,
  );

  assert.equal(result.ok, true);
  const alassArgs = fs.readFileSync(alassLogPath, 'utf8').trim().split('\n');
  assert.equal(alassArgs[0], toShellPath(primaryPath));
  assert.equal(alassArgs[1], toShellPath(sourcePath));
  assert.equal(sentCommands[0]?.[0], 'sub-add');
  assert.equal(sentCommands[0]?.[2], 'auto');
});

test('runSubsyncManual keeps a retimed secondary track in the secondary slot', async () => {
  const tmpDir = fs.mkdtempSync(path.join(os.tmpdir(), 'subsync-alass-secondary-slot-'));
  const alassPath = path.join(tmpDir, 'alass.sh');
  const ffmpegPath = path.join(tmpDir, 'ffmpeg.sh');
  const ffsubsyncPath = path.join(tmpDir, 'ffsubsync.sh');
  const videoPath = path.join(tmpDir, 'video.mkv');
  const primaryPath = path.join(tmpDir, 'ja.srt');
  const secondaryPath = path.join(tmpDir, 'en.srt');
  const retimedPath = path.join(tmpDir, 'en_retimed.srt');

  fs.writeFileSync(videoPath, 'video');
  fs.writeFileSync(primaryPath, 'ja');
  fs.writeFileSync(secondaryPath, 'en');
  writeExecutableScript(ffmpegPath, '#!/bin/sh\nexit 0\n');
  writeExecutableScript(ffsubsyncPath, '#!/bin/sh\nexit 0\n');
  writeExecutableScript(
    alassPath,
    '#!/bin/sh\nprintf "1\\n00:00:01,000 --> 00:00:02,000\\nhi\\n" > "$3"\nexit 0\n',
  );

  const trackList: Array<Record<string, unknown>> = [
    { id: 1, type: 'sub', selected: true, external: true, 'external-filename': primaryPath },
    { id: 2, type: 'sub', selected: true, external: true, 'external-filename': secondaryPath },
  ];
  const sentCommands: Array<Array<string | number>> = [];
  const deps = makeDeps({
    getMpvClient: () => ({
      connected: true,
      currentAudioStreamIndex: null,
      send: (payload) => {
        sentCommands.push(payload.command);
        if (payload.command[0] === 'sub-add') {
          trackList.push({
            id: 3,
            type: 'sub',
            selected: false,
            external: true,
            'external-filename': payload.command[1],
          });
        }
      },
      requestProperty: async (name: string) => {
        if (name === 'path') return videoPath;
        if (name === 'sid') return 1;
        if (name === 'secondary-sid') return 2;
        if (name === 'track-list') return trackList;
        return null;
      },
    }),
    getResolvedConfig: () => ({
      alassPath,
      ffsubsyncPath,
      ffmpegPath,
      replace: false,
    }),
  });

  const result = await runSubsyncManual(
    { engine: 'alass', referenceTrackId: 1, targetTrackId: 2 },
    deps,
  );

  assert.equal(result.ok, true);
  assert.deepEqual(sentCommands[0], ['sub-add', retimedPath, 'auto']);
  // The old delay is only dropped once the retimed track is selected.
  assert.deepEqual(sentCommands[1], ['set_property', 'secondary-sid', 3]);
  assert.deepEqual(sentCommands[2], ['set_property', 'secondary-sub-delay', 0]);
  assert.equal(
    sentCommands.some((command) => command[1] === 'sub-delay'),
    false,
  );
  assert.equal(
    sentCommands.some((command) => command[1] === 'sid'),
    false,
  );
  assert.equal(
    sentCommands.some((command) => command[1] === 'sid'),
    false,
  );
});

test('runSubsyncManual keeps internal alass source file alive until sync finishes', async () => {
  const tmpDir = fs.mkdtempSync(path.join(os.tmpdir(), 'subsync-alass-internal-source-'));
  const alassPath = path.join(tmpDir, 'alass.sh');
  const ffmpegPath = path.join(tmpDir, 'ffmpeg.sh');
  const ffsubsyncPath = path.join(tmpDir, 'ffsubsync.sh');
  const videoPath = path.join(tmpDir, 'video.mkv');
  const primaryPath = path.join(tmpDir, 'primary.srt');

  fs.writeFileSync(videoPath, 'video');
  fs.writeFileSync(primaryPath, 'sub');
  writeExecutableScript(ffsubsyncPath, '#!/bin/sh\nexit 0\n');
  writeExecutableScript(
    ffmpegPath,
    '#!/bin/sh\nout=""\nfor arg in "$@"; do out="$arg"; done\nif [ -n "$out" ]; then printf "1\\n00:00:01,000 --> 00:00:02,000\\nhi\\n" > "$out"; fi\nexit 0\n',
  );
  writeExecutableScript(
    alassPath,
    '#!/bin/sh\nsleep 0.2\nif [ ! -f "$1" ]; then echo "missing reference subtitle" >&2; exit 1; fi\nif [ ! -f "$2" ]; then echo "missing input subtitle" >&2; exit 1; fi\nprintf "1\\n00:00:01,000 --> 00:00:02,000\\nhi\\n" > "$3"\nexit 0\n',
  );

  const sentCommands: Array<Array<string | number>> = [];
  const deps = makeDeps({
    getMpvClient: () => ({
      connected: true,
      currentAudioStreamIndex: null,
      send: (payload) => {
        sentCommands.push(payload.command);
      },
      requestProperty: async (name: string) => {
        if (name === 'path') return videoPath;
        if (name === 'sid') return 1;
        if (name === 'secondary-sid') return null;
        if (name === 'track-list') {
          return [
            {
              id: 1,
              type: 'sub',
              selected: true,
              external: true,
              'external-filename': primaryPath,
            },
            {
              id: 2,
              type: 'sub',
              selected: false,
              external: false,
              'ff-index': 2,
              codec: 'ass',
            },
          ];
        }
        return null;
      },
    }),
    getResolvedConfig: () => ({
      alassPath,
      ffsubsyncPath,
      ffmpegPath,
    }),
  });

  const result = await runSubsyncManual({ engine: 'alass', referenceTrackId: 2 }, deps);

  assert.equal(result.ok, true);
  assert.equal(result.message, 'Subtitle synchronized with alass');
  assert.equal(sentCommands[0]?.[0], 'sub-add');
  assert.deepEqual(sentCommands[1], ['set_property', 'sub-delay', 0]);
});

test('runSubsyncManual resolves string sid values from mpv stream properties', async () => {
  const tmpDir = fs.mkdtempSync(path.join(os.tmpdir(), 'subsync-stream-sid-'));
  const ffsubsyncPath = path.join(tmpDir, 'ffsubsync.sh');
  const ffsubsyncLogPath = path.join(tmpDir, 'ffsubsync-args.log');
  const ffmpegPath = path.join(tmpDir, 'ffmpeg.sh');
  const alassPath = path.join(tmpDir, 'alass.sh');
  const videoPath = path.join(tmpDir, 'video.mkv');
  const primaryPath = path.join(tmpDir, 'primary.srt');

  fs.writeFileSync(videoPath, 'video');
  fs.writeFileSync(primaryPath, 'subtitle');
  writeExecutableScript(ffmpegPath, '#!/bin/sh\nexit 0\n');
  writeExecutableScript(alassPath, '#!/bin/sh\nexit 0\n');
  writeExecutableScript(
    ffsubsyncPath,
    `#!/bin/sh\nmkdir -p "${toShellPath(tmpDir)}"\n: > "${toShellPath(ffsubsyncLogPath)}"\nfor arg in "$@"; do printf '%s\\n' "$arg" >> "${toShellPath(ffsubsyncLogPath)}"; done\nprev=""\nout=""\nfor arg in "$@"; do\n  if [ "$prev" = "--reference-stream" ]; then :; fi\n  if [ "$prev" = "-o" ]; then out="$arg"; fi\n  prev="$arg"\ndone\nif [ -n "$out" ]; then printf "1\\n00:00:01,000 --> 00:00:02,000\\nhi\\n" > "$out"; fi`,
  );

  const deps = makeDeps({
    getMpvClient: () => ({
      connected: true,
      currentAudioStreamIndex: null,
      send: () => {},
      requestProperty: async (name: string) => {
        if (name === 'path') return videoPath;
        if (name === 'sid') return '1';
        if (name === 'secondary-sid') return '2';
        if (name === 'track-list') {
          return [
            {
              id: '1',
              type: 'sub',
              selected: true,
              external: true,
              'external-filename': primaryPath,
            },
          ];
        }
        return null;
      },
    }),
    getResolvedConfig: () => ({
      alassPath,
      ffsubsyncPath,
      ffmpegPath,
    }),
  });

  const result = await runSubsyncManual({ engine: 'ffsubsync' }, deps);

  assert.equal(result.ok, true);
  assert.equal(result.message, 'Subtitle synchronized with ffsubsync');
  const ffArgs = fs.readFileSync(ffsubsyncLogPath, 'utf8').trim().split('\n');
  const syncOutputIndex = ffArgs.indexOf('-o');
  assert.equal(syncOutputIndex >= 0, true);
  const outputPath = ffArgs[syncOutputIndex + 1];
  assert.equal(typeof outputPath, 'string');
  assert.ok(outputPath!.length > 0);
  assert.equal(fs.existsSync(fromShellPath(outputPath!)), false);
  assert.match(fs.readFileSync(primaryPath, 'utf8'), /00:00:01,000 --> 00:00:02,000/);
});

function generateSyntheticSpans(
  seedInit: bigint,
  step: bigint,
  limitSec = 900,
): Array<{ start: number; end: number }> {
  const out: Array<{ start: number; end: number }> = [];
  let seed = seedInit;
  const mask = (1n << 64n) - 1n;
  let t = 5.0;
  while (t < limitSec) {
    seed = (seed * 6364136223846793005n + step) & mask;
    const len = 0.8 + (Number(seed >> 33n) / Number(1n << 31n)) * 2.5;
    const gap = 0.5 + (Number((seed >> 13n) & 0xffffn) / 65536.0) * 3.5;
    out.push({ start: t, end: t + len });
    t += len + gap;
  }
  return out;
}

function fmtSrtTime(sec: number): string {
  const totalMs = Math.max(0, Math.round(sec * 1000));
  const ms = totalMs % 1000;
  const totalSec = Math.floor(totalMs / 1000);
  const s = totalSec % 60;
  const totalMin = Math.floor(totalSec / 60);
  const m = totalMin % 60;
  const h = Math.floor(totalMin / 60);
  return `${String(h).padStart(2, '0')}:${String(m).padStart(2, '0')}:${String(s).padStart(2, '0')},${String(ms).padStart(3, '0')}`;
}

function fmtAssTime(sec: number): string {
  const totalCs = Math.max(0, Math.round(sec * 100));
  const cs = totalCs % 100;
  const totalSec = Math.floor(totalCs / 100);
  const s = totalSec % 60;
  const totalMin = Math.floor(totalSec / 60);
  const m = totalMin % 60;
  const h = Math.floor(totalMin / 60);
  return `${h}:${String(m).padStart(2, '0')}:${String(s).padStart(2, '0')}.${String(cs).padStart(2, '0')}`;
}

function writeSrtFromSpans(
  filePath: string,
  spans: ReadonlyArray<{ start: number; end: number }>,
  shiftSec = 0,
): void {
  const content = spans
    .map(
      (span, idx) =>
        `${idx + 1}\n${fmtSrtTime(span.start + shiftSec)} --> ${fmtSrtTime(span.end + shiftSec)}\nセリフ ${idx + 1}\n`,
    )
    .join('\n');
  fs.writeFileSync(filePath, content, 'utf8');
}

function writeAssWithSignsFromSpans(
  filePath: string,
  spans: ReadonlyArray<{ start: number; end: number }>,
  shiftSec = 0,
): void {
  const lines = [
    '[Script Info]',
    'Title: Test',
    '',
    '[Events]',
    'Format: Layer, Start, End, Style, Name, MarginL, MarginR, MarginV, Effect, Text',
  ];
  for (let i = 0; i < spans.length; i += 1) {
    const s = spans[i]!;
    lines.push(
      `Dialogue: 0,${fmtAssTime(s.start + shiftSec)},${fmtAssTime(s.end + shiftSec)},Default,,0,0,0,,Line ${i + 1}`,
    );
  }
  // Add heavy stacked karaoke/song & sign noise that would confuse naive syncers.
  for (let k = 0; k < 10; k += 1) {
    lines.push(
      `Dialogue: 0,${fmtAssTime(910)},${fmtAssTime(990)},OPRomaji,,0,0,0,,{\\k20}song ${k}`,
    );
    lines.push(
      `Dialogue: 0,${fmtAssTime(20 + k * 5)},${fmtAssTime(24 + k * 5)},Sign,,0,0,0,,{\\pos(100,200)}Sign ${k}`,
    );
  }
  fs.writeFileSync(filePath, lines.join('\n'), 'utf8');
}

const speechPcmCache = new Map<string, Buffer>();
// 500 Hz at 8000 Hz sample rate repeats every 16 samples.
const BACKGROUND_CYCLE = Int16Array.from({ length: 16 }, (_, i) =>
  Math.round(Math.sin((2 * Math.PI * 500 * i) / 8000) * 120),
);

function writeSpeechPcmFile(
  pcmPath: string,
  spans: ReadonlyArray<{ start: number; end: number }>,
  durationSec = 920,
): void {
  const first = spans[0];
  const last = spans.at(-1);
  const cacheKey = `${durationSec}:${spans.length}:${first?.start ?? ''}:${first?.end ?? ''}:${last?.start ?? ''}:${last?.end ?? ''}`;
  let cached = speechPcmCache.get(cacheKey);
  if (!cached) {
    const sampleRate = 8000;
    const samples = new Int16Array(sampleRate * durationSec);
    for (let i = 0; i < samples.length; i += 1) {
      samples[i] = BACKGROUND_CYCLE[i & 15]!;
    }
    const twoPiOverSr = (2 * Math.PI) / sampleRate;
    for (const span of spans) {
      const sIdx = Math.max(0, Math.floor(span.start * sampleRate));
      const eIdx = Math.min(samples.length, Math.floor(span.end * sampleRate));
      for (let i = sIdx; i < eIdx; i += 1) {
        const w = i * twoPiOverSr;
        const sig = 0.5 * Math.sin(420 * w) + 0.3 * Math.sin(1150 * w) + 0.2 * Math.sin(2100 * w);
        samples[i] = Math.round(sig * 12000);
      }
    }
    cached = Buffer.from(samples.buffer);
    speechPcmCache.set(cacheKey, cached);
  }
  fs.writeFileSync(pcmPath, cached);
}

test('triggerSubsyncFromConfig automatically syncs with built-in alass and strips reference signs/songs', async () => {
  const tmpDir = fs.mkdtempSync(path.join(os.tmpdir(), 'subsync-auto-builtin-'));
  const videoPath = path.join(tmpDir, 'ep01.mkv');
  const targetPath = path.join(tmpDir, 'ep01.ja.srt');
  const refPath = path.join(tmpDir, 'ep01.en.ass');
  const spans = generateSyntheticSpans(7n, 1442695040888963407n, 900);

  fs.writeFileSync(videoPath, 'video');
  writeSrtFromSpans(targetPath, spans, 3.2);
  writeAssWithSignsFromSpans(refPath, spans, 0);

  let modalOpened = false;
  const osd: string[] = [];
  const sentCommands: Array<Array<string | number>> = [];

  await triggerSubsyncFromConfig(
    makeDeps({
      getMpvClient: () => ({
        connected: true,
        currentAudioStreamIndex: null,
        send: (payload) => {
          sentCommands.push(payload.command);
        },
        requestProperty: async (name: string) => {
          if (name === 'path') return videoPath;
          if (name === 'sid') return 1;
          if (name === 'secondary-sid') return 2;
          if (name === 'duration') return 1000;
          if (name === 'track-list') {
            return [
              {
                id: 1,
                type: 'sub',
                selected: true,
                external: true,
                lang: 'jpn',
                'external-filename': targetPath,
              },
              {
                id: 2,
                type: 'sub',
                selected: true,
                external: true,
                lang: 'eng',
                'external-filename': refPath,
              },
            ];
          }
          return null;
        },
      }),
      getResolvedConfig: () => ({
        mode: 'auto',
        alassPath: '/missing/alass',
        ffsubsyncPath: '/missing/ffsubsync',
        ffmpegPath: '/missing/ffmpeg',
        replace: false,
      }),
      openManualPicker: () => {
        modalOpened = true;
      },
      showMpvOsd: (text) => {
        osd.push(text);
      },
    }),
  );

  assert.equal(modalOpened, false);
  const retimedPath = path.join(tmpDir, 'ep01.ja_retimed.srt');
  assert.equal(fs.existsSync(retimedPath), true);
  assert.equal(sentCommands[0]?.[0], 'sub-add');
  assert.equal(sentCommands[0]?.[1], retimedPath);
  assert.deepEqual(sentCommands[1], ['set_property', 'sub-delay', 0]);
  assert.ok(osd.some((line) => line.startsWith('Synced via') && line.includes('-3.20s')));
});

test('triggerSubsyncFromConfig prefers an audio-aligned unloaded sidecar over a misaligned secondary track', async () => {
  const tmpDir = fs.mkdtempSync(path.join(os.tmpdir(), 'subsync-auto-audio-verify-'));
  const videoPath = path.join(tmpDir, 'ep01.mkv');
  const targetPath = path.join(tmpDir, 'ep01.ja.srt');
  const badSecondaryPath = path.join(tmpDir, 'ep01.bad.en.srt');
  const goodSidecarPath = path.join(tmpDir, 'ep01.good.en.srt');
  const pcmPath = path.join(tmpDir, 'speech.pcm');
  const fakeFfmpeg = path.join(tmpDir, 'ffmpeg.sh');
  const spans = generateSyntheticSpans(7n, 1442695040888963407n, 400);

  fs.writeFileSync(videoPath, 'video');
  // Target is +2.5s off audio; loaded secondary is +5.0s off audio (misaligned!); unloaded sidecar matches audio!
  writeSrtFromSpans(targetPath, spans, 2.5);
  writeSrtFromSpans(badSecondaryPath, spans, 5.0);
  writeSrtFromSpans(goodSidecarPath, spans, 0);
  writeSpeechPcmFile(pcmPath, spans, 420);
  writeExecutableScript(fakeFfmpeg, `#!/bin/sh\ncat "${toShellPath(pcmPath)}"\nexit 0\n`);

  let modalOpened = false;
  const osd: string[] = [];

  await triggerSubsyncFromConfig(
    makeDeps({
      getMpvClient: () => ({
        connected: true,
        currentAudioStreamIndex: 0,
        send: () => {},
        requestProperty: async (name: string) => {
          if (name === 'path') return videoPath;
          if (name === 'sid') return 1;
          if (name === 'secondary-sid') return 2;
          if (name === 'duration') return 420;
          if (name === 'track-list') {
            return [
              {
                id: 1,
                type: 'sub',
                selected: true,
                external: true,
                lang: 'jpn',
                'external-filename': targetPath,
              },
              {
                id: 2,
                type: 'sub',
                selected: true,
                external: true,
                lang: 'eng',
                'external-filename': badSecondaryPath,
              },
            ];
          }
          return null;
        },
      }),
      getResolvedConfig: () => ({
        mode: 'auto',
        alassPath: '/missing/alass',
        ffsubsyncPath: '/missing/ffsubsync',
        ffmpegPath: fakeFfmpeg,
        replace: false,
      }),
      openManualPicker: () => {
        modalOpened = true;
      },
      showMpvOsd: (text) => {
        osd.push(text);
      },
    }),
  );

  assert.equal(modalOpened, false);
  assert.ok(
    osd.some((line) => line.includes('ep01.good.en.srt') && line.includes('-2.5')),
    `expected sync via aligned sidecar around -2.5s, got: ${osd.join(' | ')}`,
  );
});

test('triggerSubsyncFromConfig falls back to built-in audio speech sync when no reference subtitle exists', async () => {
  const tmpDir = fs.mkdtempSync(path.join(os.tmpdir(), 'subsync-auto-audio-only-'));
  const videoPath = path.join(tmpDir, 'ep01.mkv');
  const targetPath = path.join(tmpDir, 'ep01.ja.srt');
  const pcmPath = path.join(tmpDir, 'speech.pcm');
  const fakeFfmpeg = path.join(tmpDir, 'ffmpeg.sh');
  const spans = generateSyntheticSpans(7n, 1442695040888963407n, 400);

  fs.writeFileSync(videoPath, 'video');
  writeSrtFromSpans(targetPath, spans, 3.0);
  writeSpeechPcmFile(pcmPath, spans, 420);
  writeExecutableScript(fakeFfmpeg, `#!/bin/sh\ncat "${toShellPath(pcmPath)}"\nexit 0\n`);

  let modalOpened = false;
  const osd: string[] = [];

  await triggerSubsyncFromConfig(
    makeDeps({
      getMpvClient: () => ({
        connected: true,
        currentAudioStreamIndex: 0,
        send: () => {},
        requestProperty: async (name: string) => {
          if (name === 'path') return videoPath;
          if (name === 'sid') return 1;
          if (name === 'secondary-sid') return null;
          if (name === 'duration') return 420;
          if (name === 'track-list') {
            return [
              {
                id: 1,
                type: 'sub',
                selected: true,
                external: true,
                lang: 'jpn',
                'external-filename': targetPath,
              },
            ];
          }
          return null;
        },
      }),
      getResolvedConfig: () => ({
        mode: 'auto',
        alassPath: '/missing/alass',
        ffsubsyncPath: '/missing/ffsubsync',
        ffmpegPath: fakeFfmpeg,
        replace: false,
      }),
      openManualPicker: () => {
        modalOpened = true;
      },
      showMpvOsd: (text) => {
        osd.push(text);
      },
    }),
  );

  assert.equal(modalOpened, false);
  assert.ok(
    osd.some((line) => line.includes('video audio') && line.includes('-3.')),
    `expected audio-only sync around -3s, got: ${osd.join(' | ')}`,
  );
});

test('triggerSubsyncFromConfig opens guided modal with explanation when auto-sync confidence is low', async () => {
  const tmpDir = fs.mkdtempSync(path.join(os.tmpdir(), 'subsync-auto-low-conf-'));
  const videoPath = path.join(tmpDir, 'ep01.mkv');
  const targetPath = path.join(tmpDir, 'wrong-ep.ja.srt');
  const refPath = path.join(tmpDir, 'ep01.en.srt');
  const spansA = generateSyntheticSpans(7n, 1442695040888963407n, 600);
  const spansB = generateSyntheticSpans(99999n, 0x9e3779b97f4a7c15n, 600);

  fs.writeFileSync(videoPath, 'video');
  writeSrtFromSpans(targetPath, spansB, 0);
  writeSrtFromSpans(refPath, spansA, 0);

  let modalPayload: SubsyncManualPayload | null = null;
  await triggerSubsyncFromConfig(
    makeDeps({
      getMpvClient: () => ({
        connected: true,
        currentAudioStreamIndex: null,
        send: () => {},
        requestProperty: async (name: string) => {
          if (name === 'path') return videoPath;
          if (name === 'sid') return 1;
          if (name === 'secondary-sid') return 2;
          if (name === 'duration') return 620;
          if (name === 'track-list') {
            return [
              {
                id: 1,
                type: 'sub',
                selected: true,
                external: true,
                lang: 'jpn',
                'external-filename': targetPath,
              },
              {
                id: 2,
                type: 'sub',
                selected: true,
                external: true,
                lang: 'eng',
                'external-filename': refPath,
              },
            ];
          }
          return null;
        },
      }),
      getResolvedConfig: () => ({
        mode: 'auto',
        alassPath: '/missing/alass',
        ffsubsyncPath: '/missing/ffsubsync',
        ffmpegPath: '/missing/ffmpeg',
        replace: false,
      }),
      openManualPicker: (payload) => {
        modalPayload = payload;
      },
    }),
  );

  assert.ok(modalPayload);
  const resolved = modalPayload as SubsyncManualPayload;
  assert.match(resolved.guidanceMessage ?? '', /low confidence/i);
  assert.equal(resolved.defaultEngine, 'builtin');
});

test('runSubsyncManual supports built-in file reference and manual offset engine', async () => {
  const tmpDir = fs.mkdtempSync(path.join(os.tmpdir(), 'subsync-manual-builtin-offset-'));
  const videoPath = path.join(tmpDir, 'ep01.mkv');
  const targetPath = path.join(tmpDir, 'ep01.ja.srt');
  const externalRefPath = path.join(tmpDir, 'custom-ref.srt');
  const spans = generateSyntheticSpans(7n, 1442695040888963407n, 500);

  fs.writeFileSync(videoPath, 'video');
  writeSrtFromSpans(targetPath, spans, 2.0);
  writeSrtFromSpans(externalRefPath, spans, 0);

  const deps = makeDeps({
    getMpvClient: () => ({
      connected: true,
      currentAudioStreamIndex: null,
      send: () => {},
      requestProperty: async (name: string) => {
        if (name === 'path') return videoPath;
        if (name === 'sid') return 1;
        if (name === 'secondary-sid') return null;
        if (name === 'track-list') {
          return [
            {
              id: 1,
              type: 'sub',
              selected: true,
              external: true,
              lang: 'jpn',
              'external-filename': targetPath,
            },
          ];
        }
        return null;
      },
    }),
    getResolvedConfig: () => ({
      alassPath: '/missing/alass',
      ffsubsyncPath: '/missing/ffsubsync',
      ffmpegPath: '/missing/ffmpeg',
      replace: false,
    }),
  });

  const builtinResult = await runSubsyncManual(
    {
      engine: 'builtin',
      referenceMode: 'file',
      referenceFilePath: externalRefPath,
      stripSigns: true,
      allowSplits: true,
    },
    deps,
  );
  assert.equal(builtinResult.ok, true);
  assert.match(builtinResult.message, /Synced via custom-ref\.srt/);

  const offsetResult = await runSubsyncManual({ engine: 'offset', offsetMs: -1250 }, deps);
  assert.equal(offsetResult.ok, true);
  assert.equal(offsetResult.message, 'Shifted subtitle by -1.25s');
});

test('runSubsyncManual kills a running tool and reports cancellation when the media changes', async () => {
  if (process.platform === 'win32') return;
  const tmpDir = fs.mkdtempSync(path.join(os.tmpdir(), 'subsync-cancel-'));
  const videoPath = path.join(tmpDir, 'ep01.mkv');
  const targetPath = path.join(tmpDir, 'ep01.ja.srt');
  const refPath = path.join(tmpDir, 'ref.srt');
  const alassPath = path.join(tmpDir, 'alass.sh');
  const pidPath = path.join(tmpDir, 'alass.pid');
  fs.writeFileSync(videoPath, 'video');
  fs.writeFileSync(targetPath, '1\n00:00:01,000 --> 00:00:02,000\nhi\n');
  fs.writeFileSync(refPath, '1\n00:00:01,000 --> 00:00:02,000\nhi\n');
  const childPidPath = path.join(tmpDir, 'alass-child.pid');
  // Like ffsubsync (Python running ffmpeg): the tool itself starts a long-running child.
  writeExecutableScript(
    alassPath,
    `#!/bin/sh\nsleep 30 &\necho $! > "${childPidPath}"\necho $$ > "${pidPath}"\nwait\n`,
  );

  let switchedAt: number | null = null;
  const deps = makeDeps({
    getMpvClient: () => ({
      connected: true,
      currentAudioStreamIndex: null,
      send: () => {},
      requestProperty: async (name: string) => {
        if (name === 'path') {
          // Switch episodes only once the tool is running, however slow the machine is.
          if (switchedAt === null && fs.existsSync(pidPath)) switchedAt = Date.now();
          return switchedAt === null ? videoPath : path.join(tmpDir, 'ep02.mkv');
        }
        if (name === 'sid') return 1;
        if (name === 'secondary-sid') return null;
        if (name === 'track-list') {
          return [
            { id: 1, type: 'sub', selected: true, external: true, 'external-filename': targetPath },
          ];
        }
        return null;
      },
    }),
    getResolvedConfig: () => ({
      alassPath,
      ffsubsyncPath: '/missing/ffsubsync',
      ffmpegPath: '/missing/ffmpeg',
    }),
    mediaChangePollMs: 20,
  });

  const result = await runSubsyncManual(
    { engine: 'alass', referenceMode: 'file', referenceFilePath: refPath, stripSigns: false },
    deps,
  );

  assert.equal(result.ok, false);
  assert.match(result.message, /Playback changed/);
  assert.ok(switchedAt !== null && Date.now() - switchedAt < 5000, 'stops soon after the switch');
  const isAlive = (pidFile: string): boolean => {
    try {
      process.kill(Number(fs.readFileSync(pidFile, 'utf8').trim()), 0);
      return true;
    } catch {
      return false;
    }
  };
  assert.equal(isAlive(pidPath), false, 'the external tool should have been killed');
  // The orphaned child is reaped asynchronously by init; give it a moment.
  for (let attempt = 0; attempt < 20 && isAlive(childPidPath); attempt += 1) {
    await new Promise((resolve) => setTimeout(resolve, 50));
  }
  assert.equal(isAlive(childPidPath), false, "the tool's own child should have been killed");
});

test('in-place replacement keeps a one-time .orig backup, the file mode, and symlinks', async () => {
  const tmpDir = fs.mkdtempSync(path.join(os.tmpdir(), 'subsync-backup-'));
  const videoPath = path.join(tmpDir, 'ep01.mkv');
  const realTargetPath = path.join(tmpDir, 'store', 'ep01.ja.srt');
  const linkedTargetPath = path.join(tmpDir, 'ep01.ja.srt');
  fs.mkdirSync(path.dirname(realTargetPath));
  fs.writeFileSync(videoPath, 'video');
  writeSrtFromSpans(realTargetPath, generateSyntheticSpans(7n, 1442695040888963407n, 50), 0);
  fs.chmodSync(realTargetPath, 0o640);
  const original = fs.readFileSync(realTargetPath, 'utf8');
  const canSymlink = (() => {
    try {
      fs.symlinkSync(realTargetPath, linkedTargetPath);
      return true;
    } catch {
      return false;
    }
  })();
  const targetPath = canSymlink ? linkedTargetPath : realTargetPath;

  const deps = makeDeps({
    getMpvClient: () => ({
      connected: true,
      currentAudioStreamIndex: null,
      send: () => {},
      requestProperty: async (name: string) => {
        if (name === 'path') return videoPath;
        if (name === 'sid') return 1;
        if (name === 'secondary-sid') return null;
        if (name === 'track-list') {
          return [
            { id: 1, type: 'sub', selected: true, external: true, 'external-filename': targetPath },
          ];
        }
        return null;
      },
    }),
    getResolvedConfig: () => ({
      alassPath: '/missing/alass',
      ffsubsyncPath: '/missing/ffsubsync',
      ffmpegPath: '/missing/ffmpeg',
      replace: true,
    }),
  });

  assert.equal((await runSubsyncManual({ engine: 'offset', offsetMs: 1000 }, deps)).ok, true);
  assert.equal((await runSubsyncManual({ engine: 'offset', offsetMs: 1000 }, deps)).ok, true);

  const backupPath = `${realTargetPath}.orig`;
  assert.equal(fs.readFileSync(backupPath, 'utf8'), original);
  assert.notEqual(fs.readFileSync(realTargetPath, 'utf8'), original);
  if (process.platform !== 'win32') {
    assert.equal(fs.statSync(realTargetPath).mode & 0o777, 0o640);
  }
  if (canSymlink) {
    assert.equal(fs.lstatSync(linkedTargetPath).isSymbolicLink(), true);
  }
  assert.deepEqual(fs.readdirSync(path.dirname(realTargetPath)).sort(), [
    'ep01.ja.srt',
    'ep01.ja.srt.orig',
  ]);
});

test('runSubsyncManual rejects non-file references and keeps the track title and lang on reload', async () => {
  const tmpDir = fs.mkdtempSync(path.join(os.tmpdir(), 'subsync-manual-ref-validation-'));
  const videoPath = path.join(tmpDir, 'ep01.mkv');
  const targetPath = path.join(tmpDir, 'ep01.ja.srt');
  const refPath = path.join(tmpDir, 'ref.srt');
  const spans = generateSyntheticSpans(7n, 1442695040888963407n, 500);
  fs.writeFileSync(videoPath, 'video');
  writeSrtFromSpans(targetPath, spans, 2.0);
  writeSrtFromSpans(refPath, spans, 0);

  const sentCommands: Array<Array<string | number>> = [];
  const deps = makeDeps({
    getMpvClient: () => ({
      connected: true,
      currentAudioStreamIndex: null,
      send: (payload) => {
        sentCommands.push(payload.command);
      },
      requestProperty: async (name: string) => {
        if (name === 'path') return videoPath;
        if (name === 'sid') return 1;
        if (name === 'secondary-sid') return null;
        if (name === 'track-list') {
          return [
            {
              id: 1,
              type: 'sub',
              selected: true,
              external: true,
              lang: 'jpn',
              title: 'Japanese (CC)',
              'external-filename': targetPath,
            },
          ];
        }
        return null;
      },
    }),
    getResolvedConfig: () => ({
      alassPath: '/missing/alass',
      ffsubsyncPath: '/missing/ffsubsync',
      ffmpegPath: '/missing/ffmpeg',
      replace: false,
    }),
  });
  const runWithReference = (referenceFilePath: string) =>
    runSubsyncManual({ engine: 'builtin', referenceMode: 'file', referenceFilePath }, deps);

  assert.equal((await runWithReference(tmpDir)).ok, false);
  assert.equal((await runWithReference('ref.srt')).ok, false);
  assert.equal(sentCommands.length, 0);

  assert.equal((await runWithReference(refPath)).ok, true);
  assert.deepEqual(sentCommands[0], [
    'sub-add',
    path.join(tmpDir, 'ep01.ja_retimed.srt'),
    'select',
    'Japanese (CC)',
    'jpn',
  ]);
});

test('triggerSubsyncFromConfig extracts multiple embedded tracks and audio in a single ffmpeg pass and skips signs tracks', async () => {
  const tmpDir = fs.mkdtempSync(path.join(os.tmpdir(), 'subsync-single-pass-'));
  const videoPath = path.join(tmpDir, 'ep01.mkv');
  const targetPath = path.join(tmpDir, 'ep01.ja.srt');
  const badEmbeddedPath = path.join(tmpDir, 'bad-embedded.srt');
  const goodEmbeddedPath = path.join(tmpDir, 'good-embedded.srt');
  const pcmPath = path.join(tmpDir, 'speech.pcm');
  const ffmpegCallsLog = path.join(tmpDir, 'ffmpeg-calls.log');
  const fakeFfmpeg = path.join(tmpDir, 'ffmpeg.sh');
  const spans = generateSyntheticSpans(7n, 1442695040888963407n, 400);

  fs.writeFileSync(videoPath, 'video');
  writeSrtFromSpans(targetPath, spans, 2.2);
  writeSrtFromSpans(badEmbeddedPath, spans, 4.5);
  writeSrtFromSpans(goodEmbeddedPath, spans, 0);
  writeSpeechPcmFile(pcmPath, spans, 420);

  // Mock ffmpeg that records each invocation, writes mapped embedded tracks 0:2 and 0:4, and streams audio PCM to stdout.
  writeExecutableScript(
    fakeFfmpeg,
    `#!/bin/sh
echo "CALL:$*" >> "${toShellPath(ffmpegCallsLog)}"
prev=""
cur_map=""
for arg in "$@"; do
  if [ "$prev" = "-map" ]; then cur_map="$arg"; fi
  case "$arg" in
    *.srt)
      if [ "$cur_map" = "0:2" ]; then cp "${toShellPath(badEmbeddedPath)}" "$arg"; fi
      if [ "$cur_map" = "0:4" ]; then cp "${toShellPath(goodEmbeddedPath)}" "$arg"; fi
      ;;
    pipe:1)
      cat "${toShellPath(pcmPath)}"
      ;;
  esac
  prev="$arg"
done
exit 0
`,
  );

  let modalOpened = false;
  const osd: string[] = [];

  await triggerSubsyncFromConfig(
    makeDeps({
      getMpvClient: () => ({
        connected: true,
        currentAudioStreamIndex: 1,
        send: () => {},
        requestProperty: async (name: string) => {
          if (name === 'path') return videoPath;
          if (name === 'sid') return 1;
          if (name === 'secondary-sid') return 2;
          if (name === 'duration') return 420;
          if (name === 'track-list') {
            return [
              {
                id: 1,
                type: 'sub',
                selected: true,
                external: true,
                lang: 'jpn',
                'external-filename': targetPath,
              },
              {
                id: 2,
                type: 'sub',
                selected: true,
                external: false,
                lang: 'eng',
                title: 'English (Bad)',
                codec: 'subrip',
                'ff-index': 2,
              },
              {
                id: 3,
                type: 'sub',
                selected: false,
                external: false,
                lang: 'eng',
                title: 'Signs & Songs',
                codec: 'ass',
                'ff-index': 3,
              },
              {
                id: 4,
                type: 'sub',
                selected: false,
                external: false,
                lang: 'eng',
                title: 'English (Full)',
                codec: 'subrip',
                'ff-index': 4,
              },
            ];
          }
          return null;
        },
      }),
      getResolvedConfig: () => ({
        mode: 'auto',
        alassPath: '/missing/alass',
        ffsubsyncPath: '/missing/ffsubsync',
        ffmpegPath: fakeFfmpeg,
        replace: false,
      }),
      openManualPicker: () => {
        modalOpened = true;
      },
      showMpvOsd: (text) => {
        osd.push(text);
      },
    }),
  );

  assert.equal(modalOpened, false);
  const calls = fs.readFileSync(ffmpegCallsLog, 'utf8').trim().split('\n');
  assert.equal(
    calls.length,
    1,
    `expected single ffmpeg pass, got ${calls.length}: ${calls.join(' | ')}`,
  );
  assert.equal(
    calls[0]!.includes('0:3'),
    false,
    'signs/songs embedded track 0:3 should not be demuxed',
  );
  assert.ok(calls[0]!.includes('0:2') && calls[0]!.includes('0:4') && calls[0]!.includes('0:1'));
  assert.ok(
    osd.some((line) => line.includes('English (Full)') && line.includes('-2.2')),
    `expected sync via aligned embedded track #4 around -2.2s, got: ${osd.join(' | ')}`,
  );
});

test('triggerSubsyncFromConfig verifies external references via fast sampled audio without reading full video', async () => {
  const tmpDir = fs.mkdtempSync(path.join(os.tmpdir(), 'subsync-sampled-fastpath-'));
  const videoPath = path.join(tmpDir, 'movie.mkv');
  const targetPath = path.join(tmpDir, 'movie.ja.srt');
  const refPath = path.join(tmpDir, 'movie.en.srt');
  const pcmPath = path.join(tmpDir, 'speech.pcm');
  const ffmpegCallsLog = path.join(tmpDir, 'ffmpeg-calls.log');
  const fakeFfmpeg = path.join(tmpDir, 'ffmpeg.sh');
  const spans = generateSyntheticSpans(7n, 1442695040888963407n, 900);

  fs.writeFileSync(videoPath, 'video');
  writeSrtFromSpans(targetPath, spans, 2.6);
  writeSrtFromSpans(refPath, spans, 0);
  writeSpeechPcmFile(pcmPath, spans, 920);

  // Seek-aware mock ffmpeg: honors -ss and -t by slicing the 8kHz s16le PCM file (16000 bytes/sec).
  writeExecutableScript(
    fakeFfmpeg,
    `#!/bin/sh
echo "CALL:$*" >> "${toShellPath(ffmpegCallsLog)}"
ss=0
dur=0
prev=""
for arg in "$@"; do
  if [ "$prev" = "-ss" ]; then ss="$arg"; fi
  if [ "$prev" = "-t" ]; then dur="$arg"; fi
  prev="$arg"
done
if [ "$dur" -gt 0 ] 2>/dev/null; then
  dd if="${toShellPath(pcmPath)}" bs=16000 skip="$ss" count="$dur" 2>/dev/null
else
  cat "${toShellPath(pcmPath)}"
fi
exit 0
`,
  );

  let modalOpened = false;
  const osd: string[] = [];

  await triggerSubsyncFromConfig(
    makeDeps({
      getMpvClient: () => ({
        connected: true,
        currentAudioStreamIndex: 0,
        send: () => {},
        requestProperty: async (name: string) => {
          if (name === 'path') return videoPath;
          if (name === 'sid') return 1;
          if (name === 'secondary-sid') return 2;
          if (name === 'duration') return 920;
          if (name === 'track-list') {
            return [
              {
                id: 1,
                type: 'sub',
                selected: true,
                external: true,
                lang: 'jpn',
                'external-filename': targetPath,
              },
              {
                id: 2,
                type: 'sub',
                selected: true,
                external: true,
                lang: 'eng',
                'external-filename': refPath,
              },
            ];
          }
          return null;
        },
      }),
      getResolvedConfig: () => ({
        mode: 'auto',
        alassPath: '/missing/alass',
        ffsubsyncPath: '/missing/ffsubsync',
        ffmpegPath: fakeFfmpeg,
        replace: false,
      }),
      openManualPicker: () => {
        modalOpened = true;
      },
      showMpvOsd: (text) => {
        osd.push(text);
      },
    }),
  );

  assert.equal(modalOpened, false);
  const calls = fs.readFileSync(ffmpegCallsLog, 'utf8').trim().split('\n');
  assert.ok(
    calls.length >= 2 && calls.every((line) => line.includes('-ss ') && line.includes('-t 60')),
    `expected only sampled -ss/-t 60 calls without full decode, got: ${calls.join(' | ')}`,
  );
  assert.ok(
    osd.some((line) => line.startsWith('Synced via') && line.includes('-2.6')),
    `expected fast-path sync around -2.6s, got: ${osd.join(' | ')}`,
  );
});

test('triggerSubsyncFromConfig discards stale result when playback switches to another video mid-sync', async () => {
  const tmpDir = fs.mkdtempSync(path.join(os.tmpdir(), 'subsync-stale-session-'));
  const videoA = path.join(tmpDir, 'ep01.mkv');
  const videoB = path.join(tmpDir, 'ep02.mkv');
  const targetPath = path.join(tmpDir, 'ep01.ja.srt');
  const refPath = path.join(tmpDir, 'ep01.en.srt');
  const spans = generateSyntheticSpans(7n, 1442695040888963407n, 500);

  fs.writeFileSync(videoA, 'videoA');
  fs.writeFileSync(videoB, 'videoB');
  writeSrtFromSpans(targetPath, spans, 2.5);
  writeSrtFromSpans(refPath, spans, 0);
  const originalContent = fs.readFileSync(targetPath, 'utf8');

  let pathCalls = 0;
  const sentCommands: Array<Array<string | number>> = [];
  let modalOpened = false;

  await triggerSubsyncFromConfig(
    makeDeps({
      getMpvClient: () => ({
        connected: true,
        currentAudioStreamIndex: null,
        send: (payload) => {
          sentCommands.push(payload.command);
        },
        requestProperty: async (name: string) => {
          if (name === 'path') {
            pathCalls += 1;
            // First call sees ep01, subsequent staleness check sees ep02.
            // 1: media-change watcher baseline, 2: context gather; later reads see the switch
            return pathCalls <= 2 ? videoA : videoB;
          }
          if (name === 'sid') return 1;
          if (name === 'secondary-sid') return 2;
          if (name === 'duration') return 520;
          if (name === 'track-list') {
            return [
              {
                id: 1,
                type: 'sub',
                selected: true,
                external: true,
                lang: 'jpn',
                'external-filename': targetPath,
              },
              {
                id: 2,
                type: 'sub',
                selected: true,
                external: true,
                lang: 'eng',
                'external-filename': refPath,
              },
            ];
          }
          return null;
        },
      }),
      getResolvedConfig: () => ({
        mode: 'auto',
        alassPath: '/missing/alass',
        ffsubsyncPath: '/missing/ffsubsync',
        ffmpegPath: '/missing/ffmpeg',
        replace: true,
      }),
      openManualPicker: () => {
        modalOpened = true;
      },
    }),
  );

  assert.equal(modalOpened, false);
  assert.deepEqual(sentCommands, []);
  assert.equal(fs.readFileSync(targetPath, 'utf8'), originalContent);
});

test('runSubsyncManual refuses destructive replace when target subtitle encoding is lossy', async () => {
  const tmpDir = fs.mkdtempSync(path.join(os.tmpdir(), 'subsync-lossy-replace-'));
  const videoPath = path.join(tmpDir, 'ep01.mkv');
  const targetPath = path.join(tmpDir, 'lossy.srt');

  fs.writeFileSync(videoPath, 'video');
  // Valid SRT header + corrupt non-UTF8/non-SJIS/non-EUCJP bytes in dialogue text.
  const corruptBytes = Buffer.concat([
    Buffer.from('1\n00:00:01,000 --> 00:00:02,500\n', 'utf8'),
    Buffer.from([0x80, 0xff, 0xfe, 0x80]),
    Buffer.from('\n', 'utf8'),
  ]);
  fs.writeFileSync(targetPath, corruptBytes);

  const deps = makeDeps({
    getMpvClient: () => ({
      connected: true,
      currentAudioStreamIndex: null,
      send: () => {},
      requestProperty: async (name: string) => {
        if (name === 'path') return videoPath;
        if (name === 'sid') return 1;
        if (name === 'secondary-sid') return null;
        if (name === 'track-list') {
          return [
            {
              id: 1,
              type: 'sub',
              selected: true,
              external: true,
              lang: 'jpn',
              'external-filename': targetPath,
            },
          ];
        }
        return null;
      },
    }),
    getResolvedConfig: () => ({
      alassPath: '/missing/alass',
      ffsubsyncPath: '/missing/ffsubsync',
      ffmpegPath: '/missing/ffmpeg',
      replace: true,
    }),
  });

  const result = await runSubsyncManual({ engine: 'offset', offsetMs: 500 }, deps);
  assert.equal(result.ok, false);
  assert.match(result.message, /losslessly/i);
  assert.deepEqual(fs.readFileSync(targetPath), corruptBytes);
});

test('runSubsyncManual rejects stale submissions when active video changed since picker opened', async () => {
  const tmpDir = fs.mkdtempSync(path.join(os.tmpdir(), 'subsync-stale-media-'));
  const videoA = path.join(tmpDir, 'ep01.mkv');
  const videoB = path.join(tmpDir, 'ep02.mkv');
  const targetB = path.join(tmpDir, 'ep02.ja.srt');
  const original = '1\n00:00:01,000 --> 00:00:03,000\nこんにちは\n';
  fs.writeFileSync(videoA, 'a');
  fs.writeFileSync(videoB, 'b');
  fs.writeFileSync(targetB, original, 'utf8');

  const result = await runSubsyncManual(
    {
      engine: 'offset',
      mediaPath: videoA,
      targetTrackId: 1,
      offsetMs: 1000,
    },
    makeDeps({
      getMpvClient: () => ({
        connected: true,
        currentAudioStreamIndex: null,
        send: () => {},
        requestProperty: async (name: string) => {
          if (name === 'path') return videoB;
          if (name === 'sid') return 1;
          if (name === 'secondary-sid') return null;
          if (name === 'track-list') {
            return [
              {
                id: 1,
                type: 'sub',
                selected: true,
                external: true,
                lang: 'jpn',
                'external-filename': targetB,
              },
            ];
          }
          return null;
        },
      }),
    }),
  );

  assert.equal(result.ok, false);
  assert.match(result.message, /Active video changed/i);
  assert.equal(fs.readFileSync(targetB, 'utf8'), original);
});

test('triggerSubsyncFromConfig normalizes file:// video URLs as local media', async () => {
  const tmpDir = fs.mkdtempSync(path.join(os.tmpdir(), 'subsync-file-url-'));
  const videoPath = path.join(tmpDir, 'ep#01.mkv');
  fs.writeFileSync(videoPath, 'video');
  const fileUrl = pathToFileURL(videoPath).href;
  let capturedPayload: SubsyncManualPayload | null = null;

  await triggerSubsyncFromConfig(
    makeDeps({
      getMpvClient: () => ({
        connected: true,
        currentAudioStreamIndex: null,
        send: () => {},
        requestProperty: async (name: string) => {
          if (name === 'path') return fileUrl;
          if (name === 'sid') return 1;
          if (name === 'secondary-sid') return null;
          if (name === 'track-list') {
            return [{ id: 1, type: 'sub', selected: true, lang: 'jpn' }];
          }
          return null;
        },
      }),
      getResolvedConfig: () => ({
        mode: 'manual',
        alassPath: process.execPath,
        ffsubsyncPath: process.execPath,
        ffmpegPath: process.execPath,
      }),
      openManualPicker: (payload) => {
        capturedPayload = payload;
      },
    }),
  );

  assert.ok(capturedPayload);
  const resolved = capturedPayload as SubsyncManualPayload;
  assert.equal(resolved.videoReferenceAvailable, true);
  assert.equal(resolved.ffsubsyncAvailable, true);
  assert.equal(resolved.mediaPath, videoPath);
});

test('runSubsyncManual allows retiming an unchanged inactive target track', async () => {
  const tmpDir = fs.mkdtempSync(path.join(os.tmpdir(), 'subsync-inactive-target-'));
  const videoPath = path.join(tmpDir, 'ep01.mkv');
  const activeSub = path.join(tmpDir, 'active.srt');
  const inactiveSub = path.join(tmpDir, 'inactive.srt');
  fs.writeFileSync(videoPath, 'video');
  fs.writeFileSync(activeSub, '1\n00:00:01,000 --> 00:00:02,000\nactive\n', 'utf8');
  fs.writeFileSync(inactiveSub, '1\n00:00:05,000 --> 00:00:07,000\ninactive\n', 'utf8');

  const commands: Array<(string | number)[]> = [];
  const result = await runSubsyncManual(
    {
      engine: 'offset',
      mediaPath: videoPath,
      targetTrackId: 3,
      offsetMs: 1000,
    },
    makeDeps({
      getMpvClient: () => ({
        connected: true,
        currentAudioStreamIndex: null,
        send: (payload) => {
          commands.push(payload.command);
        },
        requestProperty: async (name: string) => {
          if (name === 'path') return videoPath;
          if (name === 'sid') return 1;
          if (name === 'secondary-sid') return null;
          if (name === 'track-list') {
            return [
              {
                id: 1,
                type: 'sub',
                selected: true,
                external: true,
                lang: 'jpn',
                'external-filename': activeSub,
              },
              {
                id: 3,
                type: 'sub',
                selected: false,
                external: true,
                lang: 'jpn',
                'external-filename': inactiveSub,
              },
            ];
          }
          return null;
        },
      }),
      getResolvedConfig: () => ({
        alassPath: '/missing/alass',
        ffsubsyncPath: '/missing/ffsubsync',
        ffmpegPath: '/missing/ffmpeg',
        replace: true,
      }),
    }),
  );

  assert.equal(result.ok, true);
  assert.ok(fs.readFileSync(inactiveSub, 'utf8').includes('00:00:06,000 --> 00:00:08,000'));
  assert.ok(commands.some((cmd) => cmd[0] === 'sub-add' && cmd[1] === inactiveSub));
});

test('triggerSubsyncFromConfig discards auto-sync when user disables target slot mid-sync', async () => {
  const tmpDir = fs.mkdtempSync(path.join(os.tmpdir(), 'subsync-disabled-slot-'));
  const videoPath = path.join(tmpDir, 'ep01.mkv');
  const targetPath = path.join(tmpDir, 'ep01.ja.srt');
  const refPath = path.join(tmpDir, 'ep01.en.srt');
  fs.writeFileSync(videoPath, 'video');

  const lines: string[] = [];
  const targetLines: string[] = [];
  for (let i = 0; i < 40; i += 1) {
    const start = 10 + i * 5;
    const end = start + 2;
    const fmt = (sec: number) => {
      const m = Math.floor(sec / 60);
      const s = sec % 60;
      return `00:${String(m).padStart(2, '0')}:${String(s).padStart(2, '0')},000`;
    };
    lines.push(`${i + 1}\n${fmt(start)} --> ${fmt(end)}\nLine ${i + 1}\n`);
    targetLines.push(`${i + 1}\n${fmt(start + 3)} --> ${fmt(end + 3)}\nセリフ ${i + 1}\n`);
  }
  const originalTarget = targetLines.join('\n');
  fs.writeFileSync(refPath, lines.join('\n'), 'utf8');
  fs.writeFileSync(targetPath, originalTarget, 'utf8');

  let sidCalls = 0;
  const sentCommands: Array<(string | number)[]> = [];
  await triggerSubsyncFromConfig(
    makeDeps({
      getMpvClient: () => ({
        connected: true,
        currentAudioStreamIndex: null,
        send: (payload) => {
          sentCommands.push(payload.command);
        },
        requestProperty: async (name: string) => {
          if (name === 'path') return videoPath;
          if (name === 'sid') {
            sidCalls += 1;
            return sidCalls === 1 ? 1 : 'no';
          }
          if (name === 'secondary-sid') return 2;
          if (name === 'duration') return 400;
          if (name === 'track-list') {
            return [
              {
                id: 1,
                type: 'sub',
                selected: true,
                external: true,
                lang: 'jpn',
                'external-filename': targetPath,
              },
              {
                id: 2,
                type: 'sub',
                selected: true,
                external: true,
                lang: 'eng',
                'external-filename': refPath,
              },
            ];
          }
          return null;
        },
      }),
      getResolvedConfig: () => ({
        mode: 'auto',
        alassPath: '/missing/alass',
        ffsubsyncPath: '/missing/ffsubsync',
        ffmpegPath: '/missing/ffmpeg',
        replace: true,
      }),
    }),
  );

  assert.deepEqual(sentCommands, []);
  assert.equal(fs.readFileSync(targetPath, 'utf8'), originalTarget);
});

test('triggerSubsyncFromConfig skips early extraction fallback picker when playback switches', async () => {
  let pathCalls = 0;
  let pickerOpened = false;

  await triggerSubsyncFromConfig(
    makeDeps({
      getMpvClient: () => ({
        connected: true,
        currentAudioStreamIndex: null,
        send: () => {},
        requestProperty: async (name: string) => {
          if (name === 'path') {
            pathCalls += 1;
            // 1: media-change watcher baseline, 2: context gather; later reads see the switch
            return pathCalls <= 2 ? '/tmp/videoA.mkv' : '/tmp/videoB.mkv';
          }
          if (name === 'sid') return 1;
          if (name === 'secondary-sid') return null;
          if (name === 'track-list') {
            return [{ id: 1, type: 'sub', selected: true, lang: 'jpn' }];
          }
          return null;
        },
      }),
      openManualPicker: () => {
        pickerOpened = true;
      },
    }),
  );

  assert.equal(pickerOpened, false);
});

test('triggerSubsyncFromConfig resets non-zero sub-delay when already in sync without rewriting', async () => {
  const tmpDir = fs.mkdtempSync(path.join(os.tmpdir(), 'subsync-reset-delay-'));
  const videoPath = path.join(tmpDir, 'ep01.mkv');
  const targetPath = path.join(tmpDir, 'ep01.ja.srt');
  const refPath = path.join(tmpDir, 'ep01.en.srt');
  fs.writeFileSync(videoPath, 'video');

  let t = 5;
  const spans: Array<[number, number]> = [];
  for (let i = 0; i < 60; i += 1) {
    const dur = 1.2 + ((i * 7) % 5) * 0.4;
    const gap = 0.6 + ((i * 13) % 7) * 0.7;
    spans.push([t, t + dur]);
    t += dur + gap;
  }
  const fmt = (sec: number) => {
    const h = Math.floor(sec / 3600);
    const m = Math.floor((sec % 3600) / 60);
    const s = Math.floor(sec % 60);
    const ms = Math.round((sec - Math.floor(sec)) * 1000);
    return `${String(h).padStart(2, '0')}:${String(m).padStart(2, '0')}:${String(s).padStart(2, '0')},${String(ms).padStart(3, '0')}`;
  };
  const srt = spans
    .map(([s, e], i) => `${i + 1}\n${fmt(s)} --> ${fmt(e)}\nLine ${i + 1}\n`)
    .join('\n');
  fs.writeFileSync(refPath, srt, 'utf8');
  fs.writeFileSync(targetPath, srt, 'utf8');
  const mtimeBefore = fs.statSync(targetPath).mtimeMs;

  const sentCommands: Array<(string | number)[]> = [];
  const osd: string[] = [];
  await triggerSubsyncFromConfig(
    makeDeps({
      getMpvClient: () => ({
        connected: true,
        currentAudioStreamIndex: null,
        send: (payload) => {
          sentCommands.push(payload.command);
        },
        requestProperty: async (name: string) => {
          if (name === 'path') return videoPath;
          if (name === 'sid') return 1;
          if (name === 'secondary-sid') return 2;
          if (name === 'sub-delay') return 2.5;
          if (name === 'duration') return 600;
          if (name === 'track-list') {
            return [
              {
                id: 1,
                type: 'sub',
                selected: true,
                external: true,
                lang: 'jpn',
                'external-filename': targetPath,
              },
              {
                id: 2,
                type: 'sub',
                selected: true,
                external: true,
                lang: 'eng',
                'external-filename': refPath,
              },
            ];
          }
          return null;
        },
      }),
      getResolvedConfig: () => ({
        mode: 'auto',
        alassPath: '/missing/alass',
        ffsubsyncPath: '/missing/ffsubsync',
        ffmpegPath: '/missing/ffmpeg',
        replace: true,
      }),
      showMpvOsd: (text) => {
        osd.push(text);
      },
    }),
  );

  assert.deepEqual(sentCommands, [['set_property', 'sub-delay', 0]]);
  assert.equal(fs.statSync(targetPath).mtimeMs, mtimeBefore);
  assert.ok(osd.some((line) => line.includes('Reset subtitle delay to 0s')));
});

test('runSubsyncManual stages external engine output and preserves original when playback switches mid-run', async () => {
  const tmpDir = fs.mkdtempSync(path.join(os.tmpdir(), 'subsync-external-stage-'));
  const ffsubsyncPath = path.join(tmpDir, 'ffsubsync.sh');
  const ffmpegPath = path.join(tmpDir, 'ffmpeg.sh');
  const alassPath = path.join(tmpDir, 'alass.sh');
  const videoA = path.join(tmpDir, 'ep01.mkv');
  const videoB = path.join(tmpDir, 'ep02.mkv');
  const primaryPath = path.join(tmpDir, 'primary.srt');
  const originalContent = '1\n00:00:01,000 --> 00:00:02,000\noriginal\n';

  fs.writeFileSync(videoA, 'a');
  fs.writeFileSync(videoB, 'b');
  fs.writeFileSync(primaryPath, originalContent, 'utf8');
  writeExecutableScript(ffmpegPath, '#!/bin/sh\nexit 0\n');
  writeExecutableScript(alassPath, '#!/bin/sh\nexit 0\n');
  writeExecutableScript(
    ffsubsyncPath,
    '#!/bin/sh\nout=""\nprev=""\nfor arg in "$@"; do\n  if [ "$prev" = "-o" ]; then out="$arg"; fi\n  prev="$arg"\ndone\nif [ -n "$out" ]; then printf "1\\n00:00:01,000 --> 00:00:02,000\\noverwritten\\n" > "$out"; fi\nexit 0\n',
  );

  let pathCalls = 0;
  const sentCommands: Array<Array<string | number>> = [];
  const result = await runSubsyncManual(
    { engine: 'ffsubsync', mediaPath: videoA },
    makeDeps({
      getMpvClient: () => ({
        connected: true,
        currentAudioStreamIndex: null,
        send: (payload) => {
          sentCommands.push(payload.command);
        },
        requestProperty: async (name: string) => {
          if (name === 'path') {
            pathCalls += 1;
            // 1: media-change watcher baseline, 2: context gather; later reads see the switch
            return pathCalls <= 2 ? videoA : videoB;
          }
          if (name === 'sid') return 1;
          if (name === 'secondary-sid') return null;
          if (name === 'track-list') {
            return [
              {
                id: 1,
                type: 'sub',
                selected: true,
                external: true,
                'external-filename': primaryPath,
              },
            ];
          }
          return null;
        },
      }),
      getResolvedConfig: () => ({
        alassPath,
        ffsubsyncPath,
        ffmpegPath,
        replace: true,
      }),
    }),
  );

  assert.equal(result.ok, false);
  assert.match(result.message, /Playback changed/i);
  assert.equal(fs.readFileSync(primaryPath, 'utf8'), originalContent);
  assert.deepEqual(sentCommands, []);
  const leftoverStaged = fs
    .readdirSync(tmpDir)
    .filter((name) => name.startsWith('.subminer-subsync-'));
  assert.deepEqual(leftoverStaged, []);
});

test('runSubsyncManual preserves POSIX trailing whitespace and backslash distinctions in mediaPath', async () => {
  if (process.platform === 'win32') return;
  const tmpDir = fs.mkdtempSync(path.join(os.tmpdir(), 'subsync-posix-paths-'));
  const trailingSpaceVideo = path.join(tmpDir, 'episode.mkv ');
  const subPath = path.join(tmpDir, 'episode.srt');
  fs.writeFileSync(trailingSpaceVideo, 'video');
  fs.writeFileSync(subPath, '1\n00:00:01,000 --> 00:00:02,000\nhello\n', 'utf8');

  const okResult = await runSubsyncManual(
    { engine: 'offset', mediaPath: trailingSpaceVideo, targetTrackId: 1, offsetMs: 500 },
    makeDeps({
      getMpvClient: () => ({
        connected: true,
        currentAudioStreamIndex: null,
        send: () => {},
        requestProperty: async (name: string) => {
          if (name === 'path') return trailingSpaceVideo;
          if (name === 'sid') return 1;
          if (name === 'secondary-sid') return null;
          if (name === 'track-list') {
            return [
              {
                id: 1,
                type: 'sub',
                selected: true,
                external: true,
                'external-filename': subPath,
              },
            ];
          }
          return null;
        },
      }),
    }),
  );
  assert.equal(okResult.ok, true);

  const slashVideo = path.join(tmpDir, 'show', 'episode.mkv');
  const backslashVideo = path.join(tmpDir, 'show\\episode.mkv');
  const mismatchResult = await runSubsyncManual(
    { engine: 'offset', mediaPath: backslashVideo, targetTrackId: 1, offsetMs: 500 },
    makeDeps({
      getMpvClient: () => ({
        connected: true,
        currentAudioStreamIndex: null,
        send: () => {},
        requestProperty: async (name: string) => {
          if (name === 'path') return slashVideo;
          if (name === 'sid') return 1;
          if (name === 'secondary-sid') return null;
          if (name === 'track-list') {
            return [
              {
                id: 1,
                type: 'sub',
                selected: true,
                external: true,
                'external-filename': subPath,
              },
            ];
          }
          return null;
        },
      }),
    }),
  );
  assert.equal(mismatchResult.ok, false);
  assert.match(mismatchResult.message, /Active video changed/i);
});

test('runSubsyncManual refuses to write ambiguous Shift_JIS/EUC-JP output even when replace is false', async () => {
  const tmpDir = fs.mkdtempSync(path.join(os.tmpdir(), 'subsync-ambiguous-noreplace-'));
  const videoPath = path.join(tmpDir, 'ep01.mkv');
  const targetPath = path.join(tmpDir, 'ambiguous.srt');
  const retimedPath = path.join(tmpDir, 'ambiguous_retimed.srt');

  fs.writeFileSync(videoPath, 'video');
  const ambiguousBytes = Buffer.concat([
    Buffer.from('1\n00:00:01,000 --> 00:00:02,500\n', 'utf8'),
    Buffer.from([0xa4, 0xa2]),
    Buffer.from('\n', 'utf8'),
  ]);
  fs.writeFileSync(targetPath, ambiguousBytes);

  const result = await runSubsyncManual(
    { engine: 'offset', offsetMs: 500 },
    makeDeps({
      getMpvClient: () => ({
        connected: true,
        currentAudioStreamIndex: null,
        send: () => {},
        requestProperty: async (name: string) => {
          if (name === 'path') return videoPath;
          if (name === 'sid') return 1;
          if (name === 'secondary-sid') return null;
          if (name === 'track-list') {
            return [
              {
                id: 1,
                type: 'sub',
                selected: true,
                external: true,
                lang: 'jpn',
                'external-filename': targetPath,
              },
            ];
          }
          return null;
        },
      }),
      getResolvedConfig: () => ({
        alassPath: '/missing/alass',
        ffsubsyncPath: '/missing/ffsubsync',
        ffmpegPath: '/missing/ffmpeg',
        replace: false,
      }),
    }),
  );

  assert.equal(result.ok, false);
  assert.match(result.message, /losslessly/i);
  assert.deepEqual(fs.readFileSync(targetPath), ambiguousBytes);
  assert.equal(fs.existsSync(retimedPath), false);
});

test('triggerSubsyncFromConfig checks playback session after reading sub-delay when already in sync', async () => {
  const tmpDir = fs.mkdtempSync(path.join(os.tmpdir(), 'subsync-delay-session-race-'));
  const videoA = path.join(tmpDir, 'ep01.mkv');
  const videoB = path.join(tmpDir, 'ep02.mkv');
  const targetPath = path.join(tmpDir, 'ep01.ja.srt');
  const refPath = path.join(tmpDir, 'ep01.en.srt');
  fs.writeFileSync(videoA, 'a');
  fs.writeFileSync(videoB, 'b');

  let t = 5;
  const spans: Array<[number, number]> = [];
  for (let i = 0; i < 60; i += 1) {
    const dur = 1.2 + ((i * 7) % 5) * 0.4;
    const gap = 0.6 + ((i * 13) % 7) * 0.7;
    spans.push([t, t + dur]);
    t += dur + gap;
  }
  const fmt = (sec: number) => {
    const h = Math.floor(sec / 3600);
    const m = Math.floor((sec % 3600) / 60);
    const s = Math.floor(sec % 60);
    const ms = Math.round((sec - Math.floor(sec)) * 1000);
    return `${String(h).padStart(2, '0')}:${String(m).padStart(2, '0')}:${String(s).padStart(2, '0')},${String(ms).padStart(3, '0')}`;
  };
  const srt = spans
    .map(([s, e], i) => `${i + 1}\n${fmt(s)} --> ${fmt(e)}\nLine ${i + 1}\n`)
    .join('\n');
  fs.writeFileSync(refPath, srt, 'utf8');
  fs.writeFileSync(targetPath, srt, 'utf8');

  let switched = false;
  const sentCommands: Array<(string | number)[]> = [];
  await triggerSubsyncFromConfig(
    makeDeps({
      getMpvClient: () => ({
        connected: true,
        currentAudioStreamIndex: null,
        send: (payload) => {
          sentCommands.push(payload.command);
        },
        requestProperty: async (name: string) => {
          if (name === 'sub-delay') {
            switched = true;
            return 2.5;
          }
          if (name === 'path') return switched ? videoB : videoA;
          if (name === 'sid') return 1;
          if (name === 'secondary-sid') return 2;
          if (name === 'duration') return 600;
          if (name === 'track-list') {
            return [
              {
                id: 1,
                type: 'sub',
                selected: true,
                external: true,
                lang: 'jpn',
                'external-filename': targetPath,
              },
              {
                id: 2,
                type: 'sub',
                selected: true,
                external: true,
                lang: 'eng',
                'external-filename': refPath,
              },
            ];
          }
          return null;
        },
      }),
      getResolvedConfig: () => ({
        mode: 'auto',
        alassPath: '/missing/alass',
        ffsubsyncPath: '/missing/ffsubsync',
        ffmpegPath: '/missing/ffmpeg',
        replace: true,
      }),
    }),
  );

  assert.equal(switched, true);
  assert.deepEqual(sentCommands, []);
});

test('triggerSubsyncFromConfig on Jellyfin remote stream uses preloaded external reference without calling ffmpeg on embedded tracks', async () => {
  const tmpDir = fs.mkdtempSync(path.join(os.tmpdir(), 'subsync-remote-external-first-'));
  const targetPath = path.join(tmpDir, 'jimaku.ja.srt');
  const preloadedEngPath = path.join(tmpDir, 'jellyfin-eng.srt');
  const ffmpegCallsLog = path.join(tmpDir, 'ffmpeg-calls.log');
  const fakeFfmpeg = path.join(tmpDir, 'ffmpeg.sh');
  const spans = generateSyntheticSpans(7n, 1442695040888963407n, 900);

  writeSrtFromSpans(targetPath, spans, 2.4);
  writeSrtFromSpans(preloadedEngPath, spans, 0);
  writeExecutableScript(
    fakeFfmpeg,
    `#!/bin/sh
echo "CALL:$*" >> "${toShellPath(ffmpegCallsLog)}"
exit 1
`,
  );

  const osd: string[] = [];
  let modalOpened = false;

  await triggerSubsyncFromConfig(
    makeDeps({
      getMpvClient: () => ({
        connected: true,
        currentAudioStreamIndex: 1,
        send: () => {},
        requestProperty: async (name: string) => {
          if (name === 'path') {
            return 'http://pve-main:8096/Videos/item-1/stream?static=true&ApiKey=secret-token&MediaSourceId=ms-1';
          }
          if (name === 'sid') return 1;
          if (name === 'secondary-sid') return 4;
          if (name === 'duration') return 1420;
          if (name === 'track-list') {
            return [
              {
                id: 1,
                type: 'sub',
                selected: true,
                external: true,
                lang: 'jpn',
                'external-filename': targetPath,
              },
              {
                id: 2,
                type: 'sub',
                selected: false,
                external: false,
                lang: 'eng',
                title: 'English',
                codec: 'subrip',
                'ff-index': 2,
              },
              {
                id: 3,
                type: 'sub',
                selected: false,
                external: false,
                lang: 'spa',
                title: 'Spanish',
                codec: 'subrip',
                'ff-index': 3,
              },
              {
                id: 4,
                type: 'sub',
                selected: true,
                external: true,
                lang: 'eng',
                title: 'English',
                'external-filename': preloadedEngPath,
              },
            ];
          }
          return null;
        },
      }),
      getResolvedConfig: () => ({
        mode: 'auto',
        alassPath: '/missing/alass',
        ffsubsyncPath: '/missing/ffsubsync',
        ffmpegPath: fakeFfmpeg,
        replace: false,
      }),
      openManualPicker: () => {
        modalOpened = true;
      },
      showMpvOsd: (text) => {
        osd.push(text);
      },
    }),
  );

  assert.equal(modalOpened, false);
  assert.equal(
    fs.existsSync(ffmpegCallsLog),
    false,
    `expected zero ffmpeg calls on remote stream when external reference succeeds, got: ${fs.existsSync(ffmpegCallsLog) ? fs.readFileSync(ffmpegCallsLog, 'utf8') : ''}`,
  );
  assert.ok(
    osd.some((line) => line.startsWith('Synced via') && line.includes('-2.4')),
    `expected sync around -2.4s, got: ${osd.join(' | ')}`,
  );
});

test('triggerSubsyncFromConfig on non-Jellyfin remote stream extracts embedded candidates in a single ffmpeg pass', async () => {
  const tmpDir = fs.mkdtempSync(path.join(os.tmpdir(), 'subsync-remote-single-pass-'));
  const targetPath = path.join(tmpDir, 'jimaku.ja.srt');
  const embeddedEngPath = path.join(tmpDir, 'embedded-eng.srt');
  const embeddedSpaPath = path.join(tmpDir, 'embedded-spa.srt');
  const ffmpegCallsLog = path.join(tmpDir, 'ffmpeg-calls.log');
  const fakeFfmpeg = path.join(tmpDir, 'ffmpeg.sh');
  const spans = generateSyntheticSpans(7n, 1442695040888963407n, 900);

  writeSrtFromSpans(targetPath, spans, 2.8);
  writeSrtFromSpans(embeddedEngPath, spans, 0);
  writeSrtFromSpans(embeddedSpaPath, spans, 0);
  writeExecutableScript(
    fakeFfmpeg,
    `#!/bin/sh
echo "CALL:$*" >> "${toShellPath(ffmpegCallsLog)}"
prev=""
cur_map=""
for arg in "$@"; do
  if [ "$prev" = "-map" ]; then cur_map="$arg"; fi
  case "$arg" in
    *.srt)
      if [ "$cur_map" = "0:2" ]; then cp "${toShellPath(embeddedEngPath)}" "$arg"; fi
      if [ "$cur_map" = "0:3" ]; then cp "${toShellPath(embeddedSpaPath)}" "$arg"; fi
      ;;
  esac
  prev="$arg"
done
exit 0
`,
  );

  const osd: string[] = [];
  let modalOpened = false;

  await triggerSubsyncFromConfig(
    makeDeps({
      getMpvClient: () => ({
        connected: true,
        currentAudioStreamIndex: 1,
        send: () => {},
        requestProperty: async (name: string) => {
          if (name === 'path') return 'https://media.example.test/episode01.mkv';
          if (name === 'sid') return 1;
          if (name === 'secondary-sid') return 2;
          if (name === 'duration') return 1420;
          if (name === 'track-list') {
            return [
              {
                id: 1,
                type: 'sub',
                selected: true,
                external: true,
                lang: 'jpn',
                'external-filename': targetPath,
              },
              {
                id: 2,
                type: 'sub',
                selected: true,
                external: false,
                lang: 'eng',
                title: 'English',
                codec: 'subrip',
                'ff-index': 2,
              },
              {
                id: 3,
                type: 'sub',
                selected: false,
                external: false,
                lang: 'spa',
                title: 'Spanish',
                codec: 'subrip',
                'ff-index': 3,
              },
            ];
          }
          return null;
        },
      }),
      getResolvedConfig: () => ({
        mode: 'auto',
        alassPath: '/missing/alass',
        ffsubsyncPath: '/missing/ffsubsync',
        ffmpegPath: fakeFfmpeg,
        replace: false,
      }),
      openManualPicker: () => {
        modalOpened = true;
      },
      showMpvOsd: (text) => {
        osd.push(text);
      },
    }),
  );

  assert.equal(modalOpened, false);
  const calls = fs.readFileSync(ffmpegCallsLog, 'utf8').trim().split('\n');
  assert.equal(
    calls.length,
    1,
    `expected single ffmpeg pass on remote stream, got ${calls.length}: ${calls.join(' | ')}`,
  );
  assert.ok(
    osd.some((line) => line.startsWith('Synced via') && line.includes('-2.8')),
    `expected sync around -2.8s, got: ${osd.join(' | ')}`,
  );
});

test('triggerSubsyncFromConfig on local MKV with external reference and embedded track uses sampled audio fast path first', async () => {
  const tmpDir = fs.mkdtempSync(path.join(os.tmpdir(), 'subsync-local-mixed-fastpath-'));
  const videoPath = path.join(tmpDir, 'ep01.mkv');
  const targetPath = path.join(tmpDir, 'ep01.ja.srt');
  const externalRefPath = path.join(tmpDir, 'ep01.en.srt');
  const pcmPath = path.join(tmpDir, 'speech.pcm');
  const ffmpegCallsLog = path.join(tmpDir, 'ffmpeg-calls.log');
  const fakeFfmpeg = path.join(tmpDir, 'ffmpeg.sh');
  const spans = generateSyntheticSpans(7n, 1442695040888963407n, 900);

  fs.writeFileSync(videoPath, 'video');
  writeSrtFromSpans(targetPath, spans, 2.6);
  writeSrtFromSpans(externalRefPath, spans, 0);
  writeSpeechPcmFile(pcmPath, spans, 920);
  writeExecutableScript(
    fakeFfmpeg,
    `#!/bin/sh
echo "CALL:$*" >> "${toShellPath(ffmpegCallsLog)}"
ss=0
dur=0
prev=""
for arg in "$@"; do
  if [ "$prev" = "-ss" ]; then ss="$arg"; fi
  if [ "$prev" = "-t" ]; then dur="$arg"; fi
  prev="$arg"
done
if [ "$dur" -gt 0 ] 2>/dev/null; then
  dd if="${toShellPath(pcmPath)}" bs=16000 skip="$ss" count="$dur" 2>/dev/null
else
  cat "${toShellPath(pcmPath)}"
fi
exit 0
`,
  );

  let modalOpened = false;
  const osd: string[] = [];

  await triggerSubsyncFromConfig(
    makeDeps({
      getMpvClient: () => ({
        connected: true,
        currentAudioStreamIndex: 1,
        send: () => {},
        requestProperty: async (name: string) => {
          if (name === 'path') return videoPath;
          if (name === 'sid') return 1;
          if (name === 'secondary-sid') return 3;
          if (name === 'duration') return 920;
          if (name === 'track-list') {
            return [
              {
                id: 1,
                type: 'sub',
                selected: true,
                external: true,
                lang: 'jpn',
                'external-filename': targetPath,
              },
              {
                id: 2,
                type: 'sub',
                selected: false,
                external: false,
                lang: 'eng',
                title: 'English (Embedded)',
                codec: 'subrip',
                'ff-index': 2,
              },
              {
                id: 3,
                type: 'sub',
                selected: true,
                external: true,
                lang: 'eng',
                title: 'English (External)',
                'external-filename': externalRefPath,
              },
            ];
          }
          return null;
        },
      }),
      getResolvedConfig: () => ({
        mode: 'auto',
        alassPath: '/missing/alass',
        ffsubsyncPath: '/missing/ffsubsync',
        ffmpegPath: fakeFfmpeg,
        replace: false,
      }),
      openManualPicker: () => {
        modalOpened = true;
      },
      showMpvOsd: (text) => {
        osd.push(text);
      },
    }),
  );

  assert.equal(modalOpened, false);
  const calls = fs.readFileSync(ffmpegCallsLog, 'utf8').trim().split('\n');
  assert.ok(
    calls.length >= 2 && calls.every((line) => line.includes('-ss ') && line.includes('-t 60')),
    `expected only sampled -ss/-t 60 calls without full MKV rip, got: ${calls.join(' | ')}`,
  );
  assert.ok(
    osd.some((line) => line.startsWith('Synced via') && line.includes('-2.6')),
    `expected sync around -2.6s, got: ${osd.join(' | ')}`,
  );
});

test('triggerSubsyncFromConfig on Jellyfin remote stream with embedded-only references fetches via Jellyfin subtitle endpoint without ffmpeg', async () => {
  const tmpDir = fs.mkdtempSync(path.join(os.tmpdir(), 'subsync-jellyfin-embedded-http-'));
  const targetPath = path.join(tmpDir, 'jimaku.ja.srt');
  const engSrtPath = path.join(tmpDir, 'eng.srt');
  const ffmpegCallsLog = path.join(tmpDir, 'ffmpeg-calls.log');
  const fakeFfmpeg = path.join(tmpDir, 'ffmpeg.sh');
  const spans = generateSyntheticSpans(7n, 1442695040888963407n, 900);

  writeSrtFromSpans(targetPath, spans, 2.3);
  writeSrtFromSpans(engSrtPath, spans, 0);
  const engSrtText = fs.readFileSync(engSrtPath, 'utf8');
  writeExecutableScript(
    fakeFfmpeg,
    `#!/bin/sh
echo "CALL:$*" >> "${toShellPath(ffmpegCallsLog)}"
exit 1
`,
  );

  const fetchedUrls: string[] = [];
  const fakeFetch: typeof fetch = (async (input: string | URL | Request) => {
    const url = String(input);
    fetchedUrls.push(url);
    if (url.includes('/Subtitles/2/Stream.srt')) {
      return new Response(engSrtText, { status: 200 });
    }
    return new Response('not found', { status: 404 });
  }) as typeof fetch;

  const osd: string[] = [];
  let modalOpened = false;

  await triggerSubsyncFromConfig(
    makeDeps({
      fetchImpl: fakeFetch,
      getMpvClient: () => ({
        connected: true,
        currentAudioStreamIndex: 1,
        send: () => {},
        requestProperty: async (name: string) => {
          if (name === 'path') {
            return 'http://pve-main:8096/Videos/item-9/stream?static=true&ApiKey=secret-token&MediaSourceId=ms-9';
          }
          if (name === 'sid') return 1;
          if (name === 'secondary-sid') return null;
          if (name === 'duration') return 1420;
          if (name === 'track-list') {
            return [
              {
                id: 1,
                type: 'sub',
                selected: true,
                external: true,
                lang: 'jpn',
                'external-filename': targetPath,
              },
              {
                id: 2,
                type: 'sub',
                selected: false,
                external: false,
                lang: 'eng',
                title: 'English (Full)',
                codec: 'subrip',
                'ff-index': 2,
              },
              {
                id: 3,
                type: 'sub',
                selected: false,
                external: false,
                lang: 'spa',
                title: 'Spanish',
                codec: 'subrip',
                'ff-index': 3,
              },
            ];
          }
          return null;
        },
      }),
      getResolvedConfig: () => ({
        mode: 'auto',
        alassPath: '/missing/alass',
        ffsubsyncPath: '/missing/ffsubsync',
        ffmpegPath: fakeFfmpeg,
        replace: false,
      }),
      openManualPicker: () => {
        modalOpened = true;
      },
      showMpvOsd: (text) => {
        osd.push(text);
      },
    }),
  );

  assert.equal(modalOpened, false);
  assert.equal(fs.existsSync(ffmpegCallsLog), false, 'expected zero ffmpeg calls');
  assert.deepEqual(fetchedUrls, [
    'http://pve-main:8096/Videos/item-9/ms-9/Subtitles/2/Stream.srt?ApiKey=secret-token',
  ]);
  assert.ok(
    osd.some((line) => line.startsWith('Synced via') && line.includes('-2.3')),
    `expected sync around -2.3s, got: ${osd.join(' | ')}`,
  );
});

test('openSubsyncManualPicker on remote stream skips ffmpeg extraction of embedded tracks', async () => {
  const tmpDir = fs.mkdtempSync(path.join(os.tmpdir(), 'subsync-remote-picker-'));
  const targetPath = path.join(tmpDir, 'jimaku.ja.srt');
  const ffmpegCallsLog = path.join(tmpDir, 'ffmpeg-calls.log');
  const fakeFfmpeg = path.join(tmpDir, 'ffmpeg.sh');
  const spans = generateSyntheticSpans(7n, 1442695040888963407n, 200);

  writeSrtFromSpans(targetPath, spans, 0);
  writeExecutableScript(
    fakeFfmpeg,
    `#!/bin/sh
echo "CALL:$*" >> "${toShellPath(ffmpegCallsLog)}"
exit 1
`,
  );

  const receivedPayloads: SubsyncManualPayload[] = [];
  const opened = await openSubsyncManualPicker(
    makeDeps({
      getMpvClient: () => ({
        connected: true,
        currentAudioStreamIndex: 1,
        send: () => {},
        requestProperty: async (name: string) => {
          if (name === 'path') {
            return 'http://pve-main:8096/Videos/item-10/stream?static=true&ApiKey=secret-token&MediaSourceId=ms-10';
          }
          if (name === 'sid') return 1;
          if (name === 'secondary-sid') return 2;
          if (name === 'duration') return 1420;
          if (name === 'track-list') {
            return [
              {
                id: 1,
                type: 'sub',
                selected: true,
                external: true,
                lang: 'jpn',
                'external-filename': targetPath,
              },
              {
                id: 2,
                type: 'sub',
                selected: true,
                external: false,
                lang: 'eng',
                title: 'English',
                codec: 'subrip',
                'ff-index': 2,
              },
            ];
          }
          return null;
        },
      }),
      getResolvedConfig: () => ({
        mode: 'auto',
        alassPath: '/missing/alass',
        ffsubsyncPath: '/missing/ffsubsync',
        ffmpegPath: fakeFfmpeg,
        replace: false,
      }),
      openManualPicker: (nextPayload) => {
        receivedPayloads.push(nextPayload);
      },
    }),
  );

  assert.equal(opened, true);
  assert.equal(fs.existsSync(ffmpegCallsLog), false, 'expected zero ffmpeg calls opening picker');
  const payload = receivedPayloads[0];
  assert.ok(payload !== undefined);
  assert.equal(
    payload.referenceCandidates?.some((c) => c.trackId === 2),
    true,
  );
});

test('runSubsyncManual builtin on Jellyfin stream fetches embedded reference via Jellyfin endpoint without ffmpeg', async () => {
  const tmpDir = fs.mkdtempSync(path.join(os.tmpdir(), 'subsync-jellyfin-manual-http-'));
  const targetPath = path.join(tmpDir, 'jimaku.ja.srt');
  const engSrtPath = path.join(tmpDir, 'eng.srt');
  const ffmpegCallsLog = path.join(tmpDir, 'ffmpeg-calls.log');
  const fakeFfmpeg = path.join(tmpDir, 'ffmpeg.sh');
  const spans = generateSyntheticSpans(7n, 1442695040888963407n, 900);

  writeSrtFromSpans(targetPath, spans, 1.8);
  writeSrtFromSpans(engSrtPath, spans, 0);
  const engSrtText = fs.readFileSync(engSrtPath, 'utf8');
  writeExecutableScript(
    fakeFfmpeg,
    `#!/bin/sh
echo "CALL:$*" >> "${toShellPath(ffmpegCallsLog)}"
exit 1
`,
  );

  const fetchedUrls: string[] = [];
  const fakeFetch: typeof fetch = (async (input: string | URL | Request) => {
    fetchedUrls.push(String(input));
    return new Response(engSrtText, { status: 200 });
  }) as typeof fetch;

  const result = await runSubsyncManual(
    {
      engine: 'builtin',
      referenceMode: 'track',
      referenceTrackId: 2,
      targetTrackId: 1,
    },
    makeDeps({
      fetchImpl: fakeFetch,
      getMpvClient: () => ({
        connected: true,
        currentAudioStreamIndex: 1,
        send: () => {},
        requestProperty: async (name: string) => {
          if (name === 'path') {
            return 'http://pve-main:8096/Videos/item-11/stream?static=true&ApiKey=secret-token&MediaSourceId=ms-11';
          }
          if (name === 'sid') return 1;
          if (name === 'secondary-sid') return 2;
          if (name === 'duration') return 1420;
          if (name === 'track-list') {
            return [
              {
                id: 1,
                type: 'sub',
                selected: true,
                external: true,
                lang: 'jpn',
                'external-filename': targetPath,
              },
              {
                id: 2,
                type: 'sub',
                selected: true,
                external: false,
                lang: 'eng',
                title: 'English',
                codec: 'subrip',
                'ff-index': 2,
              },
            ];
          }
          return null;
        },
      }),
      getResolvedConfig: () => ({
        mode: 'auto',
        alassPath: '/missing/alass',
        ffsubsyncPath: '/missing/ffsubsync',
        ffmpegPath: fakeFfmpeg,
        replace: false,
      }),
    }),
  );

  assert.equal(result.ok, true);
  assert.equal(fs.existsSync(ffmpegCallsLog), false, 'expected zero ffmpeg calls');
  assert.deepEqual(fetchedUrls, [
    'http://pve-main:8096/Videos/item-11/ms-11/Subtitles/2/Stream.srt?ApiKey=secret-token',
  ]);
  assert.match(result.message, /-1\.80s/);
});

test('triggerSubsyncFromConfig keeps sampled misalignment verdict when escalated full audio is unavailable', async () => {
  const tmpDir = fs.mkdtempSync(path.join(os.tmpdir(), 'subsync-keep-misaligned-'));
  try {
    const videoPath = path.join(tmpDir, 'ep01.mkv');
    const targetPath = path.join(tmpDir, 'ep01.ja.srt');
    const misalignedExtPath = path.join(tmpDir, 'ep01.en.srt');
    const pcmPath = path.join(tmpDir, 'speech.pcm');
    const fakeFfmpeg = path.join(tmpDir, 'ffmpeg.sh');
    const spans = generateSyntheticSpans(7n, 1442695040888963407n, 900);

    fs.writeFileSync(videoPath, 'video');
    // Target and external reference share the same +5.0s offset off the actual audio,
    // so an unverified fallback would wrongly align target to the misaligned external ref!
    writeSrtFromSpans(targetPath, spans, 5.0);
    writeSrtFromSpans(misalignedExtPath, spans, 5.0);
    writeSpeechPcmFile(pcmPath, spans, 920);
    const originalTarget = fs.readFileSync(targetPath, 'utf8');

    // Sampled -ss/-t calls return real speech PCM; full-file audio extraction returns silence/empty.
    writeExecutableScript(
      fakeFfmpeg,
      `#!/bin/sh
ss=0
dur=0
prev=""
for arg in "$@"; do
  if [ "$prev" = "-ss" ]; then ss="$arg"; fi
  if [ "$prev" = "-t" ]; then dur="$arg"; fi
  prev="$arg"
done
if [ "$dur" -gt 0 ] 2>/dev/null; then
  dd if="${toShellPath(pcmPath)}" bs=16000 skip="$ss" count="$dur" 2>/dev/null
  exit 0
fi
# Full-file pass writes no audio bytes (simulating unavailable full audio) and no usable sub.
exit 0
`,
    );

    const modalPayloads: SubsyncManualPayload[] = [];
    const osd: string[] = [];

    await triggerSubsyncFromConfig(
      makeDeps({
        getMpvClient: () => ({
          connected: true,
          currentAudioStreamIndex: 1,
          send: () => {},
          requestProperty: async (name: string) => {
            if (name === 'path') return videoPath;
            if (name === 'sid') return 1;
            if (name === 'secondary-sid') return 2;
            if (name === 'duration') return 920;
            if (name === 'track-list') {
              return [
                {
                  id: 1,
                  type: 'sub',
                  selected: true,
                  external: true,
                  lang: 'jpn',
                  'external-filename': targetPath,
                },
                {
                  id: 2,
                  type: 'sub',
                  selected: true,
                  external: true,
                  lang: 'eng',
                  title: 'English (Bad)',
                  'external-filename': misalignedExtPath,
                },
                {
                  id: 3,
                  type: 'sub',
                  selected: false,
                  external: false,
                  lang: 'eng',
                  title: 'English (Empty Embedded)',
                  codec: 'subrip',
                  'ff-index': 3,
                },
              ];
            }
            return null;
          },
        }),
        getResolvedConfig: () => ({
          mode: 'auto',
          alassPath: '/missing/alass',
          ffsubsyncPath: '/missing/ffsubsync',
          ffmpegPath: fakeFfmpeg,
          replace: true,
        }),
        openManualPicker: (payload) => {
          modalPayloads.push(payload);
        },
        showMpvOsd: (text) => {
          osd.push(text);
        },
      }),
    );

    assert.equal(fs.readFileSync(targetPath, 'utf8'), originalTarget);
    const modalPayload = modalPayloads[0];
    assert.ok(modalPayload !== undefined, `expected guided modal, got OSD: ${osd.join(' | ')}`);
    assert.match(modalPayload.guidanceMessage ?? '', /misaligned with the audio/i);
  } finally {
    fs.rmSync(tmpDir, { recursive: true, force: true });
  }
});

test('triggerSubsyncFromConfig escalation extracts embedded tracks individually when combined rip fails', async () => {
  const tmpDir = fs.mkdtempSync(path.join(os.tmpdir(), 'subsync-escalation-fallback-'));
  try {
    const videoPath = path.join(tmpDir, 'ep01.mkv');
    const targetPath = path.join(tmpDir, 'ep01.ja.srt');
    const misalignedExtPath = path.join(tmpDir, 'ep01.bad.en.srt');
    const goodEmbeddedPath = path.join(tmpDir, 'fixture-embedded.srt');
    const pcmPath = path.join(tmpDir, 'speech.pcm');
    const fakeFfmpeg = path.join(tmpDir, 'ffmpeg.sh');
    const spans = generateSyntheticSpans(7n, 1442695040888963407n, 900);

    fs.writeFileSync(videoPath, 'video');
    writeSrtFromSpans(targetPath, spans, 2.5);
    writeSrtFromSpans(misalignedExtPath, spans, 6.0);
    writeSrtFromSpans(goodEmbeddedPath, spans, 0);
    writeSpeechPcmFile(pcmPath, spans, 920);

    // Sampled -ss/-t calls succeed; combined rip (has pipe:1 + *.srt) fails; full audio-only fails;
    // individual embedded extraction (only *.srt, no pipe:1) succeeds for 0:3.
    writeExecutableScript(
      fakeFfmpeg,
      `#!/bin/sh
ss=0
dur=0
has_pipe=0
out_srt=""
prev=""
cur_map=""
for arg in "$@"; do
  if [ "$prev" = "-ss" ]; then ss="$arg"; fi
  if [ "$prev" = "-t" ]; then dur="$arg"; fi
  if [ "$prev" = "-map" ]; then cur_map="$arg"; fi
  if [ "$arg" = "pipe:1" ]; then has_pipe=1; fi
  case "$arg" in
    *.srt) out_srt="$arg" ;;
  esac
  prev="$arg"
done
if [ "$dur" -gt 0 ] 2>/dev/null; then
  dd if="${toShellPath(pcmPath)}" bs=16000 skip="$ss" count="$dur" 2>/dev/null
  exit 0
fi
if [ "$has_pipe" = "1" ]; then
  exit 1
fi
if [ -n "$out_srt" ] && [ "$cur_map" = "0:3" ]; then
  cp "${toShellPath(goodEmbeddedPath)}" "$out_srt"
  exit 0
fi
exit 1
`,
    );

    let modalOpened = false;
    const osd: string[] = [];

    await triggerSubsyncFromConfig(
      makeDeps({
        getMpvClient: () => ({
          connected: true,
          currentAudioStreamIndex: 1,
          send: () => {},
          requestProperty: async (name: string) => {
            if (name === 'path') return videoPath;
            if (name === 'sid') return 1;
            if (name === 'secondary-sid') return 2;
            if (name === 'duration') return 920;
            if (name === 'track-list') {
              return [
                {
                  id: 1,
                  type: 'sub',
                  selected: true,
                  external: true,
                  lang: 'jpn',
                  'external-filename': targetPath,
                },
                {
                  id: 2,
                  type: 'sub',
                  selected: true,
                  external: true,
                  lang: 'eng',
                  title: 'English (Bad External)',
                  'external-filename': misalignedExtPath,
                },
                {
                  id: 3,
                  type: 'sub',
                  selected: false,
                  external: false,
                  lang: 'eng',
                  title: 'English (Embedded)',
                  codec: 'subrip',
                  'ff-index': 3,
                },
              ];
            }
            return null;
          },
        }),
        getResolvedConfig: () => ({
          mode: 'auto',
          alassPath: '/missing/alass',
          ffsubsyncPath: '/missing/ffsubsync',
          ffmpegPath: fakeFfmpeg,
          replace: false,
        }),
        openManualPicker: () => {
          modalOpened = true;
        },
        showMpvOsd: (text) => {
          osd.push(text);
        },
      }),
    );

    assert.equal(modalOpened, false);
    assert.ok(
      osd.some((line) => line.includes('English (Embedded)') && line.includes('-2.5')),
      `expected sync via embedded fallback track around -2.5s, got: ${osd.join(' | ')}`,
    );
  } finally {
    fs.rmSync(tmpDir, { recursive: true, force: true });
  }
});

test('triggerSubsyncFromConfig on non-Jellyfin remote stream falls back across lower-ranked embedded tracks when combined pass fails', async () => {
  const tmpDir = fs.mkdtempSync(path.join(os.tmpdir(), 'subsync-remote-sibling-fallback-'));
  try {
    const targetPath = path.join(tmpDir, 'jimaku.ja.srt');
    const embeddedSpaPath = path.join(tmpDir, 'embedded-spa.srt');
    const fakeFfmpeg = path.join(tmpDir, 'ffmpeg.sh');
    const spans = generateSyntheticSpans(7n, 1442695040888963407n, 900);

    writeSrtFromSpans(targetPath, spans, 2.1);
    writeSrtFromSpans(embeddedSpaPath, spans, 0);

    // Combined pass (contains 0:2) fails because track 0:2 is corrupt; individual 0:2 fails;
    // individual 0:3 succeeds!
    writeExecutableScript(
      fakeFfmpeg,
      `#!/bin/sh
has_bad=0
out_srt=""
prev=""
cur_map=""
for arg in "$@"; do
  if [ "$prev" = "-map" ]; then cur_map="$arg"; fi
  if [ "$cur_map" = "0:2" ]; then has_bad=1; fi
  case "$arg" in
    *.srt) out_srt="$arg" ;;
  esac
  prev="$arg"
done
if [ "$has_bad" = "1" ]; then
  exit 1
fi
if [ -n "$out_srt" ] && [ "$cur_map" = "0:3" ]; then
  cp "${toShellPath(embeddedSpaPath)}" "$out_srt"
  exit 0
fi
exit 1
`,
    );

    let modalOpened = false;
    const osd: string[] = [];

    await triggerSubsyncFromConfig(
      makeDeps({
        getMpvClient: () => ({
          connected: true,
          currentAudioStreamIndex: 1,
          send: () => {},
          requestProperty: async (name: string) => {
            if (name === 'path') return 'https://media.example.test/episode02.mkv';
            if (name === 'sid') return 1;
            if (name === 'secondary-sid') return 2;
            if (name === 'duration') return 1420;
            if (name === 'track-list') {
              return [
                {
                  id: 1,
                  type: 'sub',
                  selected: true,
                  external: true,
                  lang: 'jpn',
                  'external-filename': targetPath,
                },
                {
                  id: 2,
                  type: 'sub',
                  selected: true,
                  external: false,
                  lang: 'eng',
                  title: 'English (Broken)',
                  codec: 'subrip',
                  'ff-index': 2,
                },
                {
                  id: 3,
                  type: 'sub',
                  selected: false,
                  external: false,
                  lang: 'spa',
                  title: 'Spanish (Healthy)',
                  codec: 'subrip',
                  'ff-index': 3,
                },
              ];
            }
            return null;
          },
        }),
        getResolvedConfig: () => ({
          mode: 'auto',
          alassPath: '/missing/alass',
          ffsubsyncPath: '/missing/ffsubsync',
          ffmpegPath: fakeFfmpeg,
          replace: false,
        }),
        openManualPicker: () => {
          modalOpened = true;
        },
        showMpvOsd: (text) => {
          osd.push(text);
        },
      }),
    );

    assert.equal(modalOpened, false);
    assert.ok(
      osd.some((line) => line.includes('Spanish (Healthy)') && line.includes('-2.1')),
      `expected sync via healthy sibling track around -2.1s, got: ${osd.join(' | ')}`,
    );
  } finally {
    fs.rmSync(tmpDir, { recursive: true, force: true });
  }
});

test('runSubsyncManual alass on Jellyfin stream with external target does not require ffmpeg when reference fetches via HTTP', async () => {
  const tmpDir = fs.mkdtempSync(path.join(os.tmpdir(), 'subsync-jellyfin-alass-no-ffmpeg-'));
  try {
    const targetPath = path.join(tmpDir, 'jimaku.ja.srt');
    const engSrtPath = path.join(tmpDir, 'eng.srt');
    const fakeAlass = path.join(tmpDir, 'alass.sh');
    const spans = generateSyntheticSpans(7n, 1442695040888963407n, 200);

    writeSrtFromSpans(targetPath, spans, 1.5);
    writeSrtFromSpans(engSrtPath, spans, 0);
    const engSrtText = fs.readFileSync(engSrtPath, 'utf8');
    writeExecutableScript(
      fakeAlass,
      `#!/bin/sh
cp "$2" "$3"
exit 0
`,
    );

    const fakeFetch: typeof fetch = (async () =>
      new Response(engSrtText, { status: 200 })) as typeof fetch;

    const result = await runSubsyncManual(
      {
        engine: 'alass',
        referenceMode: 'track',
        referenceTrackId: 2,
        targetTrackId: 1,
      },
      makeDeps({
        fetchImpl: fakeFetch,
        getMpvClient: () => ({
          connected: true,
          currentAudioStreamIndex: 1,
          send: () => {},
          requestProperty: async (name: string) => {
            if (name === 'path') {
              return 'http://pve-main:8096/Videos/item-12/stream?static=true&ApiKey=secret-token&MediaSourceId=ms-12';
            }
            if (name === 'sid') return 1;
            if (name === 'secondary-sid') return 2;
            if (name === 'duration') return 1420;
            if (name === 'track-list') {
              return [
                {
                  id: 1,
                  type: 'sub',
                  selected: true,
                  external: true,
                  lang: 'jpn',
                  'external-filename': targetPath,
                },
                {
                  id: 2,
                  type: 'sub',
                  selected: true,
                  external: false,
                  lang: 'eng',
                  title: 'English',
                  codec: 'subrip',
                  'ff-index': 2,
                },
              ];
            }
            return null;
          },
        }),
        getResolvedConfig: () => ({
          mode: 'auto',
          alassPath: fakeAlass,
          ffsubsyncPath: '/missing/ffsubsync',
          ffmpegPath: '/missing/ffmpeg',
          replace: false,
        }),
      }),
    );

    assert.equal(result.ok, true);
    assert.match(result.message, /alass/i);
  } finally {
    fs.rmSync(tmpDir, { recursive: true, force: true });
  }
});

test('runSubsyncManual alass with external reference track does not require ffmpeg', async () => {
  const tmpDir = fs.mkdtempSync(path.join(os.tmpdir(), 'subsync-alass-ext-ref-no-ffmpeg-'));
  try {
    const targetPath = path.join(tmpDir, 'ep01.ja.srt');
    const refPath = path.join(tmpDir, 'ep01.en.srt');
    const fakeAlass = path.join(tmpDir, 'alass.sh');
    const spans = generateSyntheticSpans(7n, 1442695040888963407n, 200);

    writeSrtFromSpans(targetPath, spans, 1.5);
    writeSrtFromSpans(refPath, spans, 0);
    writeExecutableScript(
      fakeAlass,
      `#!/bin/sh
cp "$2" "$3"
exit 0
`,
    );

    const result = await runSubsyncManual(
      {
        engine: 'alass',
        referenceMode: 'track',
        referenceTrackId: 2,
        targetTrackId: 1,
      },
      makeDeps({
        getMpvClient: () => ({
          connected: true,
          currentAudioStreamIndex: 1,
          send: () => {},
          requestProperty: async (name: string) => {
            if (name === 'path') return path.join(tmpDir, 'ep01.mkv');
            if (name === 'sid') return 1;
            if (name === 'secondary-sid') return 2;
            if (name === 'duration') return 1420;
            if (name === 'track-list') {
              return [
                {
                  id: 1,
                  type: 'sub',
                  selected: true,
                  external: true,
                  lang: 'jpn',
                  'external-filename': targetPath,
                },
                {
                  id: 2,
                  type: 'sub',
                  selected: true,
                  external: true,
                  lang: 'eng',
                  title: 'English',
                  'external-filename': refPath,
                },
              ];
            }
            return null;
          },
        }),
        getResolvedConfig: () => ({
          mode: 'auto',
          alassPath: fakeAlass,
          ffsubsyncPath: '/missing/ffsubsync',
          ffmpegPath: '/missing/ffmpeg',
          replace: false,
        }),
      }),
    );

    assert.equal(result.ok, true);
    assert.match(result.message, /alass/i);
  } finally {
    fs.rmSync(tmpDir, { recursive: true, force: true });
  }
});

test('triggerSubsyncFromConfig on remote stream retries omitted embedded track when combined pass returns partial map', async () => {
  const tmpDir = fs.mkdtempSync(path.join(os.tmpdir(), 'subsync-remote-partial-batch-'));
  try {
    const targetPath = path.join(tmpDir, 'jimaku.ja.srt');
    const unrelatedEngPath = path.join(tmpDir, 'unrelated-eng.srt');
    const goodSpaPath = path.join(tmpDir, 'good-spa.srt');
    const ffmpegCallsLog = path.join(tmpDir, 'ffmpeg-calls.log');
    const fakeFfmpeg = path.join(tmpDir, 'ffmpeg.sh');
    const targetSpans = generateSyntheticSpans(7n, 1442695040888963407n, 900);
    const unrelatedSpans = generateSyntheticSpans(99n, 314159265358979323n, 900);

    writeSrtFromSpans(targetPath, targetSpans, 2.2);
    writeSrtFromSpans(unrelatedEngPath, unrelatedSpans, 0);
    writeSrtFromSpans(goodSpaPath, targetSpans, 0);

    // Combined pass (2 maps) exits 0 but only writes 0:2 (omitting 0:3);
    // individual call for 0:3 writes goodSpaPath.
    writeExecutableScript(
      fakeFfmpeg,
      `#!/bin/sh
map_count=0
maps=""
prev=""
cur_map=""
out_for_2=""
out_for_3=""
for arg in "$@"; do
  if [ "$prev" = "-map" ]; then
    cur_map="$arg"
    map_count=$((map_count + 1))
    maps="$maps $arg"
  fi
  case "$arg" in
    *.srt)
      if [ "$cur_map" = "0:2" ]; then out_for_2="$arg"; fi
      if [ "$cur_map" = "0:3" ]; then out_for_3="$arg"; fi
      ;;
  esac
  prev="$arg"
done
echo "MAPS:$maps" >> "${toShellPath(ffmpegCallsLog)}"
if [ "$map_count" -ge 2 ]; then
  if [ -n "$out_for_2" ]; then cp "${toShellPath(unrelatedEngPath)}" "$out_for_2"; fi
  exit 0
fi
if [ -n "$out_for_3" ]; then
  cp "${toShellPath(goodSpaPath)}" "$out_for_3"
  exit 0
fi
exit 1
`,
    );

    let modalOpened = false;
    const osd: string[] = [];

    await triggerSubsyncFromConfig(
      makeDeps({
        getMpvClient: () => ({
          connected: true,
          currentAudioStreamIndex: 1,
          send: () => {},
          requestProperty: async (name: string) => {
            if (name === 'path') return 'https://media.example.test/episode03.mkv';
            if (name === 'sid') return 1;
            if (name === 'secondary-sid') return 2;
            if (name === 'duration') return 1420;
            if (name === 'track-list') {
              return [
                {
                  id: 1,
                  type: 'sub',
                  selected: true,
                  external: true,
                  lang: 'jpn',
                  'external-filename': targetPath,
                },
                {
                  id: 2,
                  type: 'sub',
                  selected: true,
                  external: false,
                  lang: 'eng',
                  title: 'English (Wrong Ep)',
                  codec: 'subrip',
                  'ff-index': 2,
                },
                {
                  id: 3,
                  type: 'sub',
                  selected: false,
                  external: false,
                  lang: 'spa',
                  title: 'Spanish (Omitted From Batch)',
                  codec: 'subrip',
                  'ff-index': 3,
                },
              ];
            }
            return null;
          },
        }),
        getResolvedConfig: () => ({
          mode: 'auto',
          alassPath: '/missing/alass',
          ffsubsyncPath: '/missing/ffsubsync',
          ffmpegPath: fakeFfmpeg,
          replace: false,
        }),
        openManualPicker: () => {
          modalOpened = true;
        },
        showMpvOsd: (text) => {
          osd.push(text);
        },
      }),
    );

    assert.equal(modalOpened, false);
    const calls = fs.readFileSync(ffmpegCallsLog, 'utf8').trim().split('\n');
    assert.equal(
      calls.length,
      2,
      `expected combined pass followed by single omitted-track retry, got: ${calls.join(' | ')}`,
    );
    assert.ok(
      calls[0]!.includes('0:2') && calls[0]!.includes('0:3'),
      `expected first call to map both 0:2 and 0:3, got: ${calls[0]}`,
    );
    assert.ok(
      calls[1]!.includes('0:3') && !calls[1]!.includes('0:2'),
      `expected second call to retry only 0:3, got: ${calls[1]}`,
    );
    assert.ok(
      osd.some((line) => line.includes('Spanish (Omitted From Batch)') && line.includes('-2.2')),
      `expected sync via omitted sibling track around -2.2s, got: ${osd.join(' | ')}`,
    );
  } finally {
    fs.rmSync(tmpDir, { recursive: true, force: true });
  }
});

test('triggerSubsyncFromConfig on remote stream retries zero-event batch entry individually', async () => {
  const tmpDir = fs.mkdtempSync(path.join(os.tmpdir(), 'subsync-remote-empty-batch-entry-'));
  try {
    const targetPath = path.join(tmpDir, 'jimaku.ja.srt');
    const unrelatedEngPath = path.join(tmpDir, 'unrelated-eng.srt');
    const goodSpaPath = path.join(tmpDir, 'good-spa.srt');
    const ffmpegCallsLog = path.join(tmpDir, 'ffmpeg-calls.log');
    const fakeFfmpeg = path.join(tmpDir, 'ffmpeg.sh');
    const targetSpans = generateSyntheticSpans(7n, 1442695040888963407n, 900);
    const unrelatedSpans = generateSyntheticSpans(99n, 314159265358979323n, 900);

    writeSrtFromSpans(targetPath, targetSpans, 2.2);
    writeSrtFromSpans(unrelatedEngPath, unrelatedSpans, 0);
    writeSrtFromSpans(goodSpaPath, targetSpans, 0);

    // Combined pass (2 maps) writes unrelated 0:2 and an empty file (0 cues) for 0:3;
    // individual call for 0:3 writes goodSpaPath.
    writeExecutableScript(
      fakeFfmpeg,
      `#!/bin/sh
map_count=0
maps=""
prev=""
cur_map=""
out_for_2=""
out_for_3=""
for arg in "$@"; do
  if [ "$prev" = "-map" ]; then
    cur_map="$arg"
    map_count=$((map_count + 1))
    maps="$maps $arg"
  fi
  case "$arg" in
    *.srt)
      if [ "$cur_map" = "0:2" ]; then out_for_2="$arg"; fi
      if [ "$cur_map" = "0:3" ]; then out_for_3="$arg"; fi
      ;;
  esac
  prev="$arg"
done
echo "MAPS:$maps" >> "${toShellPath(ffmpegCallsLog)}"
if [ "$map_count" -ge 2 ]; then
  if [ -n "$out_for_2" ]; then cp "${toShellPath(unrelatedEngPath)}" "$out_for_2"; fi
  if [ -n "$out_for_3" ]; then : > "$out_for_3"; fi
  exit 0
fi
if [ -n "$out_for_3" ]; then
  cp "${toShellPath(goodSpaPath)}" "$out_for_3"
  exit 0
fi
exit 1
`,
    );

    let modalOpened = false;
    const osd: string[] = [];

    await triggerSubsyncFromConfig(
      makeDeps({
        getMpvClient: () => ({
          connected: true,
          currentAudioStreamIndex: 1,
          send: () => {},
          requestProperty: async (name: string) => {
            if (name === 'path') return 'https://media.example.test/episode05.mkv';
            if (name === 'sid') return 1;
            if (name === 'secondary-sid') return 2;
            if (name === 'duration') return 1420;
            if (name === 'track-list') {
              return [
                {
                  id: 1,
                  type: 'sub',
                  selected: true,
                  external: true,
                  lang: 'jpn',
                  'external-filename': targetPath,
                },
                {
                  id: 2,
                  type: 'sub',
                  selected: true,
                  external: false,
                  lang: 'eng',
                  title: 'English (Wrong Ep)',
                  codec: 'subrip',
                  'ff-index': 2,
                },
                {
                  id: 3,
                  type: 'sub',
                  selected: false,
                  external: false,
                  lang: 'spa',
                  title: 'Spanish (Empty In Batch)',
                  codec: 'subrip',
                  'ff-index': 3,
                },
              ];
            }
            return null;
          },
        }),
        getResolvedConfig: () => ({
          mode: 'auto',
          alassPath: '/missing/alass',
          ffsubsyncPath: '/missing/ffsubsync',
          ffmpegPath: fakeFfmpeg,
          replace: false,
        }),
        openManualPicker: () => {
          modalOpened = true;
        },
        showMpvOsd: (text) => {
          osd.push(text);
        },
      }),
    );

    assert.equal(modalOpened, false);
    const calls = fs.readFileSync(ffmpegCallsLog, 'utf8').trim().split('\n');
    assert.equal(
      calls.length,
      2,
      `expected combined pass followed by single empty-entry retry, got: ${calls.join(' | ')}`,
    );
    assert.ok(calls[0]!.includes('0:2') && calls[0]!.includes('0:3'));
    assert.ok(calls[1]!.includes('0:3') && !calls[1]!.includes('0:2'));
    assert.ok(
      osd.some((line) => line.includes('Spanish (Empty In Batch)') && line.includes('-2.2')),
      `expected sync via retried zero-event track around -2.2s, got: ${osd.join(' | ')}`,
    );
  } finally {
    fs.rmSync(tmpDir, { recursive: true, force: true });
  }
});

test('triggerSubsyncFromConfig on remote stream surfaces apply errors during individual embedded fallback', async () => {
  const tmpDir = fs.mkdtempSync(path.join(os.tmpdir(), 'subsync-remote-apply-error-'));
  try {
    const targetPath = path.join(tmpDir, 'jimaku.ja.srt');
    const embeddedSpaPath = path.join(tmpDir, 'embedded-spa.srt');
    const fakeFfmpeg = path.join(tmpDir, 'ffmpeg.sh');
    const spans = generateSyntheticSpans(7n, 1442695040888963407n, 900);

    writeSrtFromSpans(targetPath, spans, 2.0);
    writeSrtFromSpans(embeddedSpaPath, spans, 0);

    writeExecutableScript(
      fakeFfmpeg,
      `#!/bin/sh
has_bad=0
out_srt=""
prev=""
cur_map=""
for arg in "$@"; do
  if [ "$prev" = "-map" ]; then cur_map="$arg"; fi
  if [ "$cur_map" = "0:2" ]; then has_bad=1; fi
  case "$arg" in
    *.srt) out_srt="$arg" ;;
  esac
  prev="$arg"
done
if [ "$has_bad" = "1" ]; then exit 1; fi
if [ -n "$out_srt" ] && [ "$cur_map" = "0:3" ]; then
  cp "${toShellPath(embeddedSpaPath)}" "$out_srt"
  exit 0
fi
exit 1
`,
    );

    let modalOpened = false;
    const osd: string[] = [];
    const applyErrorMessage = 'simulated sub-add failure during apply';
    const mpvClient = {
      connected: true,
      currentAudioStreamIndex: 1,
      send: (payload: { command: (string | number)[] }) => {
        if (payload.command[0] === 'sub-add') {
          throw new Error(applyErrorMessage);
        }
      },
      requestProperty: async (name: string) => {
        if (name === 'path') return 'https://media.example.test/episode04.mkv';
        if (name === 'sid') return 1;
        if (name === 'secondary-sid') return 2;
        if (name === 'duration') return 1420;
        if (name === 'track-list') {
          return [
            {
              id: 1,
              type: 'sub',
              selected: true,
              external: true,
              lang: 'jpn',
              'external-filename': targetPath,
            },
            {
              id: 2,
              type: 'sub',
              selected: true,
              external: false,
              lang: 'eng',
              title: 'English (Broken)',
              codec: 'subrip',
              'ff-index': 2,
            },
            {
              id: 3,
              type: 'sub',
              selected: false,
              external: false,
              lang: 'spa',
              title: 'Spanish (Healthy)',
              codec: 'subrip',
              'ff-index': 3,
            },
          ];
        }
        return null;
      },
    };

    await triggerSubsyncFromConfig(
      makeDeps({
        getMpvClient: () => mpvClient,
        getResolvedConfig: () => ({
          mode: 'auto',
          alassPath: '/missing/alass',
          ffsubsyncPath: '/missing/ffsubsync',
          ffmpegPath: fakeFfmpeg,
          replace: false,
        }),
        openManualPicker: () => {
          modalOpened = true;
        },
        showMpvOsd: (text) => {
          osd.push(text);
        },
      }),
    );

    assert.equal(modalOpened, false);
    assert.ok(
      osd.includes(`Subsync failed: ${applyErrorMessage}`),
      `expected exact apply error in OSD, got: ${osd.join(' | ')}`,
    );
  } finally {
    fs.rmSync(tmpDir, { recursive: true, force: true });
  }
});

test('triggerSubsyncFromConfig on local MKV retries omitted and zero-event tracks from initial batch without re-extracting usable entries', async () => {
  const tmpDir = fs.mkdtempSync(path.join(os.tmpdir(), 'subsync-local-batch-retry-'));
  try {
    const videoPath = path.join(tmpDir, 'ep01.mkv');
    const targetPath = path.join(tmpDir, 'ep01.ja.srt');
    const badEngPath = path.join(tmpDir, 'fixture-bad-eng.srt');
    const goodEngPath = path.join(tmpDir, 'fixture-good-eng.srt');
    const ffmpegCallsLog = path.join(tmpDir, 'ffmpeg-calls.log');
    const fakeFfmpeg = path.join(tmpDir, 'ffmpeg.sh');
    const spans = generateSyntheticSpans(7n, 1442695040888963407n, 240);
    const unrelatedSpans = generateSyntheticSpans(99n, 314159265358979323n, 240);

    fs.writeFileSync(videoPath, 'video');
    writeSrtFromSpans(targetPath, spans, 2.3);
    writeSrtFromSpans(badEngPath, unrelatedSpans, 0);
    writeSrtFromSpans(goodEngPath, spans, 0);

    // Combined initial batch (has pipe:1) writes unrelated 0:2, empty (0-event) 0:3, omits 0:4,
    // and emits no audio bytes so audio fallback cannot mask missing track retries.
    // Individual extraction for 0:3 still fails/empty; individual extraction for 0:4 writes goodEngPath.
    writeExecutableScript(
      fakeFfmpeg,
      `#!/bin/sh
has_pipe=0
maps=""
prev=""
cur_map=""
out_for_2=""
out_for_3=""
out_for_4=""
for arg in "$@"; do
  if [ "$prev" = "-map" ]; then
    cur_map="$arg"
    maps="$maps $arg"
  fi
  if [ "$arg" = "pipe:1" ]; then has_pipe=1; fi
  case "$arg" in
    *.srt)
      if [ "$cur_map" = "0:2" ]; then out_for_2="$arg"; fi
      if [ "$cur_map" = "0:3" ]; then out_for_3="$arg"; fi
      if [ "$cur_map" = "0:4" ]; then out_for_4="$arg"; fi
      ;;
  esac
  prev="$arg"
done
echo "PIPE=$has_pipe MAPS:$maps" >> "${toShellPath(ffmpegCallsLog)}"
if [ "$has_pipe" = "1" ]; then
  if [ -n "$out_for_2" ]; then cp "${toShellPath(badEngPath)}" "$out_for_2"; fi
  if [ -n "$out_for_3" ]; then : > "$out_for_3"; fi
  exit 0
fi
if [ -n "$out_for_3" ]; then
  : > "$out_for_3"
  exit 0
fi
if [ -n "$out_for_4" ]; then
  cp "${toShellPath(goodEngPath)}" "$out_for_4"
  exit 0
fi
exit 1
`,
    );

    let modalOpened = false;
    const osd: string[] = [];

    await triggerSubsyncFromConfig(
      makeDeps({
        getMpvClient: () => ({
          connected: true,
          currentAudioStreamIndex: 1,
          send: () => {},
          requestProperty: async (name: string) => {
            if (name === 'path') return videoPath;
            if (name === 'sid') return 1;
            if (name === 'secondary-sid') return 2;
            if (name === 'duration') return 250;
            if (name === 'track-list') {
              return [
                {
                  id: 1,
                  type: 'sub',
                  selected: true,
                  external: true,
                  lang: 'jpn',
                  'external-filename': targetPath,
                },
                {
                  id: 2,
                  type: 'sub',
                  selected: true,
                  external: false,
                  lang: 'eng',
                  title: 'English (Wrong Ep)',
                  codec: 'subrip',
                  'ff-index': 2,
                },
                {
                  id: 3,
                  type: 'sub',
                  selected: false,
                  external: false,
                  lang: 'eng',
                  title: 'English (Empty In Batch)',
                  codec: 'subrip',
                  'ff-index': 3,
                },
                {
                  id: 4,
                  type: 'sub',
                  selected: false,
                  external: false,
                  lang: 'eng',
                  title: 'English (Omitted From Batch)',
                  codec: 'subrip',
                  'ff-index': 4,
                },
              ];
            }
            return null;
          },
        }),
        getResolvedConfig: () => ({
          mode: 'auto',
          alassPath: '/missing/alass',
          ffsubsyncPath: '/missing/ffsubsync',
          ffmpegPath: fakeFfmpeg,
          replace: false,
        }),
        openManualPicker: () => {
          modalOpened = true;
        },
        showMpvOsd: (text) => {
          osd.push(text);
        },
      }),
    );

    assert.equal(modalOpened, false);
    const calls = fs.readFileSync(ffmpegCallsLog, 'utf8').trim().split('\n');
    assert.equal(
      calls.length,
      3,
      `expected 1 batch pass + 2 individual retries (0:3 and 0:4, not 0:2), got: ${calls.join(' | ')}`,
    );
    assert.ok(
      calls[0]!.startsWith('PIPE=1') &&
        calls[0]!.includes('0:2') &&
        calls[0]!.includes('0:3') &&
        calls[0]!.includes('0:4'),
      `expected combined batch first, got: ${calls[0]}`,
    );
    assert.ok(
      calls[1]!.startsWith('PIPE=0') && calls[1]!.includes('0:3') && !calls[1]!.includes('0:2'),
      `expected individual retry for zero-event 0:3, got: ${calls[1]}`,
    );
    assert.ok(
      calls[2]!.startsWith('PIPE=0') && calls[2]!.includes('0:4') && !calls[2]!.includes('0:2'),
      `expected individual retry for omitted 0:4, got: ${calls[2]}`,
    );
    assert.ok(
      osd.some((line) => line.includes('English (Omitted From Batch)') && line.includes('-2.3')),
      `expected sync via retried omitted track around -2.3s, got: ${osd.join(' | ')}`,
    );
  } finally {
    fs.rmSync(tmpDir, { recursive: true, force: true });
  }
});

test('triggerSubsyncFromConfig reuses cached local embedded retries on subsequent runs without spawning ffmpeg again', async () => {
  const tmpDir = fs.mkdtempSync(path.join(os.tmpdir(), 'subsync-local-retry-cache-'));
  clearAudioSpeechCache();
  try {
    const videoPath = path.join(tmpDir, 'ep01.mkv');
    const targetPath = path.join(tmpDir, 'ep01.ja.srt');
    const badEngPath = path.join(tmpDir, 'fixture-bad-eng.srt');
    const goodEngPath = path.join(tmpDir, 'fixture-good-eng.srt');
    const pcmPath = path.join(tmpDir, 'audio.pcm');
    const ffmpegCallsLog = path.join(tmpDir, 'ffmpeg-calls.log');
    const fakeFfmpeg = path.join(tmpDir, 'ffmpeg.sh');
    const spans = generateSyntheticSpans(7n, 1442695040888963407n, 240);
    const unrelatedSpans = generateSyntheticSpans(99n, 314159265358979323n, 240);

    fs.writeFileSync(videoPath, 'video');
    writeSrtFromSpans(targetPath, spans, 2.3);
    writeSrtFromSpans(badEngPath, unrelatedSpans, 0);
    writeSrtFromSpans(goodEngPath, spans, 0);
    writeSpeechPcmFile(pcmPath, spans, 260);

    writeExecutableScript(
      fakeFfmpeg,
      `#!/bin/sh
has_pipe=0
maps=""
prev=""
cur_map=""
out_for_2=""
out_for_3=""
out_for_4=""
for arg in "$@"; do
  if [ "$prev" = "-map" ]; then
    cur_map="$arg"
    maps="$maps $arg"
  fi
  if [ "$arg" = "pipe:1" ]; then has_pipe=1; fi
  case "$arg" in
    *.srt)
      if [ "$cur_map" = "0:2" ]; then out_for_2="$arg"; fi
      if [ "$cur_map" = "0:3" ]; then out_for_3="$arg"; fi
      if [ "$cur_map" = "0:4" ]; then out_for_4="$arg"; fi
      ;;
  esac
  prev="$arg"
done
echo "PIPE=$has_pipe MAPS:$maps" >> "${toShellPath(ffmpegCallsLog)}"
if [ "$has_pipe" = "1" ]; then
  if [ -n "$out_for_2" ]; then cp "${toShellPath(badEngPath)}" "$out_for_2"; fi
  if [ -n "$out_for_3" ]; then : > "$out_for_3"; fi
  cat "${toShellPath(pcmPath)}"
  exit 0
fi
if [ -n "$out_for_3" ]; then
  cp "${toShellPath(goodEngPath)}" "$out_for_3"
  exit 0
fi
if [ -n "$out_for_4" ]; then
  cp "${toShellPath(goodEngPath)}" "$out_for_4"
  exit 0
fi
exit 1
`,
    );

    let modalOpened = false;
    const osd: string[] = [];
    const deps = makeDeps({
      getMpvClient: () => ({
        connected: true,
        currentAudioStreamIndex: 1,
        send: () => {},
        requestProperty: async (name: string) => {
          if (name === 'path') return videoPath;
          if (name === 'sid') return 1;
          if (name === 'secondary-sid') return 2;
          if (name === 'duration') return 260;
          if (name === 'track-list') {
            return [
              {
                id: 1,
                type: 'sub',
                selected: true,
                external: true,
                lang: 'jpn',
                'external-filename': targetPath,
              },
              {
                id: 2,
                type: 'sub',
                selected: true,
                external: false,
                lang: 'eng',
                title: 'English (Wrong Ep)',
                codec: 'subrip',
                'ff-index': 2,
              },
              {
                id: 3,
                type: 'sub',
                selected: false,
                external: false,
                lang: 'eng',
                title: 'English (Empty In Batch)',
                codec: 'subrip',
                'ff-index': 3,
              },
              {
                id: 4,
                type: 'sub',
                selected: false,
                external: false,
                lang: 'eng',
                title: 'English (Omitted From Batch)',
                codec: 'subrip',
                'ff-index': 4,
              },
            ];
          }
          return null;
        },
      }),
      getResolvedConfig: () => ({
        mode: 'auto',
        alassPath: '/missing/alass',
        ffsubsyncPath: '/missing/ffsubsync',
        ffmpegPath: fakeFfmpeg,
        replace: false,
      }),
      openManualPicker: () => {
        modalOpened = true;
      },
      showMpvOsd: (text) => {
        osd.push(text);
      },
    });

    await triggerSubsyncFromConfig(deps);

    assert.equal(modalOpened, false);
    const callsAfterFirst = fs.readFileSync(ffmpegCallsLog, 'utf8').trim().split('\n');
    assert.equal(
      callsAfterFirst.length,
      3,
      `expected 1 batch pass + 2 individual retries on run 1, got: ${callsAfterFirst.join(' | ')}`,
    );
    assert.ok(
      callsAfterFirst[0]!.startsWith('PIPE=1') &&
        callsAfterFirst[0]!.includes('0:2') &&
        callsAfterFirst[0]!.includes('0:3') &&
        callsAfterFirst[0]!.includes('0:4'),
      `expected first call to map all 3 embedded tracks, got: ${callsAfterFirst[0]}`,
    );
    assert.ok(
      callsAfterFirst[1]!.startsWith('PIPE=0') &&
        callsAfterFirst[1]!.includes('0:3') &&
        !callsAfterFirst[1]!.includes('0:2') &&
        !callsAfterFirst[1]!.includes('0:4'),
      `expected second call to retry only 0:3, got: ${callsAfterFirst[1]}`,
    );
    assert.ok(
      callsAfterFirst[2]!.startsWith('PIPE=0') &&
        callsAfterFirst[2]!.includes('0:4') &&
        !callsAfterFirst[2]!.includes('0:2') &&
        !callsAfterFirst[2]!.includes('0:3'),
      `expected third call to retry only 0:4, got: ${callsAfterFirst[2]}`,
    );
    assert.ok(
      osd.some((line) => line.includes('English (Empty In Batch)') && line.includes('-2.3')),
      `expected first run to sync via retried zero-event track around -2.3s, got: ${osd.join(' | ')}`,
    );

    osd.length = 0;
    await triggerSubsyncFromConfig(deps);

    assert.equal(modalOpened, false);
    const callsAfterSecond = fs.readFileSync(ffmpegCallsLog, 'utf8').trim().split('\n');
    assert.equal(
      callsAfterSecond.length,
      3,
      `expected zero additional ffmpeg calls on run 2, got: ${callsAfterSecond.join(' | ')}`,
    );
    assert.ok(
      osd.some((line) => line.includes('English (Empty In Batch)') && line.includes('-2.3')),
      `expected second run to reuse cached retried track around -2.3s, got: ${osd.join(' | ')}`,
    );
  } finally {
    clearAudioSpeechCache();
    fs.rmSync(tmpDir, { recursive: true, force: true });
  }
});

test('openSubsyncManualPicker on local MKV retries omitted and zero-event batch tracks and reuses cached retries', async () => {
  const tmpDir = fs.mkdtempSync(path.join(os.tmpdir(), 'subsync-picker-local-batch-retry-'));
  clearAudioSpeechCache();
  try {
    const videoPath = path.join(tmpDir, 'ep01.mkv');
    const targetPath = path.join(tmpDir, 'ep01.ja.srt');
    const shiftedEngPath = path.join(tmpDir, 'fixture-shifted-eng.srt');
    const alignedEngPath = path.join(tmpDir, 'fixture-aligned-eng.srt');
    const pcmPath = path.join(tmpDir, 'audio.pcm');
    const ffmpegCallsLog = path.join(tmpDir, 'ffmpeg-calls.log');
    const fakeFfmpeg = path.join(tmpDir, 'ffmpeg.sh');
    const spans = generateSyntheticSpans(7n, 1442695040888963407n, 240);

    fs.writeFileSync(videoPath, 'video');
    writeSrtFromSpans(targetPath, spans, 2.0);
    writeSrtFromSpans(shiftedEngPath, spans, 5.0);
    writeSrtFromSpans(alignedEngPath, spans, 0);
    writeSpeechPcmFile(pcmPath, spans, 260);

    writeExecutableScript(
      fakeFfmpeg,
      `#!/bin/sh
has_pipe=0
maps=""
prev=""
cur_map=""
out_for_2=""
out_for_3=""
out_for_4=""
for arg in "$@"; do
  if [ "$prev" = "-map" ]; then
    cur_map="$arg"
    maps="$maps $arg"
  fi
  if [ "$arg" = "pipe:1" ]; then has_pipe=1; fi
  case "$arg" in
    *.srt)
      if [ "$cur_map" = "0:2" ]; then out_for_2="$arg"; fi
      if [ "$cur_map" = "0:3" ]; then out_for_3="$arg"; fi
      if [ "$cur_map" = "0:4" ]; then out_for_4="$arg"; fi
      ;;
  esac
  prev="$arg"
done
echo "PIPE=$has_pipe MAPS:$maps" >> "${toShellPath(ffmpegCallsLog)}"
if [ "$has_pipe" = "1" ]; then
  if [ -n "$out_for_2" ]; then cp "${toShellPath(shiftedEngPath)}" "$out_for_2"; fi
  if [ -n "$out_for_3" ]; then : > "$out_for_3"; fi
  cat "${toShellPath(pcmPath)}"
  exit 0
fi
if [ -n "$out_for_3" ]; then
  cp "${toShellPath(alignedEngPath)}" "$out_for_3"
  exit 0
fi
if [ -n "$out_for_4" ]; then
  cp "${toShellPath(alignedEngPath)}" "$out_for_4"
  exit 0
fi
exit 1
`,
    );

    const payloads: SubsyncManualPayload[] = [];
    const deps = makeDeps({
      getMpvClient: () => ({
        connected: true,
        currentAudioStreamIndex: 1,
        send: () => {},
        requestProperty: async (name: string) => {
          if (name === 'path') return videoPath;
          if (name === 'sid') return 1;
          if (name === 'secondary-sid') return 2;
          if (name === 'duration') return 260;
          if (name === 'track-list') {
            return [
              {
                id: 1,
                type: 'sub',
                selected: true,
                external: true,
                lang: 'jpn',
                'external-filename': targetPath,
              },
              {
                id: 2,
                type: 'sub',
                selected: true,
                external: false,
                lang: 'eng',
                title: 'English (Shifted)',
                codec: 'subrip',
                'ff-index': 2,
              },
              {
                id: 3,
                type: 'sub',
                selected: false,
                external: false,
                lang: 'eng',
                title: 'English (Empty In Batch)',
                codec: 'subrip',
                'ff-index': 3,
              },
              {
                id: 4,
                type: 'sub',
                selected: false,
                external: false,
                lang: 'eng',
                title: 'English (Omitted From Batch)',
                codec: 'subrip',
                'ff-index': 4,
              },
            ];
          }
          return null;
        },
      }),
      getResolvedConfig: () => ({
        mode: 'auto',
        alassPath: '/missing/alass',
        ffsubsyncPath: '/missing/ffsubsync',
        ffmpegPath: fakeFfmpeg,
        replace: false,
      }),
      openManualPicker: (payload) => {
        payloads.push(payload);
      },
    });

    const openedFirst = await openSubsyncManualPicker(deps);
    assert.equal(openedFirst, true);
    assert.equal(payloads.length, 1);

    const callsAfterFirst = fs.readFileSync(ffmpegCallsLog, 'utf8').trim().split('\n');
    assert.equal(
      callsAfterFirst.length,
      3,
      `expected 1 batch pass + 2 individual retries (0:3 and 0:4, not 0:2), got: ${callsAfterFirst.join(' | ')}`,
    );
    assert.ok(
      callsAfterFirst[0]!.startsWith('PIPE=1') &&
        callsAfterFirst[0]!.includes('0:2') &&
        callsAfterFirst[0]!.includes('0:3') &&
        callsAfterFirst[0]!.includes('0:4'),
    );
    assert.ok(
      callsAfterFirst[1]!.startsWith('PIPE=0') &&
        callsAfterFirst[1]!.includes('0:3') &&
        !callsAfterFirst[1]!.includes('0:2') &&
        !callsAfterFirst[1]!.includes('0:4'),
    );
    assert.ok(
      callsAfterFirst[2]!.startsWith('PIPE=0') &&
        callsAfterFirst[2]!.includes('0:4') &&
        !callsAfterFirst[2]!.includes('0:2') &&
        !callsAfterFirst[2]!.includes('0:3'),
    );

    const firstCandidates = payloads[0]!.referenceCandidates ?? [];
    const track2 = firstCandidates.find((c) => c.key === 'track:2');
    const track3 = firstCandidates.find((c) => c.key === 'track:3');
    const track4 = firstCandidates.find((c) => c.key === 'track:4');
    assert.equal(track2?.audioStatus, 'misaligned');
    assert.equal(track3?.audioStatus, 'aligned');
    assert.equal(track4?.audioStatus, 'aligned');
    assert.ok(
      track3?.recommended === true || track4?.recommended === true,
      'expected a retried aligned embedded track to be recommended in picker',
    );

    const openedSecond = await openSubsyncManualPicker(deps);
    assert.equal(openedSecond, true);
    assert.equal(payloads.length, 2);

    const callsAfterSecond = fs.readFileSync(ffmpegCallsLog, 'utf8').trim().split('\n');
    assert.equal(
      callsAfterSecond.length,
      3,
      `expected second picker open to reuse cached retries without spawning ffmpeg, got: ${callsAfterSecond.join(' | ')}`,
    );
    const secondCandidates = payloads[1]!.referenceCandidates ?? [];
    assert.equal(secondCandidates.find((c) => c.key === 'track:3')?.audioStatus, 'aligned');
    assert.equal(secondCandidates.find((c) => c.key === 'track:4')?.audioStatus, 'aligned');
  } finally {
    clearAudioSpeechCache();
    fs.rmSync(tmpDir, { recursive: true, force: true });
  }
});

test('openSubsyncManualPicker does not cache embedded retry cues under a replaced MKV signature', async () => {
  const tmpDir = fs.mkdtempSync(path.join(os.tmpdir(), 'subsync-remux-cache-guard-'));
  clearAudioSpeechCache();
  try {
    const videoPath = path.join(tmpDir, 'ep01.mkv');
    const targetPath = path.join(tmpDir, 'ep01.ja.srt');
    const staleEngPath = path.join(tmpDir, 'fixture-stale-eng.srt');
    const replacementEngPath = path.join(tmpDir, 'fixture-replacement-eng.srt');
    const pcmPath = path.join(tmpDir, 'audio.pcm');
    const flagPath = path.join(tmpDir, 'replaced.flag');
    const fakeFfmpeg = path.join(tmpDir, 'ffmpeg.sh');
    const spans = generateSyntheticSpans(7n, 1442695040888963407n, 240);

    fs.writeFileSync(videoPath, 'video-v1');
    writeSrtFromSpans(targetPath, spans, 2.0);
    writeSrtFromSpans(staleEngPath, spans, 5.0);
    writeSrtFromSpans(replacementEngPath, spans, 0);
    writeSpeechPcmFile(pcmPath, spans, 260);

    // Run 1: batch emits empty 0:3; individual retry for 0:3 writes stale (shifted) cues AND
    // replaces videoPath on disk mid-extraction. Run 2 (on the replaced file): batch emits
    // replacement aligned cues for 0:3 (which must NOT be masked by a stale cache entry).
    writeExecutableScript(
      fakeFfmpeg,
      `#!/bin/sh
has_pipe=0
prev=""
cur_map=""
out_for_3=""
for arg in "$@"; do
  if [ "$prev" = "-map" ]; then cur_map="$arg"; fi
  if [ "$arg" = "pipe:1" ]; then has_pipe=1; fi
  case "$arg" in
    *.srt)
      if [ "$cur_map" = "0:3" ]; then out_for_3="$arg"; fi
      ;;
  esac
  prev="$arg"
done
if [ "$has_pipe" = "1" ]; then
  if [ -f "${toShellPath(flagPath)}" ]; then
    if [ -n "$out_for_3" ]; then cp "${toShellPath(replacementEngPath)}" "$out_for_3"; fi
  else
    if [ -n "$out_for_3" ]; then : > "$out_for_3"; fi
  fi
  cat "${toShellPath(pcmPath)}"
  exit 0
fi
if [ -n "$out_for_3" ]; then
  if [ ! -f "${toShellPath(flagPath)}" ]; then
    printf "video-v2-remuxed-replacement" > "${toShellPath(videoPath)}"
    : > "${toShellPath(flagPath)}"
    cp "${toShellPath(staleEngPath)}" "$out_for_3"
    exit 0
  fi
  cp "${toShellPath(replacementEngPath)}" "$out_for_3"
  exit 0
fi
exit 1
`,
    );

    const payloads: SubsyncManualPayload[] = [];
    const deps = makeDeps({
      getMpvClient: () => ({
        connected: true,
        currentAudioStreamIndex: 1,
        send: () => {},
        requestProperty: async (name: string) => {
          if (name === 'path') return videoPath;
          if (name === 'sid') return 1;
          if (name === 'secondary-sid') return null;
          if (name === 'duration') return 260;
          if (name === 'track-list') {
            return [
              {
                id: 1,
                type: 'sub',
                selected: true,
                external: true,
                lang: 'jpn',
                'external-filename': targetPath,
              },
              {
                id: 3,
                type: 'sub',
                selected: false,
                external: false,
                lang: 'eng',
                title: 'English',
                codec: 'subrip',
                'ff-index': 3,
              },
            ];
          }
          return null;
        },
      }),
      getResolvedConfig: () => ({
        mode: 'auto',
        alassPath: '/missing/alass',
        ffsubsyncPath: '/missing/ffsubsync',
        ffmpegPath: fakeFfmpeg,
        replace: false,
      }),
      openManualPicker: (payload) => {
        payloads.push(payload);
      },
    });

    const openedFirst = await openSubsyncManualPicker(deps);
    assert.equal(openedFirst, false);
    assert.equal(
      payloads.length,
      0,
      'stale candidates from superseded media version must not be published',
    );
    assert.equal(fs.existsSync(flagPath), true);
    assert.equal(
      getCachedEmbeddedSubtitles(videoPath),
      null,
      'stale retry cues must not be cached under the replacement file signature',
    );

    const openedSecond = await openSubsyncManualPicker(deps);
    assert.equal(openedSecond, true);
    assert.equal(payloads.length, 1);
    const track3AfterReplacement = (payloads[0]!.referenceCandidates ?? []).find(
      (c) => c.key === 'track:3',
    );
    assert.equal(track3AfterReplacement?.audioStatus, 'aligned');
  } finally {
    clearAudioSpeechCache();
    fs.rmSync(tmpDir, { recursive: true, force: true });
  }
});

test('prepareRipCandidatesAndAudio preserves cached embedded tracks when a broken track fails the combined pass', async () => {
  const tmpDir = fs.mkdtempSync(path.join(os.tmpdir(), 'subsync-combined-fail-cache-'));
  clearAudioSpeechCache();
  try {
    const videoPath = path.join(tmpDir, 'ep01.mkv');
    const targetPath = path.join(tmpDir, 'ep01.ja.srt');
    const alignedEngPath = path.join(tmpDir, 'fixture-aligned-eng.srt');
    const pcmPath = path.join(tmpDir, 'audio.pcm');
    const ffmpegCallsLog = path.join(tmpDir, 'ffmpeg-calls.log');
    const fakeFfmpeg = path.join(tmpDir, 'ffmpeg.sh');
    const spans = generateSyntheticSpans(7n, 1442695040888963407n, 240);

    fs.writeFileSync(videoPath, 'video');
    writeSrtFromSpans(targetPath, spans, 2.0);
    writeSrtFromSpans(alignedEngPath, spans, 0);
    writeSpeechPcmFile(pcmPath, spans, 260);

    // 0:2 always fails (breaking the combined pass and individual retry);
    // 0:3 succeeds individually; audio-only pipe succeeds.
    writeExecutableScript(
      fakeFfmpeg,
      `#!/bin/sh
has_pipe=0
has_broken=0
maps=""
prev=""
cur_map=""
out_for_3=""
for arg in "$@"; do
  if [ "$prev" = "-map" ]; then
    cur_map="$arg"
    maps="$maps $arg"
    if [ "$arg" = "0:2" ]; then has_broken=1; fi
  fi
  if [ "$arg" = "pipe:1" ]; then has_pipe=1; fi
  case "$arg" in
    *.srt)
      if [ "$cur_map" = "0:3" ]; then out_for_3="$arg"; fi
      ;;
  esac
  prev="$arg"
done
echo "PIPE=$has_pipe MAPS:$maps" >> "${toShellPath(ffmpegCallsLog)}"
if [ "$has_broken" = "1" ]; then
  exit 1
fi
if [ "$has_pipe" = "1" ]; then
  cat "${toShellPath(pcmPath)}"
  exit 0
fi
if [ -n "$out_for_3" ]; then
  cp "${toShellPath(alignedEngPath)}" "$out_for_3"
  exit 0
fi
exit 1
`,
    );

    const payloads: SubsyncManualPayload[] = [];
    const deps = makeDeps({
      getMpvClient: () => ({
        connected: true,
        currentAudioStreamIndex: 1,
        send: () => {},
        requestProperty: async (name: string) => {
          if (name === 'path') return videoPath;
          if (name === 'sid') return 1;
          if (name === 'secondary-sid') return 2;
          if (name === 'duration') return 260;
          if (name === 'track-list') {
            return [
              {
                id: 1,
                type: 'sub',
                selected: true,
                external: true,
                lang: 'jpn',
                'external-filename': targetPath,
              },
              {
                id: 2,
                type: 'sub',
                selected: true,
                external: false,
                lang: 'eng',
                title: 'English (Broken)',
                codec: 'subrip',
                'ff-index': 2,
              },
              {
                id: 3,
                type: 'sub',
                selected: false,
                external: false,
                lang: 'eng',
                title: 'English (Healthy)',
                codec: 'subrip',
                'ff-index': 3,
              },
            ];
          }
          return null;
        },
      }),
      getResolvedConfig: () => ({
        mode: 'auto',
        alassPath: '/missing/alass',
        ffsubsyncPath: '/missing/ffsubsync',
        ffmpegPath: fakeFfmpeg,
        replace: false,
      }),
      openManualPicker: (payload) => {
        payloads.push(payload);
      },
    });

    await openSubsyncManualPicker(deps);
    const callsAfterFirst = fs.readFileSync(ffmpegCallsLog, 'utf8').trim().split('\n');
    // Run 1: failed combined pass (0:2 + 0:3 + audio), fallback audio-only, individual 0:2 (fails), individual 0:3 (succeeds & caches).
    assert.equal(
      callsAfterFirst.length,
      4,
      `expected 4 calls on run 1, got: ${callsAfterFirst.join(' | ')}`,
    );
    assert.equal(
      (payloads[0]!.referenceCandidates ?? []).find((c) => c.key === 'track:3')?.audioStatus,
      'aligned',
    );

    await openSubsyncManualPicker(deps);
    const callsAfterSecond = fs.readFileSync(ffmpegCallsLog, 'utf8').trim().split('\n');
    const secondRunCalls = callsAfterSecond.slice(callsAfterFirst.length);
    // Run 2: batch retries missing 0:2 (fails), audio hits cache, discovery retries 0:2 individually,
    // and 0:3 reuses cached entry without spawning ffmpeg for 0:3 again.
    assert.equal(
      secondRunCalls.length,
      2,
      `expected 2 calls on run 2 (failed combined pass + individual retry for 0:2), got: ${secondRunCalls.join(' | ')}`,
    );
    assert.ok(
      secondRunCalls.every(
        (line) => line.startsWith('PIPE=0') && line.includes('0:2') && !line.includes('0:3'),
      ),
      `expected both run 2 calls to map only 0:2 without 0:3, got: ${secondRunCalls.join(' | ')}`,
    );
    assert.equal(
      (payloads[1]!.referenceCandidates ?? []).find((c) => c.key === 'track:3')?.audioStatus,
      'aligned',
    );
  } finally {
    clearAudioSpeechCache();
    fs.rmSync(tmpDir, { recursive: true, force: true });
  }
});
