import test from 'node:test';
import assert from 'node:assert/strict';
import fs from 'node:fs';
import os from 'node:os';
import path from 'node:path';
import { appendClipboardVideoToQueueRuntime } from './clipboard-queue';

test('appendClipboardVideoToQueueRuntime returns disconnected when mpv unavailable', async () => {
  const result = await appendClipboardVideoToQueueRuntime({
    getMpvClient: () => null,
    readClipboardText: async () => '',
    showMpvOsd: () => {},
    sendMpvCommand: () => {},
  });
  assert.deepEqual(result, { ok: false, message: 'MPV is not connected.' });
});

test('appendClipboardVideoToQueueRuntime rejects unsupported clipboard path', async () => {
  const osdMessages: string[] = [];
  const result = await appendClipboardVideoToQueueRuntime({
    getMpvClient: () => ({ connected: true }),
    readClipboardText: async () => 'not a media path',
    showMpvOsd: (text) => osdMessages.push(text),
    sendMpvCommand: () => {},
  });
  assert.equal(result.ok, false);
  assert.equal(osdMessages[0], 'Clipboard does not contain a supported video path.');
});

test('appendClipboardVideoToQueueRuntime queues readable media file', async () => {
  const tempDir = fs.mkdtempSync(path.join(os.tmpdir(), 'clipboard-queue-'));
  const tempPath = path.join(tempDir, 'clipboard-queue-test-video.mkv');
  fs.writeFileSync(tempPath, 'stub');

  const commands: Array<(string | number)[]> = [];
  const osdMessages: string[] = [];
  const result = await appendClipboardVideoToQueueRuntime({
    getMpvClient: () => ({ connected: true }),
    readClipboardText: async () => tempPath,
    showMpvOsd: (text) => osdMessages.push(text),
    sendMpvCommand: (command) => commands.push(command),
  });

  assert.equal(result.ok, true);
  assert.deepEqual(commands[0], ['loadfile', tempPath, 'append']);
  assert.equal(osdMessages[0], `Queued from clipboard: ${path.basename(tempPath)}`);

  fs.rmSync(tempDir, { recursive: true, force: true });
});
