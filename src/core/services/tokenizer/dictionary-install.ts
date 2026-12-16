import { mkdtemp, open, rm } from 'node:fs/promises';
import { tmpdir } from 'node:os';
import path from 'node:path';
import { setTimeout as delay } from 'node:timers/promises';
import { HACHIDORI_LINKED_IMPORT_CAPABILITY } from '../../../shared/hachidori-sharing';
import type { DictionaryBackend } from '../../../types/config';
import { type DictionarySource, type ParserDeps, type ParserLogger } from './dictionary-library';
import {
  clearYomitanParserCachesForWindow,
  invokeYomitanSettingsAutomation,
  serveDictionaryZipOnce,
  upsertYomitanDictionarySettings,
} from './yomitan-parser-runtime';

export type DictionaryOperation =
  | { kind: 'install'; source: DictionarySource }
  | { kind: 'import'; path: string }
  | { kind: 'enable'; title: string };

export type DictionaryDestination = { address: string; name: string } | null;

type HachidoriRequest =
  | { type: 'setup'; sourceIds: string[] }
  | { type: 'upload'; url: string }
  | { type: 'enable'; title: string };

// Check where Hachidori will route the request again inside the extension, after
// waits such as reading a ZIP. The generated character dictionary path replaces
// an existing archive intentionally and must never be used for setup imports.
function hachidoriRequest(request: HachidoriRequest, destination: DictionaryDestination) {
  return `(async () => {
    const request = ${JSON.stringify(request)};
    const destination = ${JSON.stringify(destination)};
    const send = async (target, type, fields = {}) => {
      const reply = await chrome.runtime.sendMessage({target, type, requestId: crypto.randomUUID(), ...fields});
      if (!reply?.ok) throw new Error(reply?.error || 'Hachidori did not respond.');
      return reply;
    };
    const checkDestination = async () => {
      const {sharing} = await send('hachidori-sharing', 'hd_sharing_status');
      const client = sharing?.client;
      const valid = destination === null ? client?.linked === false :
        client?.linked && client.connected && client.address === destination.address &&
        client.host?.name === destination.name &&
        client.host.capabilities?.includes(${JSON.stringify(HACHIDORI_LINKED_IMPORT_CAPABILITY)});
      if (!valid) throw new Error('Dictionary destination changed or disconnected. Refresh status.');
    };
    if (request.type === 'setup') {
      await checkDestination();
      return send('hachidori-setup', 'hd_setup_install', {sourceIds: request.sourceIds});
    }
    if (request.type === 'enable') {
      const {state} = await send('hoshidicts-worker', 'hd_state_read');
      const dictionaries = state.dictionaries.map(item => item.title === request.title ? {...item, enabled: true} : item);
      await checkDestination();
      await send('hoshidicts-offscreen', 'hd_apply_state', {baseRevision: state.revision, dictionaries});
      return;
    }
    const {uploadDictionary} = await import('./linked-import.js');
    const response = await fetch(request.url);
    if (!response.ok) throw new Error('Could not read the selected ZIP.');
    const reply = await uploadDictionary({
      blob: await response.blob(), fileName: 'dictionary.zip', replace: false,
      send: async (type, fields) => {
        if (type === 'hd_import_begin' || type === 'hd_import_commit') await checkDestination();
        return send('hachidori-linked-import', type, fields);
      },
    });
    if (!reply?.report?.success) throw new Error(reply?.report?.error || 'Hachidori could not import this ZIP.');
  })()`;
}

interface InstallSnapshot {
  runId: string;
  finished: boolean;
  entries: { sourceId: string; phase: string; receivedBytes: number; error?: string }[];
}

async function installHachidori(
  operation: DictionaryOperation,
  destination: DictionaryDestination,
  contents: Electron.WebContents,
  progress: (message: string) => void,
) {
  const send = (request: HachidoriRequest) =>
    contents.executeJavaScript(hachidoriRequest(request, destination), true);
  if (operation.kind === 'enable') {
    await send({ type: 'enable', title: operation.title });
    return;
  }
  const upload = (url: string) => send({ type: 'upload', url });
  if (operation.kind === 'import') return serveDictionaryZipOnce(operation.path, upload);
  // JMdict isn't in Hachidori's native catalogue. Use its non-replacing ZIP importer.
  if (operation.source.id === 'jmdict')
    return downloadDictionary(operation.source, progress, upload);
  const { id } = operation.source;
  const read = (sourceIds: string[]): Promise<InstallSnapshot> =>
    send({ type: 'setup', sourceIds });
  let status = await read([id]);
  const runId = status.runId;
  const deadline = Date.now() + 15 * 60_000;
  for (;;) {
    const entry = status.entries.find((item) => item.sourceId === id);
    if (!entry || status.runId !== runId)
      throw new Error('Another installation is running. Refresh and retry when it finishes.');
    if (entry.phase === 'failed') throw new Error(entry.error || 'Installation failed.');
    if (status.finished) return;
    if (Date.now() > deadline)
      throw new Error('Still waiting for Hachidori. Check its settings before retrying.');
    const size = entry.receivedBytes
      ? ' · ' + (entry.receivedBytes / 1048576).toFixed(1) + ' MB'
      : '';
    progress(entry.phase + size);
    await delay(600);
    status = await read([]);
  }
}

// Download separately so a stalled publisher cannot leave Yomitan's URL importer
// waiting indefinitely, and the UI can distinguish a download from an import.
async function downloadDictionary(
  source: DictionarySource,
  progress: (message: string) => void,
  importUrl: (url: string) => Promise<void>,
) {
  if (!source.url) throw new Error('No dictionary download is available.');
  progress('Downloading…');
  const response = await fetch(source.url, {
    credentials: 'omit',
    signal: AbortSignal.timeout(300_000),
  });
  if (!response.ok || !response.body)
    throw new Error('Download failed (HTTP ' + response.status + ').');
  const dir = await mkdtemp(path.join(tmpdir(), 'subminer-dictionary-'));
  try {
    const archive = path.join(dir, 'dictionary.zip');
    const file = await open(archive, 'wx');
    const reader = response.body.getReader();
    let bytes = 0;
    let displayed = 0;
    try {
      for (;;) {
        const { done, value } = await reader.read();
        if (done) break;
        await file.writeFile(value);
        bytes += value.byteLength;
        const mb = Math.floor(bytes / 1048576);
        if (mb > displayed) {
          progress('Downloading · ' + mb + ' MB');
          displayed = mb;
        }
      }
    } finally {
      await reader.cancel().catch(() => {});
      await file.close();
    }
    progress('Importing…');
    await serveDictionaryZipOnce(archive, importUrl);
  } finally {
    await rm(dir, { recursive: true, force: true });
  }
}

export async function applyDictionaryOperation(
  backend: DictionaryBackend,
  operation: DictionaryOperation,
  destination: DictionaryDestination,
  deps: ParserDeps,
  logger: ParserLogger,
  progress: (message: string) => void,
) {
  const window = deps.getYomitanParserWindow();
  const extension = deps.getYomitanExt();
  if (
    !window ||
    window.isDestroyed() ||
    !extension ||
    (extension.name === 'Hachidori') !== (backend === 'hachidori')
  ) {
    throw new Error('Dictionary backend unavailable. Refresh status.');
  }
  try {
    if (backend === 'hachidori')
      return await installHachidori(operation, destination, window.webContents, progress);
    if (operation.kind === 'enable') {
      await upsertYomitanDictionarySettings(operation.title, 'active', deps, logger);
      return;
    }
    const importUrl = async (url: string) => {
      const result = await invokeYomitanSettingsAutomation<{ error?: string }>(
        `(async () => {
        try {
          await globalThis.__subminerYomitanSettingsAutomation.importDictionaryArchiveUrl(${JSON.stringify(url)});
          return {};
        } catch (error) { return {error: error.message}; }
      })()`,
        deps,
        logger,
      );
      if (!result || result.error)
        throw new Error(result?.error || 'Yomitan import failed. Check dictionary settings.');
    };
    if (operation.kind === 'import') await serveDictionaryZipOnce(operation.path, importUrl);
    else await downloadDictionary(operation.source, progress, importUrl);
  } finally {
    clearYomitanParserCachesForWindow(window);
  }
}
