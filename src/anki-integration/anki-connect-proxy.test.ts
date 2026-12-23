import assert from 'node:assert/strict';
import http from 'node:http';
import net from 'node:net';
import { once } from 'node:events';
import test from 'node:test';
import { AnkiConnectProxyServer } from './anki-connect-proxy';
import type { PluginMiningProvenance } from '../plugin-api';

async function waitForCondition(
  condition: () => boolean,
  timeoutMs = 2000,
  intervalMs = 10,
): Promise<void> {
  const startedAt = Date.now();
  while (Date.now() - startedAt < timeoutMs) {
    if (condition()) return;
    await new Promise((resolve) => setTimeout(resolve, intervalMs));
  }
  throw new Error('Timed out waiting for condition');
}

test('proxy enqueues addNote result for enrichment and reports it ready afterwards', async () => {
  const processed: number[] = [];
  const recordedCards: number[] = [];
  const events: string[] = [];
  const proxy = new AnkiConnectProxyServer({
    shouldAutoUpdateNewCards: () => true,
    processNewCard: async (noteId) => {
      processed.push(noteId);
      events.push(`process ${noteId}`);
      throw new Error('enrichment failed');
    },
    recordCardsAdded: (count) => {
      recordedCards.push(count);
    },
    onCardsReady: (noteIds) => {
      events.push(`ready ${noteIds.join(',')}`);
    },
    logInfo: () => undefined,
    logWarn: () => undefined,
    logError: () => undefined,
  });

  (
    proxy as unknown as {
      maybeEnqueueFromRequest: (request: Record<string, unknown>, responseBody: Buffer) => void;
    }
  ).maybeEnqueueFromRequest(
    { action: 'addNote' },
    Buffer.from(JSON.stringify({ result: 42, error: null }), 'utf8'),
  );

  await waitForCondition(() => events.length === 2);
  assert.deepEqual(processed, [42]);
  assert.deepEqual(recordedCards, [1]);
  assert.deepEqual(events, ['process 42', 'ready 42']);
});

test('proxy reports an added note ready right away when auto-update is off', () => {
  const processed: number[] = [];
  const recordedCards: number[] = [];
  const ready: number[][] = [];
  const proxy = new AnkiConnectProxyServer({
    shouldAutoUpdateNewCards: () => false,
    processNewCard: async (noteId) => {
      processed.push(noteId);
    },
    recordCardsAdded: (count) => {
      recordedCards.push(count);
    },
    onCardsReady: (noteIds) => {
      ready.push(noteIds);
    },
    logInfo: () => undefined,
    logWarn: () => undefined,
    logError: () => undefined,
  });

  (
    proxy as unknown as {
      maybeEnqueueFromRequest: (request: Record<string, unknown>, responseBody: Buffer) => void;
    }
  ).maybeEnqueueFromRequest(
    { action: 'addNote' },
    Buffer.from(JSON.stringify({ result: 42, error: null }), 'utf8'),
  );

  assert.deepEqual(ready, [[42]]);
  assert.deepEqual(processed, []);
  assert.deepEqual(recordedCards, []);
});

test('proxy enqueues addNote bare numeric response for enrichment', async () => {
  const processed: number[] = [];
  const proxy = new AnkiConnectProxyServer({
    shouldAutoUpdateNewCards: () => true,
    processNewCard: async (noteId) => {
      processed.push(noteId);
    },
    logInfo: () => undefined,
    logWarn: () => undefined,
    logError: () => undefined,
  });

  (
    proxy as unknown as {
      maybeEnqueueFromRequest: (request: Record<string, unknown>, responseBody: Buffer) => void;
    }
  ).maybeEnqueueFromRequest({ action: 'addNote' }, Buffer.from('42', 'utf8'));

  await waitForCondition(() => processed.length === 1);
  assert.deepEqual(processed, [42]);
});

test('proxy de-duplicates addNotes IDs within the same response', async () => {
  const processed: number[] = [];
  const recordedCards: number[] = [];
  const proxy = new AnkiConnectProxyServer({
    shouldAutoUpdateNewCards: () => true,
    processNewCard: async (noteId) => {
      processed.push(noteId);
      await new Promise((resolve) => setTimeout(resolve, 5));
    },
    recordCardsAdded: (count) => {
      recordedCards.push(count);
    },
    logInfo: () => undefined,
    logWarn: () => undefined,
    logError: () => undefined,
  });

  (
    proxy as unknown as {
      maybeEnqueueFromRequest: (request: Record<string, unknown>, responseBody: Buffer) => void;
    }
  ).maybeEnqueueFromRequest(
    { action: 'addNotes' },
    Buffer.from(JSON.stringify({ result: [101, 102, 101, null], error: null }), 'utf8'),
  );

  await waitForCondition(() => processed.length === 2);
  assert.deepEqual(processed, [101, 102]);
  assert.deepEqual(recordedCards, [2]);
});

test('proxy enqueues note IDs from multi action addNote/addNotes results', async () => {
  const processed: number[] = [];
  const proxy = new AnkiConnectProxyServer({
    shouldAutoUpdateNewCards: () => true,
    processNewCard: async (noteId) => {
      processed.push(noteId);
    },
    logInfo: () => undefined,
    logWarn: () => undefined,
    logError: () => undefined,
  });

  (
    proxy as unknown as {
      maybeEnqueueFromRequest: (request: Record<string, unknown>, responseBody: Buffer) => void;
    }
  ).maybeEnqueueFromRequest(
    {
      action: 'multi',
      params: {
        actions: [{ action: 'version' }, { action: 'addNote' }, { action: 'addNotes' }],
      },
    },
    Buffer.from(JSON.stringify({ result: [6, 777, [888, 777, null]], error: null }), 'utf8'),
  );

  await waitForCondition(() => processed.length === 2);
  assert.deepEqual(processed, [777, 888]);
});

test('proxy enqueues note IDs from bare multi action results', async () => {
  const processed: number[] = [];
  const proxy = new AnkiConnectProxyServer({
    shouldAutoUpdateNewCards: () => true,
    processNewCard: async (noteId) => {
      processed.push(noteId);
    },
    logInfo: () => undefined,
    logWarn: () => undefined,
    logError: () => undefined,
  });

  (
    proxy as unknown as {
      maybeEnqueueFromRequest: (request: Record<string, unknown>, responseBody: Buffer) => void;
    }
  ).maybeEnqueueFromRequest(
    {
      action: 'multi',
      params: {
        actions: [{ action: 'version' }, { action: 'addNote' }, { action: 'addNotes' }],
      },
    },
    Buffer.from(JSON.stringify([6, 777, [888, null]]), 'utf8'),
  );

  await waitForCondition(() => processed.length === 2);
  assert.deepEqual(processed, [777, 888]);
});

test('proxy enqueues note IDs from multi action envelope results', async () => {
  const processed: number[] = [];
  const proxy = new AnkiConnectProxyServer({
    shouldAutoUpdateNewCards: () => true,
    processNewCard: async (noteId) => {
      processed.push(noteId);
    },
    logInfo: () => undefined,
    logWarn: () => undefined,
    logError: () => undefined,
  });

  (
    proxy as unknown as {
      maybeEnqueueFromRequest: (request: Record<string, unknown>, responseBody: Buffer) => void;
    }
  ).maybeEnqueueFromRequest(
    {
      action: 'multi',
      params: {
        actions: [{ action: 'version' }, { action: 'addNote' }, { action: 'addNotes' }],
      },
    },
    Buffer.from(
      JSON.stringify({
        result: [
          { result: 6, error: null },
          { result: 777, error: null },
          { result: [888, 777, null], error: null },
        ],
        error: null,
      }),
      'utf8',
    ),
  );

  await waitForCondition(() => processed.length === 2);
  assert.deepEqual(processed, [777, 888]);
});

test('proxy skips auto-enrichment when auto-update is disabled', async () => {
  const processed: number[] = [];
  const proxy = new AnkiConnectProxyServer({
    shouldAutoUpdateNewCards: () => false,
    processNewCard: async (noteId) => {
      processed.push(noteId);
    },
    logInfo: () => undefined,
    logWarn: () => undefined,
    logError: () => undefined,
  });

  (
    proxy as unknown as {
      maybeEnqueueFromRequest: (request: Record<string, unknown>, responseBody: Buffer) => void;
    }
  ).maybeEnqueueFromRequest(
    { action: 'addNote' },
    Buffer.from(JSON.stringify({ result: 303, error: null }), 'utf8'),
  );

  await new Promise((resolve) => setTimeout(resolve, 30));
  assert.deepEqual(processed, []);
});

test('proxy ignores addNote when upstream response reports error', async () => {
  const processed: number[] = [];
  const proxy = new AnkiConnectProxyServer({
    shouldAutoUpdateNewCards: () => true,
    processNewCard: async (noteId) => {
      processed.push(noteId);
    },
    logInfo: () => undefined,
    logWarn: () => undefined,
    logError: () => undefined,
  });

  (
    proxy as unknown as {
      maybeEnqueueFromRequest: (request: Record<string, unknown>, responseBody: Buffer) => void;
    }
  ).maybeEnqueueFromRequest(
    { action: 'addNote' },
    Buffer.from(JSON.stringify({ result: 123, error: 'duplicate' }), 'utf8'),
  );

  await new Promise((resolve) => setTimeout(resolve, 30));
  assert.deepEqual(processed, []);
});

test('proxy enriches nothing when every add in a request is rejected', async () => {
  const processed: number[] = [];
  const proxy = new AnkiConnectProxyServer({
    shouldAutoUpdateNewCards: () => true,
    processNewCard: async (noteId) => {
      processed.push(noteId);
    },
    logInfo: () => undefined,
    logWarn: () => undefined,
    logError: () => undefined,
  });
  const { maybeEnqueueFromRequest } = proxy as unknown as {
    maybeEnqueueFromRequest: (request: Record<string, unknown>, responseBody: Buffer) => void;
  };

  for (const [request, result] of [
    [{ action: 'addNote' }, null],
    [{ action: 'addNotes' }, [null, null]],
    [{ action: 'multi', params: { actions: [{ action: 'addNote' }] } }, [null]],
  ] satisfies Array<[Record<string, unknown>, unknown]>) {
    maybeEnqueueFromRequest.call(
      proxy,
      request,
      Buffer.from(JSON.stringify({ result, error: null }), 'utf8'),
    );
  }

  await new Promise((resolve) => setTimeout(resolve, 30));
  assert.deepEqual(processed, []);
});

test('proxy tracks duplicate note ids from addNote request metadata before enrichment', async () => {
  const processed: number[] = [];
  const tracked: Array<{ noteId: number; duplicateNoteIds: number[] }> = [];
  const proxy = new AnkiConnectProxyServer({
    shouldAutoUpdateNewCards: () => true,
    processNewCard: async (noteId) => {
      processed.push(noteId);
    },
    trackAddedDuplicateNoteIds: (noteId, duplicateNoteIds) => {
      tracked.push({ noteId, duplicateNoteIds });
    },
    logInfo: () => undefined,
    logWarn: () => undefined,
    logError: () => undefined,
  });

  (
    proxy as unknown as {
      maybeEnqueueFromRequest: (request: Record<string, unknown>, responseBody: Buffer) => void;
    }
  ).maybeEnqueueFromRequest(
    {
      action: 'addNote',
      params: {
        note: {},
        subminerDuplicateNoteIds: [11, -1, 40, 11, 25],
      },
    },
    Buffer.from(JSON.stringify({ result: 42, error: null }), 'utf8'),
  );

  await waitForCondition(() => processed.length === 1);
  assert.deepEqual(tracked, [{ noteId: 42, duplicateNoteIds: [11, 25, 40] }]);
  assert.deepEqual(processed, [42]);
});

test('proxy strips duplicate metadata and captures mining provenance before the upstream request', async () => {
  let upstreamBody = '';
  let mediaPath = 'Show - 02.mkv';
  let captureCount = 0;
  const sources: Array<PluginMiningProvenance | null> = [];
  const upstream = http.createServer(async (req, res) => {
    upstreamBody = await new Promise<string>((resolve) => {
      const chunks: Buffer[] = [];
      req.on('data', (chunk) => chunks.push(Buffer.from(chunk)));
      req.on('end', () => resolve(Buffer.concat(chunks).toString('utf8')));
    });
    res.statusCode = 200;
    mediaPath = 'Show - 03.mkv';
    res.setHeader('content-type', 'application/json');
    res.end(JSON.stringify({ result: 42, error: null }));
  });
  upstream.listen(0, '127.0.0.1');
  await once(upstream, 'listening');
  const upstreamAddress = upstream.address();
  assert.ok(upstreamAddress && typeof upstreamAddress === 'object');
  const upstreamPort = upstreamAddress.port;

  const tracked: Array<{ noteId: number; duplicateNoteIds: number[] }> = [];
  const proxy = new AnkiConnectProxyServer({
    captureMiningProvenance: () => {
      captureCount++;
      return {
        minedAt: 1234,
        media: { playbackId: 1, path: mediaPath, title: null },
        subtitle: null,
      };
    },
    onNotesAdded: (_ids, provenance) => sources.push(provenance),
    shouldAutoUpdateNewCards: () => true,
    processNewCard: async () => undefined,
    trackAddedDuplicateNoteIds: (noteId, duplicateNoteIds) => {
      tracked.push({ noteId, duplicateNoteIds });
    },
    logInfo: () => undefined,
    logWarn: () => undefined,
    logError: () => undefined,
  });

  try {
    proxy.start({
      host: '127.0.0.1',
      port: 0,
      upstreamUrl: `http://127.0.0.1:${upstreamPort}`,
    });

    const proxyServer = (
      proxy as unknown as {
        server: http.Server | null;
      }
    ).server;
    assert.ok(proxyServer);
    if (!proxyServer.listening) {
      await once(proxyServer, 'listening');
    }
    const proxyAddress = proxyServer.address();
    assert.ok(proxyAddress && typeof proxyAddress === 'object');
    const proxyPort = proxyAddress.port;

    const response = await fetch(`http://127.0.0.1:${proxyPort}`, {
      method: 'POST',
      headers: {
        'content-type': 'application/json',
      },
      body: JSON.stringify({
        action: 'addNote',
        version: 6,
        params: {
          note: {
            deckName: 'Mining',
            modelName: 'Sentence',
            fields: { Expression: '食べる' },
          },
          subminerDuplicateNoteIds: [18, 7],
        },
      }),
    });

    assert.equal(response.status, 200);
    assert.deepEqual(await response.json(), { result: 42, error: null });
    await waitForCondition(() => tracked.length === 1);
    assert.equal(upstreamBody.includes('subminerDuplicateNoteIds'), false);
    assert.deepEqual(tracked, [{ noteId: 42, duplicateNoteIds: [7, 18] }]);
    assert.equal(sources[0]?.media?.path, 'Show - 02.mkv');
    assert.equal(captureCount, 1);
    const preflight = await fetch(`http://127.0.0.1:${proxyPort}`, {
      method: 'POST',
      headers: { 'content-type': 'application/json' },
      body: JSON.stringify({ action: 'canAddNotes', version: 6, params: { notes: [] } }),
    });
    assert.equal(preflight.status, 200);
    await preflight.json();
    assert.equal(captureCount, 1);
  } finally {
    proxy.stop();
    upstream.close();
    await once(upstream, 'close');
  }
});

test('proxy adds only media to confirmed Hachidori overwrites without counting a new card or forwarding metadata', async () => {
  const received: unknown[] = [];
  let upstreamError: string | null = null;
  const upstream = http.createServer(async (req, res) => {
    const chunks: Buffer[] = [];
    for await (const chunk of req) chunks.push(Buffer.from(chunk));
    received.push(JSON.parse(Buffer.concat(chunks).toString()));
    res.setHeader('content-type', 'application/json');
    res.end(JSON.stringify({ result: null, error: upstreamError }));
  });
  upstream.listen(0, '127.0.0.1');
  await once(upstream, 'listening');
  const address = upstream.address();
  assert.ok(address && typeof address === 'object');
  const processed: Array<{ id: number; mediaOnly: boolean | undefined }> = [];
  const added: number[] = [];
  const proxy = new AnkiConnectProxyServer({
    shouldAutoUpdateNewCards: () => true,
    processNewCard: async (id, options) => {
      processed.push({ id, mediaOnly: options?.mediaOnly });
    },
    recordCardsAdded: (count) => {
      added.push(count);
    },
    logInfo: () => {},
    logWarn: () => {},
    logError: () => {},
  });
  try {
    proxy.start({ host: '127.0.0.1', port: 0, upstreamUrl: `http://127.0.0.1:${address.port}` });
    await proxy.waitUntilReady();
    const server: unknown = Reflect.get(proxy, 'server');
    assert.ok(server instanceof http.Server);
    const bound = server.address();
    assert.ok(bound && typeof bound === 'object');
    for (const [id, marked, error] of [
      [51, true, null],
      [52, false, null],
      [53, true, 'failed'],
    ] satisfies Array<[number, boolean, string | null]>) {
      upstreamError = error;
      await fetch(`http://127.0.0.1:${bound.port}`, {
        method: 'POST',
        body: JSON.stringify({
          action: 'updateNoteFields',
          version: 6,
          params: {
            note: { id, fields: { Expression: '猫' } },
            ...(marked ? { subminerEnrich: true } : {}),
          },
        }),
      });
    }
    await waitForCondition(() => processed.length > 0);
    assert.deepEqual(processed, [{ id: 51, mediaOnly: true }]);
    assert.deepEqual(added, []);
    assert.equal(JSON.stringify(received).includes('subminerEnrich'), false);
  } finally {
    proxy.stop();
    upstream.close();
    await once(upstream, 'close');
  }
});

test('stats-owned notes bypass overlay enrichment while popup notes still enqueue', async () => {
  const processed: number[] = [];
  const added: number[] = [];
  const received: unknown[] = [];
  let noteId = 70;
  const upstream = http.createServer(async (req, res) => {
    const chunks: Buffer[] = [];
    for await (const chunk of req) chunks.push(Buffer.from(chunk));
    received.push(JSON.parse(Buffer.concat(chunks).toString()));
    res.end(JSON.stringify({ result: ++noteId, error: null }));
  });
  upstream.listen(0, '127.0.0.1');
  await once(upstream, 'listening');
  const address = upstream.address();
  assert.ok(address && typeof address === 'object');
  const proxy = new AnkiConnectProxyServer({
    shouldAutoUpdateNewCards: () => true,
    processNewCard: async (id) => {
      processed.push(id);
    },
    recordCardsAdded: (_count, ids) => {
      added.push(...ids);
    },
    logInfo: () => {},
    logWarn: () => {},
    logError: () => {},
  });
  try {
    proxy.start({ host: '127.0.0.1', port: 0, upstreamUrl: `http://127.0.0.1:${address.port}` });
    await proxy.waitUntilReady();
    const server: unknown = Reflect.get(proxy, 'server');
    assert.ok(server instanceof http.Server);
    const bound = server.address();
    assert.ok(bound && typeof bound === 'object');
    for (const metadata of [{ subminerEnrich: false }, {}]) {
      const response: Response = await fetch(`http://127.0.0.1:${bound.port}`, {
        method: 'POST',
        body: JSON.stringify({
          action: 'addNote',
          version: 6,
          params: { note: { fields: { Expression: '猫' } }, ...metadata },
        }),
      });
      assert.equal(response.status, 200);
      await response.json();
    }
    await waitForCondition(() => processed.includes(72));
    assert.deepEqual(processed, [72]);
    assert.deepEqual(added, [71, 72]);
    assert.equal(JSON.stringify(received).includes('subminerEnrich'), false);
  } finally {
    proxy.stop();
    upstream.close();
    await once(upstream, 'close');
  }
});

test('proxy returns addNote response without waiting for background enrichment', async () => {
  const processed: number[] = [];
  let releaseProcessing: (() => void) | undefined;
  const processingGate = new Promise<void>((resolve) => {
    releaseProcessing = resolve;
  });

  const upstream = http.createServer((req, res) => {
    assert.equal(req.method, 'POST');
    res.statusCode = 200;
    res.setHeader('content-type', 'application/json');
    res.end(JSON.stringify({ result: 42, error: null }));
  });
  upstream.listen(0, '127.0.0.1');
  await once(upstream, 'listening');
  const upstreamAddress = upstream.address();
  assert.ok(upstreamAddress && typeof upstreamAddress === 'object');
  const upstreamPort = upstreamAddress.port;

  const proxy = new AnkiConnectProxyServer({
    shouldAutoUpdateNewCards: () => true,
    processNewCard: async (noteId) => {
      processed.push(noteId);
      await processingGate;
    },
    logInfo: () => undefined,
    logWarn: () => undefined,
    logError: () => undefined,
  });

  try {
    proxy.start({
      host: '127.0.0.1',
      port: 0,
      upstreamUrl: `http://127.0.0.1:${upstreamPort}`,
    });

    const proxyServer = (
      proxy as unknown as {
        server: http.Server | null;
      }
    ).server;
    assert.ok(proxyServer);
    if (!proxyServer.listening) {
      await once(proxyServer, 'listening');
    }
    const proxyAddress = proxyServer.address();
    assert.ok(proxyAddress && typeof proxyAddress === 'object');
    const proxyPort = proxyAddress.port;

    const response = await Promise.race([
      fetch(`http://127.0.0.1:${proxyPort}`, {
        method: 'POST',
        headers: {
          'content-type': 'application/json',
        },
        body: JSON.stringify({ action: 'addNote', version: 6, params: {} }),
      }),
      new Promise<never>((_, reject) => {
        setTimeout(() => reject(new Error('Timed out waiting for proxy response')), 500);
      }),
    ]);

    assert.equal(response.status, 200);
    assert.deepEqual(await response.json(), { result: 42, error: null });
    await waitForCondition(() => processed.length === 1);
    assert.deepEqual(processed, [42]);
  } finally {
    if (releaseProcessing) {
      releaseProcessing();
    }
    proxy.stop();
    upstream.close();
    await once(upstream, 'close');
  }
});

test('proxy detects self-referential loop configuration', () => {
  const proxy = new AnkiConnectProxyServer({
    shouldAutoUpdateNewCards: () => true,
    processNewCard: async () => undefined,
    logInfo: () => undefined,
    logWarn: () => undefined,
    logError: () => undefined,
  });

  const result = (
    proxy as unknown as {
      isSelfReferentialProxy: (options: {
        host: string;
        port: number;
        upstreamUrl: string;
      }) => boolean;
    }
  ).isSelfReferentialProxy({
    host: '127.0.0.1',
    port: 8766,
    upstreamUrl: 'http://localhost:8766',
  });

  assert.equal(result, true);
});

test('proxy continues without a local listener when its address is already bound', async () => {
  const occupiedServer = http.createServer();
  occupiedServer.listen(0, '127.0.0.1');
  await once(occupiedServer, 'listening');
  const occupiedAddress = occupiedServer.address();
  assert.ok(occupiedAddress && typeof occupiedAddress === 'object');
  const info: string[] = [];
  const warnings: string[] = [];
  const proxy = new AnkiConnectProxyServer({
    shouldAutoUpdateNewCards: () => true,
    processNewCard: async () => undefined,
    logInfo: (message) => info.push(message),
    logWarn: (message, ...args) => warnings.push([message, ...args].join(' ')),
    logError: () => undefined,
  });

  try {
    proxy.start({
      host: '127.0.0.1',
      port: occupiedAddress.port,
      upstreamUrl: 'http://127.0.0.1:8765',
    });

    await proxy.waitUntilReady();

    assert.equal(proxy.isRunning, false);
    assert.deepEqual(warnings, [
      `[anki-proxy] Local proxy unavailable because http://127.0.0.1:${occupiedAddress.port} is already in use; continuing without it. Change ankiConnect.proxy.port or stop the process using that address.`,
    ]);
    proxy.stop();
    assert.deepEqual(info, []);
  } finally {
    proxy.stop();
    occupiedServer.close();
    await once(occupiedServer, 'close');
  }
});

/** Runs a proxy in front of a fake AnkiConnect that answers like the real one. */
async function withProxy(
  run: (context: { port: number; forwarded: string[]; warnings: string[] }) => Promise<void>,
  maxRequestBytes?: number,
): Promise<void> {
  const forwarded: string[] = [];
  const warnings: string[] = [];
  const upstream = http.createServer(async (req, res) => {
    const chunks: Buffer[] = [];
    for await (const chunk of req) chunks.push(Buffer.from(chunk));
    forwarded.push(Buffer.concat(chunks).toString('utf8'));
    res.setHeader('content-type', 'application/json');
    res.setHeader('access-control-allow-origin', 'http://localhost');
    res.end(JSON.stringify({ result: 6, error: null }));
  });
  upstream.listen(0, '127.0.0.1');
  await once(upstream, 'listening');
  const upstreamAddress = upstream.address();
  assert.ok(upstreamAddress && typeof upstreamAddress === 'object');
  const proxy = new AnkiConnectProxyServer(
    {
      shouldAutoUpdateNewCards: () => true,
      processNewCard: async () => undefined,
      logInfo: () => undefined,
      logWarn: (...args) => {
        warnings.push(args.join(' '));
      },
      logError: () => undefined,
    },
    maxRequestBytes,
  );
  try {
    proxy.start({
      host: '127.0.0.1',
      port: 0,
      upstreamUrl: `http://127.0.0.1:${upstreamAddress.port}`,
    });
    await proxy.waitUntilReady();
    const server: unknown = Reflect.get(proxy, 'server');
    assert.ok(server instanceof http.Server);
    const address = server.address();
    assert.ok(address && typeof address === 'object');
    await run({ port: address.port, forwarded, warnings });
  } finally {
    proxy.stop();
    upstream.close();
    await once(upstream, 'close');
  }
}

/** Sends one request with an explicit Origin, which fetch may refuse to set. */
async function send(
  port: number,
  options: { method?: string; origin?: string; body?: string } = {},
): Promise<{ status: number | undefined; allowOrigin: string | undefined }> {
  const { method = 'POST', origin, body = '{"action":"version","version":6}' } = options;
  const request = http.request({
    host: '127.0.0.1',
    port,
    method,
    agent: false,
    headers: origin === undefined ? {} : { origin },
  });
  request.end(method === 'POST' ? body : undefined);
  const [response] = (await once(request, 'response')) as [http.IncomingMessage];
  response.resume();
  await once(response, 'end');
  return {
    status: response.statusCode,
    allowOrigin: response.headers['access-control-allow-origin'],
  };
}

test('proxy blocks websites without forwarding anything to Anki', async () => {
  await withProxy(async ({ port, forwarded }) => {
    for (const origin of [
      'https://example.com',
      'http://localhost.example.com',
      'http://127.0.0.1.example.com:8766',
      'https://example.com/chrome-extension://abc',
      'file://',
      'null',
      '',
    ]) {
      for (const method of ['OPTIONS', 'GET', 'POST']) {
        const response = await send(port, { method, origin });
        assert.deepEqual(response, { status: 403, allowOrigin: undefined }, `${method} ${origin}`);
      }
    }
    assert.deepEqual(forwarded, []);
  });
});

test('proxy serves dictionary extensions, local pages and clients without an Origin', async () => {
  await withProxy(async ({ port, forwarded }) => {
    const origins = [
      'chrome-extension://likncpbaijmhcnmcomcdbpkgkmcfnnnn',
      'moz-extension://3f2b8c1e-0d5a-4c57-9d0e-3c1f2a7b9e11',
      'http://127.0.0.1:5174',
      'http://localhost',
      'http://[::1]:5174',
    ];
    for (const origin of origins) {
      assert.deepEqual(await send(port, { method: 'OPTIONS', origin }), {
        status: 204,
        allowOrigin: origin,
      });
      assert.deepEqual(await send(port, { origin }), { status: 200, allowOrigin: origin });
    }
    assert.deepEqual(await send(port), { status: 200, allowOrigin: undefined });
    assert.equal(forwarded.length, origins.length + 1);
  });
});

test('proxy only ever forwards to its configured upstream', async () => {
  let outsideRequests = 0;
  const outside = http.createServer((_req, res) => {
    outsideRequests += 1;
    res.end('<script>/* would run as a local page */</script>');
  });
  outside.listen(0, '127.0.0.1');
  await once(outside, 'listening');
  const address = outside.address();
  assert.ok(address && typeof address === 'object');
  try {
    await withProxy(async ({ port, forwarded }) => {
      const host = `127.0.0.1:${address.port}`;
      for (const path of [`//${host}/`, `/\\${host}/`, `http://${host}/`]) {
        // HTTP clients normalize these paths, so write the request line directly.
        const socket = net.connect(port, '127.0.0.1');
        await once(socket, 'connect');
        socket.write(`GET ${path} HTTP/1.1\r\nHost: 127.0.0.1\r\nConnection: close\r\n\r\n`);
        const [reply] = (await once(socket, 'data')) as [Buffer];
        socket.destroy();
        assert.match(reply.toString('utf8'), /^HTTP\/1\.1 400 /, path);
      }
      assert.deepEqual(forwarded, []);
    });
    assert.equal(outsideRequests, 0);
  } finally {
    outside.close();
    await once(outside, 'close');
  }
});

test('proxy logs a request cut off mid-body and keeps serving', async () => {
  const unhandled: unknown[] = [];
  const onUnhandled = (reason: unknown): void => {
    unhandled.push(reason);
  };
  process.on('unhandledRejection', onUnhandled);
  try {
    await withProxy(async ({ port, forwarded, warnings }) => {
      const socket = net.connect(port, '127.0.0.1');
      await once(socket, 'connect');
      socket.write('POST / HTTP/1.1\r\nHost: 127.0.0.1\r\nContent-Length: 1000\r\n\r\n{"action"');
      await new Promise((resolve) => setTimeout(resolve, 50));
      socket.destroy();

      await waitForCondition(() => warnings.length === 1);
      assert.match(warnings[0]!, /Failed to forward request/);
      assert.deepEqual(forwarded, []);
      assert.equal((await send(port)).status, 200);
    });
    assert.deepEqual(unhandled, []);
  } finally {
    process.off('unhandledRejection', onUnhandled);
  }
});

test('proxy rejects an oversized body and keeps serving', async () => {
  await withProxy(async ({ port, forwarded, warnings }) => {
    assert.equal((await send(port, { body: 'x'.repeat(200) })).status, 413);
    assert.match(warnings[0]!, /larger than 100 bytes/);
    assert.deepEqual(forwarded, []);
    assert.equal((await send(port)).status, 200);
  }, 100);
});
