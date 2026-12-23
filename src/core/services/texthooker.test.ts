import assert from 'node:assert/strict';
import { once } from 'node:events';
import fs from 'node:fs';
import net, { type AddressInfo } from 'node:net';
import os from 'node:os';
import path from 'node:path';
import test from 'node:test';
import {
  injectTexthookerBootstrapHtml,
  Texthooker,
  type TexthookerBootstrapSettings,
} from './texthooker';

test('injectTexthookerBootstrapHtml injects websocket bootstrap before head close', () => {
  const html = '<html><head><title>Texthooker</title></head><body></body></html>';
  const settings: TexthookerBootstrapSettings = {
    enableKnownWordColoring: true,
    enableNPlusOneColoring: true,
    enableNameMatchColoring: true,
    enableFrequencyColoring: true,
    enableJlptColoring: true,
    characterDictionaryEnabled: true,
    knownWordColor: '#a6da95',
    nPlusOneColor: '#c6a0f6',
    nameMatchColor: '#f5bde6',
    hoverTokenColor: '#f4dbd6',
    hoverTokenBackgroundColor: 'rgba(54, 58, 79, 0.84)',
    jlptColors: {
      N1: '#ed8796',
      N2: '#f5a97f',
      N3: '#f9e2af',
      N4: '#a6e3a1',
      N5: '#8aadf4',
    },
    frequencyDictionary: {
      singleColor: '#f5a97f',
      bandedColors: ['#ed8796', '#f5a97f', '#f9e2af', '#8bd5ca', '#8aadf4'],
    },
  };
  const actual = injectTexthookerBootstrapHtml(html, 'ws://127.0.0.1:6678', settings);

  assert.match(
    actual,
    /window\.localStorage\.setItem\('bannou-texthooker-websocketUrl', "ws:\/\/127\.0\.0\.1:6678"\)/,
  );
  assert.match(
    actual,
    /window\.localStorage\.setItem\('bannou-texthooker-enableKnownWordColoring', "1"\)/,
  );
  assert.match(
    actual,
    /window\.localStorage\.setItem\('bannou-texthooker-enableNPlusOneColoring', "1"\)/,
  );
  assert.match(
    actual,
    /window\.localStorage\.setItem\('bannou-texthooker-enableNameMatchColoring', "1"\)/,
  );
  assert.match(
    actual,
    /window\.localStorage\.setItem\('bannou-texthooker-enableFrequencyColoring', "1"\)/,
  );
  assert.match(
    actual,
    /window\.localStorage\.setItem\('bannou-texthooker-enableJlptColoring', "1"\)/,
  );
  assert.match(
    actual,
    /window\.localStorage\.setItem\('bannou-texthooker-characterDictionaryEnabled', "1"\)/,
  );
  assert.match(actual, /--subminer-known-word-color:\s*#a6da95;/);
  assert.match(actual, /--subminer-n-plus-one-color:\s*#c6a0f6;/);
  assert.match(actual, /--subminer-name-match-color:\s*#f5bde6;/);
  assert.match(actual, /--subminer-jlpt-n1-color:\s*#ed8796;/);
  assert.match(actual, /--subminer-frequency-band-4-color:\s*#8bd5ca;/);
  assert.match(actual, /--sm-token-hover-bg:\s*rgba\(54, 58, 79, 0\.84\);/);
  assert.ok(actual.indexOf('</script></head>') !== -1);
  assert.ok(actual.includes('bannou-texthooker-websocketUrl'));
});

test('injectTexthookerBootstrapHtml leaves html unchanged without websocketUrl', () => {
  const html = '<html><head></head><body></body></html>';

  assert.equal(injectTexthookerBootstrapHtml(html), html);
});

/** Sends the request path exactly as written; HTTP clients would normalize `../` away. */
async function rawGet(port: number, requestPath: string): Promise<string> {
  const socket = net.connect(port, '127.0.0.1');
  await once(socket, 'connect');
  socket.write(`GET ${requestPath} HTTP/1.1\r\nHost: 127.0.0.1\r\n\r\n`);
  // Bun ignores `Connection: close` here, so the response itself has to say when it is complete.
  let response = '';
  for await (const chunk of socket) {
    response += (chunk as Buffer).toString('latin1');
    if (isCompleteResponse(response)) break;
  }
  return response;
}

function isCompleteResponse(response: string): boolean {
  const headerEnd = response.indexOf('\r\n\r\n');
  if (headerEnd === -1) return false;
  const length = /^content-length: *(\d+)/im.exec(response.slice(0, headerEnd))?.[1];
  const body = response.slice(headerEnd + 4);
  return length === undefined ? body.endsWith('0\r\n\r\n') : body.length >= Number(length);
}

test('texthooker serves its own files and nothing outside its folder', async () => {
  const root = fs.mkdtempSync(path.join(os.tmpdir(), 'subminer-texthooker-'));
  const docs = path.join(root, 'docs');
  fs.mkdirSync(path.join(docs, 'assets'), { recursive: true });
  fs.mkdirSync(path.join(root, 'docs-private'));
  fs.writeFileSync(path.join(docs, 'index.html'), '<html><head></head>home</html>');
  fs.writeFileSync(path.join(docs, 'assets', 'app.js'), 'app-code');
  fs.writeFileSync(path.join(root, 'secret.txt'), 'top-secret');
  fs.writeFileSync(path.join(root, 'docs-private', 'secret.txt'), 'top-secret');

  const texthooker = new Texthooker(undefined, () => docs);
  try {
    const server = texthooker.start(0);
    assert.ok(server);
    if (!server.listening) await once(server, 'listening');
    const { port } = server.address() as AddressInfo;

    assert.match(await rawGet(port, '/?theme=dark'), /200 OK[\s\S]*home/);
    assert.match(await rawGet(port, '/assets/app.js'), /200 OK[\s\S]*app-code/);
    for (const escape of [
      '/../secret.txt',
      '/assets/../../secret.txt',
      '/%2e%2e/secret.txt',
      '/..%2fsecret.txt',
      '/../docs-private/secret.txt',
      `/${encodeURIComponent(path.join(root, 'secret.txt'))}`,
      '/%zz',
      '/%00',
    ]) {
      const response = await rawGet(port, escape);
      assert.match(response, /^HTTP\/1\.1 404 /, escape);
      assert.doesNotMatch(response, /top-secret/, escape);
    }
  } finally {
    texthooker.stop();
    fs.rmSync(root, { recursive: true, force: true });
  }
});
