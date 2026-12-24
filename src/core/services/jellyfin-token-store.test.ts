import assert from 'node:assert/strict';
import fs from 'node:fs';
import os from 'node:os';
import path from 'node:path';
import test from 'node:test';
import { createJellyfinTokenStore } from './jellyfin-token-store';
import type { SecretStorage } from './secret-storage';

const SESSION = { serverUrl: 'http://media.example', accessToken: 'secret', userId: 'me' };
const logger = { info: () => {}, warn: () => {}, error: () => {} };

/** `tag` is the prefix Chromium puts on encrypted data to say which key it used. */
function createStorage(tag: string): SecretStorage {
  return {
    isAsyncEncryptionAvailable: async () => true,
    encryptStringAsync: async (value) =>
      Buffer.from(tag + Buffer.from(value).toString('base64'), 'latin1'),
    decryptStringAsync: async (encrypted) => ({
      result: Buffer.from(encrypted.toString('latin1').slice(3), 'base64').toString(),
      shouldReEncrypt: false,
    }),
  };
}

function createFilePath(): string {
  return path.join(
    fs.mkdtempSync(path.join(os.tmpdir(), 'subminer-jellyfin-token-')),
    'token.json',
  );
}

test('a saved session is usable at once, encrypted on disk and restored by a new store', async () => {
  const filePath = createFilePath();
  const store = createJellyfinTokenStore(filePath, logger, createStorage('v11'), 'linux');
  const saving = store.saveSession(SESSION);
  assert.deepEqual(store.getSession(), SESSION);
  assert.equal(await saving, true);
  assert.equal(fs.readFileSync(filePath, 'utf8').includes('secret'), false);

  const reopened = createJellyfinTokenStore(filePath, logger, createStorage('v11'), 'linux');
  assert.equal(reopened.getSession(), null);
  await reopened.loadSession();
  assert.deepEqual(reopened.getSession(), SESSION);
});

test('without a Linux keyring the session stays a plaintext fallback until one appears', async () => {
  const filePath = createFilePath();
  await createJellyfinTokenStore(filePath, logger, createStorage('v10'), 'linux').saveSession(
    SESSION,
  );
  assert.deepEqual(JSON.parse(fs.readFileSync(filePath, 'utf8')).plaintextSession, SESSION);

  const store = createJellyfinTokenStore(filePath, logger, createStorage('v11'), 'linux');
  await store.loadSession();
  assert.deepEqual(store.getSession(), SESSION);
  assert.equal(fs.readFileSync(filePath, 'utf8').includes('secret'), false);
});

test('a failed encryption keeps the saved file and never writes the session as plaintext', async () => {
  const filePath = createFilePath();
  await createJellyfinTokenStore(filePath, logger, createStorage('v11'), 'linux').saveSession(
    SESSION,
  );
  const saved = fs.readFileSync(filePath, 'utf8');

  const failing: SecretStorage = {
    ...createStorage('v11'),
    encryptStringAsync: async () => {
      throw new Error('keyring locked');
    },
  };
  const store = createJellyfinTokenStore(filePath, logger, failing, 'linux');
  const next = { ...SESSION, accessToken: 'newer' };
  assert.equal(await store.saveSession(next), true);
  assert.deepEqual(store.getSession(), next);
  assert.equal(fs.readFileSync(filePath, 'utf8'), saved);

  const saving = store.saveSession(next);
  store.clearSession();
  assert.equal(await saving, false);
});

test('logging out while a login or load is still in progress wins', async () => {
  const filePath = createFilePath();
  const store = createJellyfinTokenStore(filePath, logger, createStorage('v11'), 'linux');
  const saving = store.saveSession(SESSION);
  store.clearSession();
  assert.equal(await saving, false);
  assert.equal(store.getSession(), null);
  assert.equal(fs.existsSync(filePath), false);

  await store.saveSession(SESSION);
  const reopened = createJellyfinTokenStore(filePath, logger, createStorage('v11'), 'linux');
  const loading = reopened.loadSession();
  reopened.clearSession();
  await loading;
  assert.equal(reopened.getSession(), null);
});
