import test from 'node:test';
import assert from 'node:assert/strict';
import * as fs from 'fs';
import * as os from 'os';
import * as path from 'path';

import { createAnilistTokenStore } from './anilist-token-store';
import type { SecretStorage } from '../secret-storage';

function createTempTokenFile(): string {
  const dir = fs.mkdtempSync(path.join(os.tmpdir(), 'subminer-anilist-token-'));
  return path.join(dir, 'token.json');
}

function createLogger() {
  return {
    info: (_message: string) => {},
    warn: (_message: string) => {},
    error: (_message: string) => {},
  };
}

function createStorage(encryptionAvailable: boolean): SecretStorage {
  return {
    isAsyncEncryptionAvailable: async () => encryptionAvailable,
    encryptStringAsync: async (value: string) => Buffer.from(`enc:${value}`, 'utf-8'),
    decryptStringAsync: async (value: Buffer) => {
      const raw = value.toString('utf-8');
      return { result: raw.startsWith('enc:') ? raw.slice(4) : raw, shouldReEncrypt: false };
    },
  };
}

function createPassthroughStorage(): SecretStorage {
  return {
    isAsyncEncryptionAvailable: async () => true,
    encryptStringAsync: async (value: string) => Buffer.from(value, 'utf-8'),
    decryptStringAsync: async (value: Buffer) => ({
      result: value.toString('utf-8'),
      shouldReEncrypt: false,
    }),
  };
}

function createTransientUnavailableStorage(): SecretStorage & {
  setAvailable: (next: boolean) => void;
} {
  let available = false;
  return {
    isAsyncEncryptionAvailable: async () => available,
    encryptStringAsync: async (value: string) => Buffer.from(`enc:${value}`, 'utf-8'),
    decryptStringAsync: async (value: Buffer) => {
      const raw = value.toString('utf-8');
      return { result: raw.startsWith('enc:') ? raw.slice(4) : raw, shouldReEncrypt: false };
    },
    getSelectedStorageBackend: () => (available ? 'gnome_libsecret' : 'unknown'),
    setAvailable(next: boolean) {
      available = next;
    },
  } as SecretStorage & { setAvailable: (next: boolean) => void };
}

test('anilist token store saves and loads encrypted token', async () => {
  const filePath = createTempTokenFile();
  const store = createAnilistTokenStore(filePath, createLogger(), createStorage(true));
  assert.equal(await store.saveToken('  demo-token  '), true);

  const payload = JSON.parse(fs.readFileSync(filePath, 'utf-8')) as {
    encryptedToken?: string;
    plaintextToken?: string;
  };
  assert.equal(typeof payload.encryptedToken, 'string');
  assert.equal(payload.plaintextToken, undefined);
  assert.equal(await store.loadToken(), 'demo-token');
});

test('anilist token store refuses to persist token when encryption unavailable', async () => {
  const filePath = createTempTokenFile();
  const store = createAnilistTokenStore(filePath, createLogger(), createStorage(false));
  assert.equal(await store.saveToken('plain-token'), false);

  assert.equal(fs.existsSync(filePath), false);
  assert.equal(await store.loadToken(), null);
});

test('anilist token store retries safeStorage after transient encryption unavailability', async () => {
  const filePath = createTempTokenFile();
  fs.writeFileSync(
    filePath,
    JSON.stringify({
      encryptedToken: Buffer.from('enc:stored-token', 'utf-8').toString('base64'),
      updatedAt: Date.now(),
    }),
    'utf-8',
  );
  const storage = createTransientUnavailableStorage();
  const store = createAnilistTokenStore(filePath, createLogger(), storage);

  assert.equal(await store.loadToken(), null);
  storage.setAvailable(true);

  assert.equal(await store.loadToken(), 'stored-token');
  assert.equal(await store.saveToken('new-token'), true);
  assert.equal(await store.loadToken(), 'new-token');
});

test('anilist token store migrates legacy plaintext to encrypted', async () => {
  const filePath = createTempTokenFile();
  fs.writeFileSync(
    filePath,
    JSON.stringify({ plaintextToken: 'legacy-token', updatedAt: Date.now() }),
    'utf-8',
  );

  const store = createAnilistTokenStore(filePath, createLogger(), createStorage(true));
  assert.equal(await store.loadToken(), 'legacy-token');

  const payload = JSON.parse(fs.readFileSync(filePath, 'utf-8')) as {
    encryptedToken?: string;
    plaintextToken?: string;
  };
  assert.equal(typeof payload.encryptedToken, 'string');
  assert.equal(payload.plaintextToken, undefined);
});

test('anilist token store refuses passthrough safeStorage implementation', async () => {
  const filePath = createTempTokenFile();
  const store = createAnilistTokenStore(filePath, createLogger(), createPassthroughStorage());
  assert.equal(await store.saveToken('demo-token'), false);
  assert.equal(await store.loadToken(), null);
});

test('anilist token store clears persisted token file', async () => {
  const filePath = createTempTokenFile();
  const store = createAnilistTokenStore(filePath, createLogger(), createStorage(true));
  await store.saveToken('to-clear');
  assert.equal(fs.existsSync(filePath), true);
  store.clearToken();
  assert.equal(fs.existsSync(filePath), false);
});

test('anilist token store refuses the hard-coded key Linux falls back to without a keyring', async () => {
  const filePath = createTempTokenFile();
  const storage: SecretStorage = {
    ...createStorage(true),
    encryptStringAsync: async (value) => Buffer.from(`v10${value}`, 'utf-8'),
  };
  const store = createAnilistTokenStore(filePath, createLogger(), storage, 'linux');

  assert.equal(await store.saveToken('demo-token'), false);
  assert.equal(fs.existsSync(filePath), false);
});

test('anilist token store does not write a token that was cleared while encrypting', async () => {
  const filePath = createTempTokenFile();
  const store = createAnilistTokenStore(filePath, createLogger(), createStorage(true));

  const saving = store.saveToken('late-token');
  store.clearToken();

  assert.equal(await saving, false);
  assert.equal(fs.existsSync(filePath), false);
});
