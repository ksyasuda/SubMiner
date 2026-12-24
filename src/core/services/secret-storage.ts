import type { SafeStorage } from 'electron';

export type SecretStorage = Pick<
  SafeStorage,
  'isAsyncEncryptionAvailable' | 'encryptStringAsync' | 'decryptStringAsync'
> &
  Partial<Pick<SafeStorage, 'getSelectedStorageBackend'>>;

/**
 * Electron's async encryption reports itself available on Linux even without a keyring, then
 * encrypts with a key hard-coded in Chromium. It tags that output `v10`; real keyrings use
 * other tags. macOS and Windows also use `v10`, but there the key is protected by the OS.
 */
export function isEncryptedWithHardcodedKey(
  encrypted: Buffer,
  platform: NodeJS.Platform = process.platform,
): boolean {
  return platform === 'linux' && encrypted.subarray(0, 3).toString('latin1') === 'v10';
}
