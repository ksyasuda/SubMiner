import * as fs from 'fs';
import * as electron from 'electron';
import { ensureDirForFile } from '../../../shared/fs-utils';
import { isEncryptedWithHardcodedKey, type SecretStorage } from '../secret-storage';

interface PersistedTokenPayload {
  encryptedToken?: string;
  plaintextToken?: string;
  updatedAt?: number;
}

export interface AnilistTokenStore {
  loadToken: () => Promise<string | null>;
  saveToken: (token: string) => Promise<boolean>;
  clearToken: () => void;
}

function writePayload(filePath: string, payload: PersistedTokenPayload): void {
  ensureDirForFile(filePath);
  fs.writeFileSync(filePath, JSON.stringify(payload, null, 2), 'utf-8');
}

export function createAnilistTokenStore(
  filePath: string,
  logger: {
    info: (message: string) => void;
    warn: (message: string, details?: unknown) => void;
    error: (message: string, details?: unknown) => void;
    warnUser?: (message: string) => void;
  },
  storage: SecretStorage = electron.safeStorage,
  platform: NodeJS.Platform = process.platform,
): AnilistTokenStore {
  let safeStorageUsable: boolean | null = null;
  // Encryption is async, so a write that a later save or clear overtook must not reach disk.
  let latestWrite = 0;

  const getSelectedBackend = (): string => {
    if (typeof storage.getSelectedStorageBackend !== 'function') {
      return 'unsupported';
    }
    try {
      return storage.getSelectedStorageBackend();
    } catch {
      return 'error';
    }
  };

  const getSafeStorageDebugContext = (): string =>
    JSON.stringify({
      platform: process.platform,
      dbusSession: process.env.DBUS_SESSION_BUS_ADDRESS,
      xdgRuntimeDir: process.env.XDG_RUNTIME_DIR,
      display: process.env.DISPLAY,
      waylandDisplay: process.env.WAYLAND_DISPLAY,
      hasDefaultApp: Boolean(process.defaultApp),
      selectedSafeStorageBackend: getSelectedBackend(),
    });

  const isSafeStorageUsable = async (): Promise<boolean> => {
    if (safeStorageUsable != null) return safeStorageUsable;

    try {
      if (!(await storage.isAsyncEncryptionAvailable())) {
        notifyUser(
          `AniList token encryption unavailable: safeStorage.isAsyncEncryptionAvailable() is false. ` +
            `Context: ${getSafeStorageDebugContext()}`,
        );
        return false;
      }
      const probe = await storage.encryptStringAsync('__subminer_anilist_probe__');
      if (isEncryptedWithHardcodedKey(probe, platform)) {
        notifyUser(
          `AniList token encryption unavailable: no system keyring was found. ` +
            `Context: ${getSafeStorageDebugContext()}`,
        );
        return false;
      }
      if (probe.equals(Buffer.from('__subminer_anilist_probe__'))) {
        notifyUser(
          'AniList token encryption probe failed: safeStorage.encryptStringAsync() returned plaintext bytes.',
        );
        return false;
      }
      const { result: roundTrip } = await storage.decryptStringAsync(probe);
      if (roundTrip !== '__subminer_anilist_probe__') {
        notifyUser(
          'AniList token encryption probe failed: encrypt/decrypt round trip returned unexpected content.',
        );
        return false;
      }
      safeStorageUsable = true;
      return true;
    } catch (error) {
      logger.error('AniList token encryption probe failed.', error);
      notifyUser(
        `AniList token encryption unavailable: safeStorage probe threw an error. ` +
          `Context: ${getSafeStorageDebugContext()}`,
      );
      return false;
    }
  };

  const notifyUser = (message: string): void => {
    logger.warn(message);
    logger.warnUser?.(message);
  };

  return {
    async loadToken(): Promise<string | null> {
      if (!fs.existsSync(filePath)) {
        return null;
      }
      try {
        const raw = fs.readFileSync(filePath, 'utf-8');
        const parsed = JSON.parse(raw) as PersistedTokenPayload;
        if (typeof parsed.encryptedToken === 'string' && parsed.encryptedToken.length > 0) {
          const encrypted = Buffer.from(parsed.encryptedToken, 'base64');
          if (!(await isSafeStorageUsable())) {
            return null;
          }
          const { result } = await storage.decryptStringAsync(encrypted);
          const decrypted = result.trim();
          // The token can be cleared while it is being decrypted.
          if (decrypted.length === 0 || !fs.existsSync(filePath)) {
            return null;
          }
          return decrypted;
        }
        if (typeof parsed.plaintextToken === 'string' && parsed.plaintextToken.trim().length > 0) {
          if (await isSafeStorageUsable()) {
            const plaintext = parsed.plaintextToken.trim();
            notifyUser(
              'AniList token plaintext fallback payload found. Migrating to encrypted storage.',
            );
            await this.saveToken(plaintext);
            return plaintext;
          }
          notifyUser(
            'AniList token plaintext was found but ignored because safe storage is unavailable.',
          );
          this.clearToken();
          return null;
        }
      } catch (error) {
        logger.error('Failed to read AniList token store.', error);
      }
      return null;
    },

    async saveToken(token: string): Promise<boolean> {
      const trimmed = token.trim();
      if (trimmed.length === 0) {
        this.clearToken();
        return true;
      }
      const write = ++latestWrite;
      try {
        if (!(await isSafeStorageUsable())) {
          notifyUser(
            'AniList token encryption is unavailable; refusing to store access token. Re-login required after restart.',
          );
          return false;
        }
        const encrypted = await storage.encryptStringAsync(trimmed);
        if (write !== latestWrite) return false;
        writePayload(filePath, {
          encryptedToken: encrypted.toString('base64'),
          updatedAt: Date.now(),
        });
        return true;
      } catch (error) {
        logger.error('Failed to persist AniList token.', error);
        return false;
      }
    },

    clearToken(): void {
      latestWrite++;
      if (!fs.existsSync(filePath)) return;
      try {
        fs.unlinkSync(filePath);
        logger.info('Cleared stored AniList token.');
      } catch (error) {
        logger.error('Failed to clear stored AniList token.', error);
      }
    },
  };
}
