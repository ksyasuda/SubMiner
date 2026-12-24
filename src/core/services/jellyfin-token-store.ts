import * as fs from 'fs';
import electron from 'electron';
import { ensureDirForFile } from '../../shared/fs-utils';
import { isEncryptedWithHardcodedKey, type SecretStorage } from './secret-storage';

interface PersistedSessionPayload {
  encryptedSession?: string;
  plaintextSession?: {
    accessToken?: string;
    userId?: string;
    serverUrl?: string;
  };
  // Legacy payload fields (token only).
  encryptedToken?: string;
  plaintextToken?: string;
  updatedAt?: number;
}

export interface JellyfinStoredSession {
  serverUrl?: string;
  accessToken: string;
  userId: string;
}

export interface JellyfinTokenStore {
  /** Decrypts the saved session into memory. Call once at startup, before getSession. */
  loadSession: () => Promise<void>;
  getSession: () => JellyfinStoredSession | null;
  /**
   * Updates getSession right away and resolves once the session is on disk, with false if a later
   * save or logout replaced it first. If encrypting or writing fails, that is logged, the file is
   * left as it was and the session lasts until the app quits.
   */
  saveSession: (session: JellyfinStoredSession) => Promise<boolean>;
  clearSession: () => void;
}

function writePayload(filePath: string, payload: PersistedSessionPayload): void {
  ensureDirForFile(filePath);
  fs.writeFileSync(filePath, JSON.stringify(payload, null, 2), 'utf-8');
}

export function createJellyfinTokenStore(
  filePath: string,
  logger: {
    info: (message: string) => void;
    warn: (message: string, details?: unknown) => void;
    error: (message: string, details?: unknown) => void;
  },
  storage: SecretStorage = electron.safeStorage,
  platform: NodeJS.Platform = process.platform,
): JellyfinTokenStore {
  let current: JellyfinStoredSession | null = null;
  // Encryption is async, so a write that a later save or clear overtook must not reach disk.
  let latestWrite = 0;

  /**
   * Null when the system cannot protect the session with a key of its own. Throws when it can but
   * encrypting failed, which must not be mistaken for the plaintext fallback.
   */
  const encrypt = async (value: string): Promise<Buffer | null> => {
    if (!(await storage.isAsyncEncryptionAvailable())) return null;
    const encrypted = await storage.encryptStringAsync(value);
    return isEncryptedWithHardcodedKey(encrypted, platform) ? null : encrypted;
  };

  const readSession = async (): Promise<{
    session: JellyfinStoredSession;
    isPlaintext: boolean;
  } | null> => {
    if (!fs.existsSync(filePath)) {
      return null;
    }
    try {
      const raw = fs.readFileSync(filePath, 'utf-8');
      const parsed = JSON.parse(raw) as PersistedSessionPayload;

      if (typeof parsed.encryptedSession === 'string' && parsed.encryptedSession.length > 0) {
        const encrypted = Buffer.from(parsed.encryptedSession, 'base64');
        if (!(await storage.isAsyncEncryptionAvailable())) {
          logger.warn('Jellyfin session encryption is not available on this system.');
          return null;
        }
        const { result } = await storage.decryptStringAsync(encrypted);
        const session = JSON.parse(result) as Partial<JellyfinStoredSession>;
        const accessToken =
          typeof session.accessToken === 'string' ? session.accessToken.trim() : '';
        const userId = typeof session.userId === 'string' ? session.userId.trim() : '';
        if (!accessToken || !userId) return null;
        if (session.serverUrl != null && typeof session.serverUrl !== 'string') return null;
        return {
          session: { accessToken, userId, serverUrl: session.serverUrl?.trim() || undefined },
          isPlaintext: false,
        };
      }

      if (parsed.plaintextSession && typeof parsed.plaintextSession === 'object') {
        const accessToken =
          typeof parsed.plaintextSession.accessToken === 'string'
            ? parsed.plaintextSession.accessToken.trim()
            : '';
        const userId =
          typeof parsed.plaintextSession.userId === 'string'
            ? parsed.plaintextSession.userId.trim()
            : '';
        if (accessToken && userId) {
          const { serverUrl } = parsed.plaintextSession;
          if (serverUrl != null && typeof serverUrl !== 'string') return null;
          return {
            session: { accessToken, userId, serverUrl: serverUrl?.trim() || undefined },
            isPlaintext: true,
          };
        }
      }

      if (
        (typeof parsed.encryptedToken === 'string' && parsed.encryptedToken.length > 0) ||
        (typeof parsed.plaintextToken === 'string' && parsed.plaintextToken.trim().length > 0)
      ) {
        logger.warn('Ignoring legacy Jellyfin token-only store payload because userId is missing.');
      }
    } catch (error) {
      logger.error('Failed to read Jellyfin session store.', error);
    }
    return null;
  };

  return {
    async loadSession(): Promise<void> {
      const write = latestWrite;
      const loaded = await readSession();
      // A login or logout during the load wins.
      if (write !== latestWrite) return;
      current = loaded?.session ?? null;
      // Encrypts the plaintext fallback once the system can protect it.
      if (loaded?.isPlaintext) await this.saveSession(loaded.session);
    },

    getSession: () => current,

    async saveSession(session: JellyfinStoredSession): Promise<boolean> {
      const serverUrl = session.serverUrl?.trim() || undefined;
      const accessToken = session.accessToken.trim();
      const userId = session.userId.trim();
      if (!accessToken || !userId) {
        this.clearSession();
        return false;
      }
      const write = ++latestWrite;
      current = { serverUrl, accessToken, userId };
      try {
        const encrypted = await encrypt(JSON.stringify(current));
        if (write !== latestWrite) return false;
        if (!encrypted) {
          logger.warn(
            'Jellyfin session encryption unavailable; storing session in plaintext fallback.',
          );
          writePayload(filePath, {
            plaintextSession: {
              serverUrl,
              accessToken,
              userId,
            },
            updatedAt: Date.now(),
          });
          return true;
        }
        writePayload(filePath, {
          encryptedSession: encrypted.toString('base64'),
          updatedAt: Date.now(),
        });
      } catch (error) {
        logger.error('Failed to persist Jellyfin session.', error);
      }
      return write === latestWrite;
    },

    clearSession(): void {
      latestWrite++;
      current = null;
      if (!fs.existsSync(filePath)) return;
      try {
        fs.unlinkSync(filePath);
        logger.info('Cleared stored Jellyfin session.');
      } catch (error) {
        logger.error('Failed to clear stored Jellyfin session.', error);
      }
    },
  };
}
