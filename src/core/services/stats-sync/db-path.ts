import fs from 'node:fs';
import os from 'node:os';
import path from 'node:path';
import { resolveConfigFilePath } from '../../../config/path-resolution';
import { parseConfigContent } from '../../../config/parse';
import { getDefaultConfigDir } from '../../../shared/setup-state';

/**
 * Default immersion stats database location, shared by the launcher's history
 * command and the app's --sync-cli mode: honor a configured
 * immersionTracking.dbPath (raw main-config read, tolerant of comments), else
 * <configDir>/immersion.sqlite. Electron- and libsql-free on purpose so the
 * bun launcher can import it.
 */
export function resolveImmersionDbPath(): string {
  return readTrackingConfig().dbPath;
}

export function resolvePlaybackDbPath(): string | null {
  if (process.env.SUBMINER_DISABLE_IMMERSION_TRACKING === '1') return null;
  const { enabled, dbPath } = readTrackingConfig();
  return enabled ? dbPath : null;
}

function readTrackingConfig() {
  let enabled = true;
  const configPath = resolveConfigFilePath({
    appDataDir: process.env.APPDATA,
    xdgConfigHome: process.env.XDG_CONFIG_HOME,
    homeDir: os.homedir(),
    existsSync: fs.existsSync,
  });
  let configured = '';
  try {
    const parsed = parseConfigContent(configPath, fs.readFileSync(configPath, 'utf8'));
    const tracking =
      parsed && typeof parsed === 'object' && !Array.isArray(parsed)
        ? (parsed as Record<string, unknown>).immersionTracking
        : null;
    if (tracking && typeof tracking === 'object' && !Array.isArray(tracking)) {
      enabled = (tracking as Record<string, unknown>).enabled !== false;
      const dbPath = (tracking as Record<string, unknown>).dbPath;
      if (typeof dbPath === 'string') configured = dbPath.trim();
    }
  } catch {
    // History can fall back to the default path. Avoid migrating an unknown profile.
    if (fs.existsSync(configPath)) enabled = false;
  }
  const dbPath = configured.startsWith('~')
    ? path.join(os.homedir(), configured.slice(1))
    : configured;
  return { enabled, dbPath: dbPath || path.join(getDefaultConfigDir(), 'immersion.sqlite') };
}
