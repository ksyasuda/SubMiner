import fs from 'node:fs';
import os from 'node:os';
import path from 'node:path';
import { resolveConfigFilePath } from '../../../config/path-resolution';
import { parseConfigContent } from '../../../config/parse';
import { isObject } from '../../../config/resolve/shared';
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

export function resolvePlaybackStatsConfig() {
  if (process.env.SUBMINER_DISABLE_IMMERSION_TRACKING === '1') return null;
  const config = readTrackingConfig();
  return config.enabled ? config : null;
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
  let tracking: Record<string, unknown> = {};
  try {
    const parsed = parseConfigContent(configPath, fs.readFileSync(configPath, 'utf8'));
    if (isObject(parsed) && isObject(parsed.immersionTracking)) {
      tracking = parsed.immersionTracking;
      enabled = tracking.enabled !== false;
      const dbPath = tracking.dbPath;
      if (typeof dbPath === 'string') configured = dbPath.trim();
    }
  } catch {
    // History can fall back to the default path. Avoid migrating an unknown profile.
    if (fs.existsSync(configPath)) enabled = false;
  }
  const dbPath = configured.startsWith('~')
    ? path.join(os.homedir(), configured.slice(1))
    : configured;
  return {
    enabled,
    tracking,
    dbPath: dbPath || path.join(getDefaultConfigDir(), 'immersion.sqlite'),
  };
}
