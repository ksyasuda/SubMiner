import fs from 'node:fs';
import { findMpvExecutablePath } from '../../src/main/runtime/mpv-process.js';
import { resolveMainConfigPath } from '../config-path.js';
import { log } from '../log.js';
import { runAppCommandWithInherit, waitForUnixSocketReady } from '../mpv.js';
import { commandExists } from '../util.js';
import type { LauncherCommandContext } from './context.js';
import { MPV_STATUS_TIMEOUT_MS } from './mpv-command.js';

const defaultDeps = {
  commandExists,
  configExists: fs.existsSync,
  findMpvExecutablePath,
  resolveMainConfigPath,
  runAppCommandWithInherit,
  waitForUnixSocketReady,
};

export async function runDoctorCommand(
  context: LauncherCommandContext,
  deps = defaultDeps,
): Promise<boolean> {
  const { args, appPath, mpvSocketPath, processAdapter } = context;
  if (!args.doctor) return false;

  const report = (level: 'info' | 'warn' | 'error', label: string, detail: string) =>
    log(level, args.logLevel, `[doctor] ${label}: ${detail}`);

  report(
    appPath ? 'info' : 'error',
    'app binary',
    appPath || 'not found. Install SubMiner or set SUBMINER_APPIMAGE_PATH to the app executable.',
  );

  const mpvPath = deps.findMpvExecutablePath(args.mpvExecutablePath);
  if (mpvPath) {
    report('info', 'mpv', mpvPath);
  } else if (args.mpvExecutablePath) {
    report(
      'error',
      'mpv',
      `missing or unusable. Fix or clear mpv.executablePath (${args.mpvExecutablePath}).`,
    );
  } else {
    report(
      'error',
      'mpv',
      'missing. Add mpv to PATH or set mpv.executablePath or SUBMINER_MPV_PATH to the executable.',
    );
  }

  const configPath = deps.resolveMainConfigPath();
  if (deps.configExists(configPath)) {
    report('info', 'config', configPath);
  } else {
    report('warn', 'config', `missing at ${configPath}. Run subminer app --setup to create it.`);
  }

  for (const [tool, purpose] of [
    ['ffmpeg', 'Anki card media, subtitle extraction and audio sync'],
    ['ffprobe', 'audio and subtitle track detection'],
  ] as const) {
    if (deps.commandExists(tool)) {
      report('info', tool, 'found');
    } else {
      report('warn', tool, `missing. For ${purpose}, install FFmpeg or run subminer app --setup.`);
    }
  }

  report(
    'info',
    'yt-dlp',
    deps.commandExists('yt-dlp')
      ? 'found'
      : 'missing (optional). Install for YouTube and other supported URLs.',
  );
  const platform = processAdapter.platform();
  if (platform !== 'win32') {
    const pickers = platform === 'linux' ? ['fzf', 'rofi'] : ['fzf'];
    const available = pickers.filter((picker) => deps.commandExists(picker));
    report(
      'info',
      'file picker',
      available.length
        ? available.join(', ')
        : `missing (optional). Install ${pickers.join(' or ')} or pass a file directly.`,
    );
  }

  const ready = await deps.waitForUnixSocketReady(mpvSocketPath, MPV_STATUS_TIMEOUT_MS);
  report(
    'info',
    'mpv socket',
    ready
      ? `ready at ${mpvSocketPath}`
      : `not ready at ${mpvSocketPath}. This is normal when mpv is closed. During playback, check mpv.socketPath and run subminer mpv status.`,
  );

  if (args.doctorRefreshKnownWords) {
    if (!appPath) return processAdapter.exit(1);
    deps.runAppCommandWithInherit(appPath, ['--refresh-known-words']);
    return true;
  }

  return processAdapter.exit(appPath && mpvPath ? 0 : 1);
}
