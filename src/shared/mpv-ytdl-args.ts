/** mpv's default `ytdl_path` candidates, which setting the option replaces. */
const MPV_DEFAULT_YTDL_PATHS = ['yt-dlp', 'yt-dlp_x86', 'youtube-dl'];

/**
 * Points mpv's own ytdl hook at the yt-dlp set in `SUBMINER_YTDLP_BIN`, which mpv does not read.
 * mpv tries the listed paths in order, so a path it cannot run still falls back to its usual
 * lookup. Must come after `--script-opts=`, which replaces the whole list.
 */
export function buildMpvYtdlPathArgs(
  ytdlpBin: string | undefined,
  platform: NodeJS.Platform = process.platform,
): string[] {
  const configured = ytdlpBin?.trim();
  if (!configured) return [];
  const paths = [configured, ...MPV_DEFAULT_YTDL_PATHS].join(platform === 'win32' ? ';' : ':');
  return [`--script-opts-append=ytdl_hook-ytdl_path=${paths}`];
}
