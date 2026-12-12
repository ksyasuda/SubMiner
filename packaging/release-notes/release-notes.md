## Highlights
### Added
- **Automatic Subtitle Sync**:
  - Press `Ctrl+Alt+S` or click **Sync** in the subtitle sidebar to sync against a reference track. With ffmpeg installed, SubMiner can also sync against audio from a local video.
  - A guided Subtitle Sync window opens only when a sync needs your help, with a manual offset option.
  - Sync supports streamed subtitle tracks from yt-dlp. Switching videos cancels an active sync.
  - Syncing in place keeps the original subtitle next to it as a `.orig` file.
- **Jellyfin Episode Playlist**: Jellyfin playback now queues the surrounding episodes in mpv's playlist, so you can move through the series, across seasons, without leaving the session. Turn it on or off under Settings > Integrations > Jellyfin > Episode Playlist.

### Changed
- **yt-dlp Subtitle Languages**: For non-YouTube URLs, SubMiner now requests your primary and secondary languages, overriding mpv’s `sub-langs` setting.

### Fixed
- **Anki Mining**: Checking for new cards in the background no longer interrupts mining with an "Anki update already in progress" message.
- **Jellyfin Progress Reporting**: Starting Jellyfin playback while another file is playing no longer stops Jellyfin from receiving progress and stop reports.
- **Streamed Episodes**:
  - Subtitles from yt-dlp URLs now load fully for annotations and the secondary subtitle track.
  - The character dictionary builds once the stream's title is known.
  - Streamed episodes now appear in both the stats Library and recent sessions.
  - Jimaku search fills in the series and episode for titles like "Episode 5 - Showdown in Pewter City".

## What's Changed

- feat(jellyfin): queue series neighbor episodes in the mpv playlist by @ksyasuda in #338
- fix(anki): stop the new-card poll from dropping mined cards by @ksyasuda in #339
- feat(subsync): integrate built-in automatic subtitle syncing by @ksyasuda in #340
- feat: improve playback of non-YouTube yt-dlp URLs by @ksyasuda in #341

## Installation

See the README and docs/installation guide for full setup steps.

## Assets

- Linux: `SubMiner.AppImage`
- macOS: `SubMiner-*.dmg` and `SubMiner-*.zip`
- Windows: `SubMiner-*.exe` and `SubMiner-*-win.zip`
- Optional extras: `subminer-assets.tar.gz`, the `subminer` launcher, and the Windows `subminer.cmd` launcher
- Bun corresponding source: `bun-v1.3.5-source.tar.gz` and its `.sha256` file

Both launcher downloads use Bun included with the SubMiner app. Download `subminer` on Linux or macOS and `subminer.cmd` on Windows.

The app bundles an unmodified Bun 1.3.5 runtime. Bun is MIT licensed and statically links JavaScriptCore (LGPL 2.0) and TinyCC (LGPL 2.1). License texts and third-party notices ship inside the app under `resources/bun/licenses`, and the source archive above contains the matching Bun, WebKit, and dependency sources for relinking.
