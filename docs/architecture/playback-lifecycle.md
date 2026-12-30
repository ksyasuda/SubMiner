<!-- read_when: debugging app startup, managed playback, or subtitle cache behavior -->

# Playback lifecycle

Status: active
Last verified: 2026-12-29
Owner: Kyle Yasuda
Read when: tracing the launcher handoff, app lifecycle, or subtitle prefetch

## Playback startup flow

A SubMiner-managed launch (the `subminer` launcher, the app's own playback, or the packaged Windows shortcut) starts mpv, injects the plugin, and brings up the overlay. The launcher reads `config.jsonc`, spawns mpv with the IPC socket and the bundled plugin, and passes runtime settings as `--script-opts`. The plugin reads mpv script options. The shipped `subminer.conf` is empty so it cannot override the launch arguments.

With automatic startup enabled, the launcher selects one startup path.

- On a first launch, the launcher sets `auto_start=yes` and the plugin's `file-loaded` hook starts the app once the socket is ready.
- When the app is already running, or for `--start-overlay` and YouTube flows, the launcher attaches over the app control socket and suppresses the plugin's auto-start.

Both paths connect the overlay to the same mpv IPC endpoint.

```mermaid
flowchart TB
  classDef entry fill:#c6a0f6,stroke:#494d64,color:#24273a,stroke-width:2px,font-weight:bold
  classDef extrt fill:#eed49f,stroke:#494d64,color:#24273a,stroke-width:1.5px
  classDef decision fill:#f5a97f,stroke:#494d64,color:#24273a,stroke-width:1.5px
  classDef proc fill:#8aadf4,stroke:#494d64,color:#24273a,stroke-width:1.5px
  classDef app fill:#b7bdf8,stroke:#494d64,color:#24273a,stroke-width:1.5px
  classDef overlay fill:#8bd5ca,stroke:#494d64,color:#24273a,stroke-width:1.5px

  Entry["Managed launch<br/>subminer CLI · app · Windows shortcut"]:::entry
  Entry --> Cfg["Launcher reads config.jsonc<br/>→ plugin runtime config"]:::extrt
  Cfg --> Spawn["Spawn mpv<br/>--input-ipc-server=/tmp/subminer-socket<br/>--script=plugin/subminer/main.lua<br/>--script-opts=subminer-… (auto_start, backend, …)"]:::proc
  Spawn --> Boot["Plugin boot · read_options('subminer')<br/>empty subminer.conf; CLI opts win"]:::extrt
  Boot --> Sock["mpv IPC socket ready"]:::proc
  Sock --> Who{"Overlay trigger"}:::decision

  Who -->|"app already running, or<br/>--start-overlay / YouTube"| Attach["Launcher startOverlay()<br/>attach via control socket<br/>plugin auto-start suppressed"]:::proc
  Who -->|"first launch, auto_start=yes"| Self["Plugin file-loaded hook<br/>polls socket → process.start_overlay()"]:::extrt

  Attach --> AppUp
  Self --> AppUp

  AppUp["Spawn / attach SubMiner app<br/>--start --managed-playback --socket … --backend …"]:::app
  AppUp --> Ctrl["App control server up<br/>/tmp/subminer-control-* dedupes a 2nd launch"]:::app
  Ctrl --> Life["app.whenReady → Program Lifecycle (below)"]:::app
  Life --> Conn["MpvIpcClient connects to /tmp/subminer-socket"]:::overlay
  Conn --> Show["Transparent overlay over mpv<br/>Dictionary lookup · mine"]:::overlay
```

The sockets in this flow are described in [IPC + runtime contracts](../../docs-site/ipc-contracts.md#runtime-sockets).

## Program lifecycle

1. `src/main-entry.ts` resolves the profile before requesting the single-instance lock. Normal launches check Electron compatibility under that lock before loading the main process. A running instance acknowledges a Home launch over the control socket before creating the native window.
2. `src/main.ts` builds the assemblies. `runAndApplyStartupState()` handles CLI arguments and backend selection. Headless commands such as `--generate-config` exit without creating the overlay.
3. `composeAppReadyRuntime()` resolves config and bindings, creates the mpv client, and starts timing and tracking services. `initializeOverlayRuntime()` creates the overlay and attaches the window tracker. `overlay-mpv-sub-visibility.ts` suppresses mpv subtitles while the overlay draws them.
4. `startupWarmups` controls MeCab, the selected dictionary backend and subtitle dictionaries. `jellyfin.castingMode` controls discovery at startup and sign-in. Both `discovery` and `auto` start a remote session, and only `auto` selects it in Home. The tray overrides discovery for the current process. Discord, AniList, and the Anki proxy have separate settings.
5. The playback assembly routes mpv property changes to the subtitle pipeline. `SubtitleProcessingController` normalizes, tokenizes, and merges text for the renderer. See [overlay priming](./subtitle-overlay-priming.md) when the overlay opens on an existing cue.
6. On quit, unload plugins before their dependencies. Cleanup closes windows, shortcuts, watchers, sockets, and integration services and flushes immersion writes to SQLite.

## YouTube playback

mpv loads the YouTube page URL on every platform and resolves streams through its own ytdl hook.
Do not resolve the stream first. YouTube's combined audio and video stream is usually 360p, some
are refused with a 403, and stats, the media cache and the subtitle picker identify the video by
mpv's path. [`buildMpvYtdlPathArgs`](../../src/shared/mpv-ytdl-args.ts) passes
`SUBMINER_YTDLP_BIN` to each mpv SubMiner starts, because mpv does not read it.

## Jellyfin playlist handoff

On Windows, Jellyfin starts idle mpv with `--force-window=immediate`. Keep
`windowsHide` off for the interactive player so Windows can show its first window.

The [Jellyfin subtitle cache](../../src/main/runtime/jellyfin-subtitle-cache-io.ts)
keeps downloads under the profile's `jellyfin-subtitles/` directory. The next
preload and app shutdown prune unused tracks. Keep every external track in mpv's
last reported track list, including unselected tracks, because mpv can outlive SubMiner.

[Playlist setup](../../src/main/runtime/jellyfin-episode-playlist.ts) waits for the first
`time-pos` before inserting neighboring episodes. mpv starts them itself.
`adoptQueuedEpisode` in [playback launch](../../src/main/runtime/jellyfin-playback-launch.ts)
recognizes the path, switches reporting and subtitles, and supplies metadata before
immersion tracking starts a session. Avoid a second `loadfile`. The
`subminer-managed-playlist-entries` message tells the Lua plugin to skip
subtitle rearming and overlay auto-start for managed entries.

Always give entries a display title because the URL carries an API key.
mpv 0.42+ accepts per-file options and writable `playlist/N/title`. With older
players advertising `user-data/subminer/playlist-entry-options`, the app uses
an in-memory M3U with an `#EXTINF` title. The plugin's `on_load` hook applies
options received through `subminer-playlist-entry-options`.

## State ownership

[Domain assemblies](./domains.md) own mutable state. For reducer-driven domains such as AniList, use the transition helpers in `src/main/state.ts`. Test both the change and the metadata that must survive it. See [layering](./layering.md) for typed IPC and CLI slices.

## Subtitle prefetch

SubMiner tokenizes upcoming subtitle lines before they appear, so they render from a warm cache. `SubtitlePrefetchService` (`src/core/services/subtitle-prefetch.ts`) gets the cue list from an external subtitle file or uses FFmpeg to extract an embedded text track from local media. It parses the cues with `subtitle-cue-parser.ts`, picks a window of upcoming lines from the playback position, and tokenizes them through the live pipeline, storing results in the `SubtitleProcessingController` cache.

The [subtitle pipeline](./subtitle-pipeline.md) continues warming beyond the priority window. The prefetcher pauses while SubMiner processes the current line. It recomputes its window on seek and re-prefetches when the cache is invalidated, for example after a word is marked known.

```mermaid
flowchart TB
  classDef phase fill:#b7bdf8,stroke:#494d64,color:#24273a,stroke-width:1.5px
  classDef init fill:#8aadf4,stroke:#494d64,color:#24273a,stroke-width:1.5px
  classDef runtime fill:#8bd5ca,stroke:#494d64,color:#24273a,stroke-width:1.5px
  classDef warmup fill:#eed49f,stroke:#494d64,color:#24273a,stroke-width:1.5px

  SubFile["Subtitle Track"]:::init
  Parse["Cue Parser"]:::phase
  Window["Upcoming Lines"]:::phase
  Tokenize["Pre-tokenize"]:::warmup
  Cache["Token Cache"]:::runtime
  Appear["Subtitle Appears"]:::init
  Hit["Cache Hit"]:::runtime
  Render["Fast Render"]:::runtime

  SubFile --> Parse --> Window --> Tokenize --> Cache
  Appear --> Hit --> Render
  Cache -.->|"warm"| Hit

  style SubFile stroke-width:2px
  style Render stroke-width:2px
```
