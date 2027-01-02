---
title: Troubleshoot mpv, Yomitan, and Anki in SubMiner
description: Diagnose a missing overlay, empty subtitle bar, or dictionary popup that won’t open. Check AnkiConnect and restore missing card media.
---

# Troubleshooting

Find your symptom below. If you saw an error message, search this page for its text.

## Diagnose first

Run the launcher's dependency check:

```bash
subminer doctor
```

Only a missing app or an unresolved mpv executable makes this check fail.

- If the app is missing, reinstall SubMiner or set `SUBMINER_APPIMAGE_PATH` to its executable.
- If mpv is missing, check the config path shown by doctor. Correct or clear `mpv.executablePath` to [let the launcher find mpv](/launcher-script#subcommands).
- A socket that says `not ready` is normal with mpv closed. During playback, compare `subminer mpv socket` with mpv's `--input-ipc-server` path (a named pipe on Windows). Fix any mismatch in `mpv.socketPath`, restart playback, and run `subminer mpv status`.
- If FFmpeg or FFprobe is missing, run `subminer app --setup` to download both or install FFmpeg on `PATH`. They support card media, track detection and subtitle processing.

`yt-dlp` is for supported web URLs. You can skip the optional file picker by passing a video directly, for example `subminer video.mkv`.

Logs are written to daily files:

| Platform      | Log directory              |
| ------------- | -------------------------- |
| Linux / macOS | `~/.config/SubMiner/logs/` |
| Windows       | `%APPDATA%\SubMiner\logs\` |

Files are named `app-<date>.log`, `launcher-<date>.log`, and `mpv-<date>.log`. The mpv log is off by default. Turn log files on or off and set retention under [`logging`](/configuration#logging).

For more detail, raise the log level for one run:

```bash
subminer --log-level debug video.mkv
subminer app --start --log-level debug
```

The default level is `warn`. `--dev` and `--debug` switch the app into dev mode but do not change log verbosity. To inspect the overlay itself, focus it and press `y` then `d` to open DevTools.

## Overlay starts but shows no subtitles

SubMiner reads subtitles from mpv over an IPC socket (a named pipe on Windows). If the paths do not match, the overlay appears but stays empty.

- The `subminer` launcher sets the socket for you. If you [start mpv yourself](/installation#launching-mpv-yourself), check the socket or Windows named pipe and start the overlay.
- If you changed `mpv.socketPath`, use the same path in your mpv config.

SubMiner reconnects on its own if mpv restarts.

## Casting from Jellyfin does nothing

When `connect ENOENT /tmp/subminer-socket` follows a cast in the app log, SubMiner could not start mpv, so the socket never appeared. Look for `Failed handling Jellyfin remote Play event` or `Failed to launch mpv for Jellyfin remote playback` just before it.

- Check that `mpv --version` works in a terminal.
- If it does, SubMiner is not finding mpv where it is installed. Set `mpv.executablePath` to the full path to mpv (`command -v mpv` on Linux/macOS, or `where.exe mpv` on Windows). See [Casting from Jellyfin](/jellyfin-integration#casting-from-jellyfin) for where SubMiner looks.

## Overlay does not appear

- Confirm SubMiner is running (`subminer app --start`, or check for the process).
- Linux: Hyprland and Sway work natively. Any other compositor needs mpv and SubMiner under X11 or Xwayland, with `xdotool`, `xprop`, and `xwininfo` installed. See [KDE Plasma and other Wayland compositors](#kde-plasma-and-other-wayland-compositors).
- macOS: grant Accessibility permission. See [macOS](#macos).
- Windows: leave the affected mpv window open for at least five seconds, then collect the daily
  app log from the directory above. No debug setting is required: a stalled overlay logs
  `Windows overlay is not visible after startup or tracking loss` with its PID, native window
  handle, tracking state, geometry, opacity, and renderer readiness. The `reason` distinguishes
  a missing mpv window, an unready renderer, a hidden window, and a transparent window.
  This warning waits until mpv has answered on its IPC socket, so a requested overlay with no
  mpv running stays quiet. PID lookup failures and native ownership or transparency errors also
  appear at `warn`, and a PID lookup failure is the only trace if mpv never answers.
  Repeated visibility/native-operation warnings are limited to one every 30 seconds; recovery
  is recorded too. These logs diagnose attachment and readiness, but cannot prove that pixels
  were drawn correctly by the graphics driver.

## Overlay is on the wrong monitor or position

SubMiner follows the mpv window. Tracking needs `hyprctl` (Hyprland), `swaymsg` (Sway), or `xdotool` and `xwininfo` (X11) on `PATH`.

If the position is only slightly off, right-click and drag the subtitle text to adjust the offset.

## Clicks pass through the overlay

- The overlay only takes input while the cursor is over subtitle text. Hover the text directly.
- Toggle the overlay off and on with `Alt+Shift+O`.
- Linux: if clicks keep failing, toggle the overlay off, click the mpv window, then toggle it back on.

## Hovering a word shows no popup

If you have not set up dictionaries yet, start with [Yomitan setup](/dictionaries#yomitan-setup).

- Open Yomitan settings (`Alt+Shift+Y` or `subminer app --yomitan`) and confirm at least one dictionary is imported and enabled.
- If `yomitan.externalProfilePath` is set, manage dictionaries in that external profile. SubMiner opens it read-only and has no settings window of its own in that mode.
- Check the log for "Loaded Yomitan extension".

Word boundaries come from Yomitan's parser. Some splits will be wrong, since Japanese has no spaces.

## "Electron downgrade blocked" or "Unsupported Electron runtime"

SubMiner refuses to load Yomitan storage when the current Electron major does not match the app build, or when the profile was previously opened by a newer Electron major or minor version. Patch downgrades within the same major and minor version are allowed, such as `45.7.1` to `45.7.0`. Downgrades from `45.7.x` to `45.6.x`, or from Electron 45 to 43, are blocked. Launch the packaged app or use the repository's `bun run dev` command. Do not delete the runtime safety record to force an older major or minor version to open the profile.

Older SubMiner builds without this guard cannot enforce the safety record. When testing Electron 45 before returning to an older Electron 43 build, use the separate `SubMiner-dev` profile described in [development](/development#run-locally) so the older build never opens the upgraded profile.

## "Yomitan reported zero dictionaries after previously reporting ..."

SubMiner detected that a previously non-empty Yomitan profile suddenly appears empty. Automatic character-dictionary changes are blocked so they cannot overwrite the suspicious state. Close SubMiner, preserve the profile directory, and restore a known-good backup before importing or deleting dictionaries.

## "Yomitan extension not found in any search path"

The bundled Yomitan is missing. Re-download the AppImage, or place an unpacked Yomitan extension in `~/.config/SubMiner/yomitan`. Source builds must run `bun run build` first to produce `dist/yomitan`.

## "MeCab not found on system"

Lookups still work without MeCab. It adds part-of-speech information that helps SubMiner avoid highlighting grammar words. To install it, use the command for your platform.

- Arch: `paru -S --needed mecab-git mecab-ipadic`
- Ubuntu/Debian: `sudo apt install mecab libmecab-dev mecab-ipadic-utf8`
- macOS: `brew install mecab mecab-ipadic`

## No Add button in the popup

Open the active dictionary settings with `Alt+Shift+Y`. For Yomitan, check **Enable Anki integration** and the **Expression** card format. For Hachidori, check the first template. See [your first card](/first-card) for the deck, model, and field setup.

## "AnkiConnect: unable to connect"

Anki must be running with the AnkiConnect add-on. See [Anki integration prerequisites](/anki-integration#prerequisites).

- Direct mode: check that `ankiConnect.url` matches the AnkiConnect port.
- Proxy mode: check `ankiConnect.proxy.upstreamUrl`, and point external Yomitan or browser clients at the SubMiner proxy.

SubMiner keeps retrying and logs "AnkiConnect connection restored" once Anki is back.

## Cards are created but fields are empty

Each name in `ankiConnect.fields` must match a field on your note type. Matching is case-insensitive, but otherwise the spelling must match. Unknown fields are skipped without an error. For example, config `Audio` does not fill a note field named `SentenceAudio`. See [Anki integration](/anki-integration).

## "Update failed" when mining

The card was deleted in Anki before SubMiner finished enriching it, or the note type changed and a mapped field no longer exists.

## "Subtitle timing not found; copy again while playing"

SubMiner has no timing for the current line yet. This happens when paused before any subtitle arrived, after switching subtitle tracks, or while an external subtitle file is still loading. Resume playback, wait for the next line, and mine again.

## "FFmpeg not found"

Audio clips and screenshots need FFmpeg. Reopen setup with `subminer app --setup` and choose **Download FFmpeg**, or install it through your package manager.

- Arch: `sudo pacman -S ffmpeg`
- Ubuntu/Debian: `sudo apt install ffmpeg`
- macOS: `brew install ffmpeg`

## Audio or screenshot generation is slow or times out

- Use a local copy if the video is on a slow network mount.
- Set `ankiConnect.media.imageType` to `"static"`. Animated AVIF is the slowest path.
- Lower `ankiConnect.media.imageQuality` or `ankiConnect.media.maxMediaDuration`.

## Subtitle sync (subsync)

Start with the [built-in sync guide](/subtitle-sync). The external engines are optional.

**Automatic sync opens the guided modal instead of applying immediately**:

- SubMiner pauses for guidance when confidence is low (for example, a mismatched episode), when a reference subtitle track is itself misaligned with the audio and audio-only alignment is uncertain, or when a remote stream has no usable reference track.
- In the guided modal you can switch to another embedded/sidecar track, browse for a local reference subtitle file, switch to built-in video audio speech detection, toggle **Ignore signs & songs** or **Allow scene cuts & ad-break splits**, try external `alass`/`ffsubsync`, or apply a **Manual offset**.

**A sync made the timing worse**: the first in-place sync keeps the original as `<file>.orig` next to the subtitle. Rename it back over the subtitle to restore it.

**"Configured alass executable not found"** / **"Configured ffsubsync executable not found"**: choose **Built-in (alass)** to sync without installing either tool. If you prefer an [external engine](/subtitle-sync#optional-external-engines), install it and check `subsync.alass_path` or `subsync.ffsubsync_path`.

**"Could not download the streamed subtitle track (HTTP 404)"** (or another reason): the subtitle host refused the download. SubMiner sends the same Referer and User-Agent mpv uses for the stream, but not cookies, so hosts that need a login cookie can still refuse it. Use **Browse…** to pick a downloaded subtitle file instead.

**"alass synchronization failed" / "ffsubsync synchronization failed"**:

- `ffmpeg` must be installed to extract internal subtitle tracks or run audio-based sync/verification.
- Audio-based sync and `ffsubsync` require a local video file, not a remote stream URL.
- Run the external tool by hand to see its full error output if you are using an external engine.

## "xz binary not found"

TsukiHime subtitles are xz-compressed. Install `xz`:

- Arch: `sudo pacman -S xz`
- Ubuntu/Debian: `sudo apt install xz-utils`
- Fedora: `sudo dnf install xz`
- macOS: `brew install xz`
- Windows: `scoop install main/xz`, or download XZ Utils from [tukaani.org/xz](https://tukaani.org/xz/) and add the folder with `xz.exe` to `PATH`. Restart SubMiner afterwards.

Other TsukiHime errors are covered in [TsukiHime integration](/tsukihime-integration#troubleshooting).

## Jimaku

**"Jimaku request failed" or HTTP 429**: you hit the Jimaku rate limit. Wait for the time shown in the message. Setting `jimaku.apiKey` or `jimaku.apiKeyCommand` gives you a higher limit.

## Character names are not highlighted

See [Character dictionary](/character-dictionary) for the full list. The common causes:

- `subtitleStyle.nameMatchEnabled` is off, or the media did not resolve to an AniList entry.
- Portraits need `subtitleStyle.nameMatchImagesEnabled`.
- Wrong characters: open the manager (`Ctrl/Cmd+D`) and use **Override** to pick the right AniList entry.
- The feature is disabled when `yomitan.externalProfilePath` is set.

## "Failed to register global shortcut"

Another app or your desktop already uses `Alt+Shift+Y` (Yomitan settings). Free it in your desktop or window manager settings. On Hyprland, add a `pass` rule (see [Hyprland](#hyprland)).

## Overlay shortcuts do nothing

Fixed overlay controls need overlay focus. The [mpv plugin](/mpv-plugin) also handles configured shortcuts while mpv has focus. Click the overlay, or press `Alt+Shift+O` with mpv or the overlay focused.

## An mpv key does nothing over the overlay

Keys from `input.conf` reach mpv through the overlay only in some cases (see [automatic mpv bindings](/shortcuts#automatic-mpv-bindings)). Run with `--log-level debug` and press the key: an `Overlay kept an mpv-bound key` line names the reason. To make a key work everywhere, add it to [`keybindings`](/configuration#keybindings) instead.

## Update checks

**"Update check failed"**: GitHub could not be reached. Check your connection and retry from the tray menu or with `subminer -u`.

**No prerelease offered**: set `updates.channel` to `"prerelease"` to include beta and RC builds.

**Launcher update shows a sudo command**: the launcher lives in a protected path such as `/usr/local/bin`. Run the command shown to replace it.

## Playback feels sluggish

Idle playback is cheap. Load comes from the first tokenization burst, media generation, subtitle sync, and Anki enrichment. To cut it:

- `ankiConnect.media.imageType: "static"`, plus lower `imageQuality` and `maxMediaDuration`.
- `subtitleStyle.enableJlpt: false` and `subtitleStyle.frequencyDictionary.enabled: false`.
- `secondarySub.defaultMode: "hidden"`.
- `immersionTracking.enabled: false` to stop stats logging.

Also check that only one SubMiner instance is running, and whether `ffmpeg`, `yt-dlp`, or a sync tool is the process using CPU.

## Linux

### Tray icon missing

Linux trays need a StatusNotifier/AppIndicator host. Hyprland has none by default. Enable a tray in Waybar, Hyprpanel, or another panel.

### Hyprland

SubMiner applies float, no-border, and no-blur properties to its window itself. If the overlay still has a border or an opaque background, a global opacity or blur rule is usually overriding it. Add a rule for the `SubMiner` class. Lua config:

```lua
hl.window_rule({
  match = { class = "^SubMiner$" },
  float = true,
  border_size = 0,
  xray = false,
  no_shadow = true,
  no_blur = true,
  no_dim = true,
  opaque = true,
  dim_around = false,
  opacity = "1.0 override 1.0 override",
})
```

Older `hyprland.conf` configs:

```ini
windowrule = float on, match:class SubMiner
windowrule = border_size 0, match:class SubMiner
windowrule = xray off override, match:class SubMiner
windowrule = no_shadow on, match:class SubMiner
windowrule = no_blur on, match:class SubMiner
```

Hyprland swallows global shortcuts unless you pass them through. Add a `pass` bind for each one, and update it if you remap the key:

```ini
bind = ALT SHIFT, O, pass, class:^(SubMiner)$
bind = ALT SHIFT, Y, pass, class:^(SubMiner)$
```

If the overlay stays behind fullscreen mpv, check that the mpv socket is connected and that `hyprctl -j clients` works from the environment that launched SubMiner.

SubMiner restacks the existing overlay during fullscreen transitions on Hyprland. It keeps the overlay mapped so repeated hide/show calls do not steal focus and cancel mpv's fullscreen entry. Sway retains the hide/show refresh because SubMiner has no Sway-specific restacking implementation.

See the Hyprland wiki on [global keybinds](https://wiki.hypr.land/Configuring/Binds/#global-keybinds) and [window rules](https://wiki.hypr.land/Configuring/Window-Rules/).

### KDE Plasma and other Wayland compositors

Outside Hyprland and Sway, Wayland does not let the overlay stay on top of mpv, so both must run under Xwayland. SubMiner does this automatically for itself and for every mpv it launches (launcher, tray, Jellyfin, YouTube). Install `xdotool`, `xprop`, and `xwininfo`.

**Overlay sits behind mpv, and hover or Yomitan stops working**: mpv started as a native Wayland window. This happens when you launch mpv yourself. Launch through SubMiner, or force Xwayland in your own command:

```bash
mpv --gpu-context=x11vk,x11egl,x11 video.mkv
```

`WAYLAND_DISPLAY= mpv video.mkv` also works, as does `gpu-context=x11vk` (or `x11egl`) in `mpv.conf`. To check, `xdotool search --class mpv` should print a window id.

**Overlay stays above an unrelated app**: SubMiner can only see X11/Xwayland windows in this mode. Run that app under Xwayland too.

## macOS

- Grant Accessibility permission under System Settings > Privacy & Security > Accessibility (named **Device Control and Data Access** on macOS 27). Without it, SubMiner falls back to a basic window lookup that cannot tell when mpv is minimized.
- Allow Local Network access for SubMiner under System Settings > Privacy & Security > Local Network. mpv uses the same permission when SubMiner starts it. Without it, videos from a Jellyfin server on your network fail with `No route to host`.
- If Gatekeeper blocks the app, right-click it and choose Open, or run `xattr -d com.apple.quarantine /path/to/SubMiner.app`.
