---
title: Play videos and use the Japanese subtitle overlay in mpv
description: Open local files or streams, switch subtitle tracks, look up words, and resume an episode from your SubMiner watch history.
---

# Usage

Start a video, look up a word, or pick up where you left off. For the full list of commands and flags, see the [launcher reference](/launcher-script).

## Play a video

```bash
subminer video.mkv
```

On Windows, double-click the **SubMiner mpv** shortcut or drag a video onto it.

SubMiner starts mpv, connects to it, and opens the overlay. Subtitle lines appear as hoverable words. Hover a word to look it up, then mine it into Anki. [Mining workflow](/mining-workflow) covers lookup and card creation in detail.

Run `subminer` with no file to pick one from the current directory instead. See [Picking files](#picking-files). For dictionary backend options (Yomitan, Hachidori, or an external dictionary host), see [Dictionary setup](/dictionaries).

## Desktop Home

Run `subminer app` to open Home, SubMiner's main window. Resume the show you watched last, browse local folders, and use YouTube, Jellyfin, Stats and Settings in tabs. Opening SubMiner from your applications or Start menu does the same.

Closing Home leaves SubMiner in the tray. Opening a video directly or starting SubMiner from mpv skips Home. See [Home and local library](/home) to add folders, name files and fix matches.

## Picking files

```bash
subminer                    # fzf picker for the current directory
subminer -d ~/Anime -r      # pick from a directory, searching subfolders
subminer -R                 # rofi picker instead of fzf (Linux)
subminer -H                 # watch history: replay, next, or previous episode
```

See [Launcher script](/launcher-script#video-picker) for picker and history details.

## Overlay basics

| Key           | Action                                                                       |
| ------------- | ---------------------------------------------------------------------------- |
| `Alt+Shift+O` | Show or hide the overlay (focus the overlay or mpv with the plugin)          |
| `Alt+Shift+Y` | Open Yomitan or Hachidori settings (works from any window, not configurable) |
| `V`           | Cycle the subtitle bar through hidden, visible, and hover-only               |
| `Ctrl+Alt+P`  | Open the playlist browser to queue, reorder, or jump between episodes        |
| `Ctrl/Cmd+/`  | Show every overlay and mpv keybinding for this session                       |

Hovering subtitle text pauses mpv, and moving away resumes it. An open dictionary popup also keeps playback paused. Turn these off with `subtitleStyle.autoPauseVideoOnHover` and `subtitleStyle.autoPauseVideoOnYomitanPopup`.

**Pause Video In Keyboard-Only Mode** (`subtitleStyle.autoPauseVideoOnKeyboardMode`, off by default) pauses mpv when keyboard-only mode turns on, from the keyboard or a controller, and resumes it when the mode turns off. It only resumes a pause it made: if the video was already paused, or you played or paused it yourself in the meantime, leaving the mode leaves playback as it is.

Turning keyboard-only mode off also closes the dictionary popup, whether or not this setting is on.

You can drop files onto the overlay:

- A video replaces what is playing. Hold `Shift` to add it to the playlist instead.
- A subtitle file loads as a new subtitle track.

For keyboard-only mode, focus the overlay and press `Ctrl/Cmd+Shift+Y`. The full list is in [Keyboard shortcuts](/shortcuts). The in-player `y` key chords are in [mpv plugin](/mpv-plugin).

## YouTube playback

Pass a URL or a search. Install `yt-dlp` first.

```bash
subminer https://youtu.be/...
subminer ytsearch:"jp news"     # play the first search result
```

SubMiner picks subtitles during startup while mpv is paused. It selects a Japanese primary track and an English secondary track, downloads whatever is missing, and resumes once the primary subtitles are ready. If the choice is wrong, press `Ctrl+Alt+C` to open the YouTube subtitle picker and choose again.

Set primary languages under `youtube.primarySubLanguages`. YouTube uses English for automatic secondary selection. See [YouTube integration](/youtube-integration).

## Other URLs

Any URL yt-dlp supports plays the same way: `subminer 'https://...'`. SubMiner asks yt-dlp for subtitles in your primary (`youtube.primarySubLanguages`) and secondary (`secondarySub.secondarySubLanguages`, English if unset) languages, including variants such as `en-US` or `ja-JP`. This overrides any `sub-langs` in your mpv `ytdl-raw-options`.

## Common commands

```bash
subminer app                       # open Home
subminer stats                     # start the immersion stats dashboard
subminer settings                  # open the settings window
subminer yt                        # browse YouTube; picked videos play in mpv
subminer doctor                    # check the install and test the mpv connection
subminer mpv status                # check just the connection while mpv is running
subminer generate-subs video.mkv   # make Japanese subtitles from the audio
subminer logs -e                   # export a log ZIP for bug reports
subminer app --setup               # reopen first-run setup
subminer app --plugin-action <id>/<name>  # run a plugin action
subminer -u                        # update SubMiner
```

`subminer doctor` can pass with mpv closed. If the socket still says `not ready` while a video is playing, see [Troubleshooting](/troubleshooting#diagnose-first).

Two flags help early on:

- `-a/--args` passes options to mpv, for example `subminer --args "--volume=80" video.mkv`.
- `--log-level debug` turns on verbose logs when something is wrong.

[Launcher script](/launcher-script) lists every command. Jellyfin, sync, and character dictionary commands are covered in [Jellyfin](/jellyfin-integration), [Sync between machines](/sync), and [Character dictionary](/character-dictionary).

### Generate Japanese subtitles locally

`subminer generate-subs` transcribes audio with whisper.cpp and writes a Japanese SRT file. If that file is playing in mpv, it loads the new subtitles right away. Leave out the path to use the file mpv is playing.

```bash
subminer generate-subs video.mkv --download-model   # download a model on first use
subminer generate-subs video.mkv --model-path ~/models/ggml-medium.bin
```

You need `whisper-cli`, `ffmpeg`, and `ffprobe`. Check the output before mining, since speech recognition makes mistakes over music and overlapping voices. See [Subtitle generation](/subtitle-generation) for models, timing references, and settings.

## Windows mpv shortcut

First-run setup can create a **SubMiner mpv** shortcut in the Start menu and on the desktop. It is the easiest way to play local files on Windows:

- Double-click it to open mpv with SubMiner attached.
- Drag a video onto it to play that file.
- Run it from a terminal:

```powershell
& "C:\Program Files\SubMiner\SubMiner.exe" --launch-mpv "C:\Videos\episode 01.mkv"
```

mpv must be on `PATH`, or `mpv.executablePath` must point to `mpv.exe`. The `subminer` terminal command also works on Windows if you installed it during setup.

## Tray menu

The tray icon gives you:

- **Open Home**: brings back the [Home](/home) window. Shown when SubMiner was opened as an app, not when a video started it.
- **Export Logs**: saves a log ZIP and shows its path. Usernames, IP addresses, emails, tokens, passwords, and cookies are masked in the exported copy. Your log files on disk stay unchanged.
- **View Changelog**: release notes, including versions newer than yours. Use `J`/`K` to move between versions, `Enter` to expand one, and `Esc` to close.
- **Sync Stats & History**: opens the [sync window](/sync).
- **Jellyfin Discovery**: turns cast discovery on or off for this session, once [Jellyfin](/jellyfin-integration) is set up.

On Wayland, the tray icon only appears if your panel provides a StatusNotifier (AppIndicator) tray.

## Controller support

[Set up a gamepad](/controller) to select words with the left stick, look up with **A**, and mine with **X**. You can also [use the keyboard alone](/shortcuts#keyboard-only-mining).

## Development profiles

`--dev` and `--debug` use a separate `SubMiner-dev` profile. They do not read or modify dictionaries and configuration from the installed app unless `SUBMINER_USE_PRODUCTION_PROFILE=1` is explicitly set. See [Development](/development#run-locally).

## Changing settings while you watch

SubMiner watches your config file and applies most changes without a restart, including subtitle style, keybindings, and most Anki settings. If a change needs a restart, SubMiner tells you. If the file has an error, it keeps the last working config and shows a notification. See [Configuration](/configuration).

Next: [Mining workflow](/mining-workflow).
