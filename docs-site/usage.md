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

Run `subminer app` or launch SubMiner with `--background` to open Home after first-run setup. Opening a video directly or starting SubMiner from mpv skips Home. Home sizes itself to the available space on the display under your pointer.

While Home is open, switch back to it from the Dock or taskbar, or press **Cmd+Tab** on macOS or **Alt+Tab** on Windows and Linux. Closing Home leaves SubMiner in the tray. Choose **Open Home** in the tray to return.

With immersion tracking enabled, Home opens on the library show you watched last. Press **Resume** to continue at the saved time, or **Play** for the next unwatched episode, even across seasons. If you stop partway through a rewatch, Home resumes that viewing while Stats keeps the episode marked as watched. **All episodes** opens the full list. Under **Currently Watching**, hover over a poster or focus it with the keyboard to reveal the play button. Select the button to watch immediately, or select the poster or title to open the show page. Finished shows drop off.

For local shows, choose **Remove**, or **×** on a poster, to hide a show until you watch it again. **Undo** appears in the bottom-right corner for six seconds and brings the show back immediately. Your files, watch history and progress stay intact. [Stats sync](/sync) shares removals and Undo between computers. Starting a new tracked session brings the show back, even if you resume the same episode.

**Start something new** suggests titles from your library with no recorded watch history. Watched episodes and lifetime viewing totals still count after older sessions expire. Select a poster to see the episodes. If more titles are available than fit in one row, choose **Shuffle** for another selection.

Open **Stats** to use the [immersion dashboard](/immersion-tracking#open-the-dashboard) inside Home. Switching tabs keeps your place in the dashboard.

Open [**Settings**](/configuration#settings) to edit your configuration inside Home. Switching tabs keeps unsaved edits until you close Home. If you have no pending edits, returning to Settings picks up changes made elsewhere. Click the SubMiner logo or name in the top left to return to the **Home** tab.

Use **Open video** or **Paste URL** to play something else. **Open video** also resumes in-progress files in your library. The [YouTube](/youtube-integration#browse-youtube-in-subminer) tab opens inside Home and plays videos in mpv.

Choose **Set up Jellyfin** on Home to [connect your server](/jellyfin-integration#setup). Once you sign in through SubMiner, Home mixes Jellyfin resumes, next episodes and unwatched suggestions with local titles. Look for the Jellyfin logo in the top-left corner of each Jellyfin poster. Select the poster to open the series or movie in the **Jellyfin** tab, or use the play button to watch directly in mpv. Jellyfin progress works even with immersion tracking off.

### Build a local library

1. Open **Library** and choose **Add folders**. Select one or more folders, or repeat this step for other drives. Use the three square buttons beside the filter to choose small (default), medium or large posters. Home remembers the size on this device.
2. Select a title to open its details page. **Play** starts the first episode or the next unwatched one. **Resume** continues a partial episode at the time shown, even if you hid the show from Currently Watching. Select an in-progress episode in the list to resume at its saved time, or choose **Play from beginning** beside it to start at 0:00. Choose **Back** or press **Esc** to return to your place in Library or Home. You can watch while lookups continue.
3. Use **Folders** to remove a location or turn off online lookups. Removing a folder keeps the original files and watch history.

Home scans overlapping folders once and shows new entries after the scan succeeds. It groups seasons under one show card. For example, `Show/Season-01/S01E01-Pilot.mkv` and `Show/Season 2/03.mkv` appear under **Show**. Pick a season or **Specials** above the episode list. For a folder containing several shows, put the title in each filename, such as `Show S02E03.mkv`. Home keeps films such as `Your Name (2016).mkv` on separate cards. Fractional episodes such as `86 - 05.5.mkv` appear under **Specials**. Home skips hidden names and symbolic links. Scanning does not count as watching.

If a show has both `Season 2` and `Second Season` folders, Home gives the named release its own card to avoid mixing up their episode numbers. An explicit season in `season.nfo` or a filename such as `S03E01.mkv` takes precedence.

Put release years in parentheses or brackets to distinguish remakes, for example `Show (2023)`. Home also recognizes a release year before a quality or episode marker, as in `Perfect.Blue.1997.1080p.mkv` or `Show.2023.S01E01.mkv`. It keeps bare numbers in titles such as `Bubblegum Crisis Tokyo 2040`. For a file named `Movie.mkv`, Home uses its folder name.

In mixed folders, give each title its own poster named after the video, such as `Movie (2023)-poster.jpg`. Home skips trailers and featurettes marked with `-trailer` or `-featurette` and folders such as `extras` and `trailers`.

For ambiguous numbers, use `Show - 12.mkv` or `Show S01E12.mkv` to identify an episode. Home treats `Apollo 13.mkv`, `1917.mkv` and `2012.mkv` as separate titles in a Movies or Films folder. In a folder named Shows, TV, Episodes or Series, it treats a trailing number as an episode. A movie NFO takes precedence.

Home reads local Jellyfin artwork such as `poster.jpg`, `folder.png` and season posters such as `season02-poster.jpg`, along with `tvshow.nfo`, `movie.nfo`, `season.nfo` and episode NFO files named after the video. Local details take precedence. A multi-season card uses the series poster, and selecting a season shows its own poster when available. Stats can still match a watched show to AniList or TMDB while keeping your local poster. Changes appear while Home is open. Use **Rescan** if a network folder misses a change or after restoring read access to an NFO file.

The episode list shows a green check beside **Watched** episodes. **In progress** shows the saved playback time and a blue progress bar when the duration is known. Episodes without recorded progress have no marker.

Home reads episode titles from matching NFO files first, then from filenames such as `Show - S01E01 - Pilot [1080p].mkv` or `Show - 01 - Pilot.mkv`. It treats placeholders such as `TBA`, `TBD` and `Episode 1` as missing titles. If only the number is known, Home shows **Episode 1**. If both are missing, it shows the filename. Hover over an episode to see its full path.

For conflicting named releases and extra episodes in overlapping releases, Home also checks untitled MKVs for an embedded title using FFprobe. These labels come from the files and may differ from broadcast titles.

Home checks your folders when it opens. The bottom bar shows progress for folder scans and metadata lookups for new files. When only saved titles need updates, it shows **Updating metadata** without a progress bar.

**Look up artwork, descriptions and episode titles** is on by default. Turn it off before adding folders for local-only indexing. When artwork or a description is missing, Home queues a lookup per show and reuses posters from Stats when available. Successful matches stay in the local database without a time limit. Rescans retry failed poster downloads after 15 minutes and unmatched titles after a week. [Privacy](/privacy) explains what gets sent.

For missing episode titles, Home requests a season at a time from [TMDB](/configuration#tmdb). This works for anime without Jellyfin. Home saves only the missing titles and their season mapping, and Stats uses them for the same files. If the match or numbering is uncertain, Home keeps the episode number. If a new episode makes an automatic match unreliable, Home drops the unconfirmed titles and keeps manual links. If a season request fails, Home continues with the other seasons and retries the failed request after 15 minutes. Home retries unmatched seasons after a week.

If TMDB groups several seasons under season 1, Home can use the overall episode number in filenames such as `S02E02 - 014 - TBA.mkv`. This requires consistent numbering across the season and at least one local title to confirm the match. All known titles must agree with TMDB.

When releases overlap, Home can fill a title if a locally named copy of that episode agrees with TMDB, even if the release has extra episodes. For standalone anime arcs listed under Specials, Home checks the arc name, episode count and numbering together.

To correct episode titles, select a season and choose **Link episode titles** or **Titles · TMDB**. Search for the series by name or `tv/123`. Set **TMDB season** to the matching season (0 for Specials). If local episode 1 is TMDB episode 13, enter 13 in **Local episode 1 starts at**. Select the result to save. This leaves the show's AniList or TMDB link intact. **Use automatic match** in this dialog removes the episode override.

Movies and specials have their own sections. Opening and ending credits are tucked into **Opening & ending credits** in the season picker. Standalone films can have their own cards.

To correct a title, open its card and choose **Link metadata** or **Change**. Select AniList or TMDB, enter a title and press **Search**. You can also enter an AniList ID like `#123` or a TMDB ID like `tv/123` or `movie/123`. Home and Stats share the choice across rescans and restarts. Select season 1 for the series match or choose a later season to correct just that season. Home can show series artwork and a description while Stats looks up the season you watched. Stats uses the AniList ID from a series-level `tvshow.nfo` to find the corresponding sequel. A `tvshow.nfo` beside the video in a folder named for that season can supply the season’s own ID. **Use automatic match** clears the selected override. Even with automatic lookups off, manual searches contact the selected service and linking a result can download its poster.

If a drive disconnects, saved titles remain browsable and unavailable episodes are marked **Offline**. Home checks unavailable folders again after a minute. Choose **Rescan** to check sooner. Removing the last folder containing a show clears unused metadata and artwork. Entries with watch history keep their details.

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
