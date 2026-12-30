---
title: Play Jellyfin videos in mpv with Japanese subtitles
description: Connect a Jellyfin library, cast an episode to SubMiner, select subtitles, and look up words while streaming.
---

# Jellyfin integration

If your anime lives on a [Jellyfin](https://jellyfin.org) server, SubMiner can appear as a cast target in any Jellyfin client. Cast an episode and it plays in SubMiner's mpv with the overlay and Yomitan lookup attached.

## Setup

You need a Jellyfin server (Jellyfin 12 is supported) and your username and password.

1. Start SubMiner and leave it in the system tray.
2. Choose **Set up Jellyfin** on [Home](/home), click **Configure Jellyfin** in the tray menu or run `subminer jellyfin`.
3. Enter the **Server URL** (for example `http://127.0.0.1:8096`), **Username**, and **Password**, then click **Login**.

SubMiner saves a session token for the server you signed into and turns the integration on. Reopen the same window to switch servers or log out. If an older login has no recorded server and no recent server history, sign in again to connect it to your server.

## Jellyfin Web in Home

After you sign in through SubMiner, [Home](/home) shows unfinished videos, next episodes and suggestions from your account. Select a **Jellyfin** poster for series or movie details. Use **Play** or **Resume** on Home to launch mpv directly, even with casting off. A new series starts with its first regular episode.

Home combines local and Jellyfin series when their titles and premiere years match. The most recent playback takes priority. For **Next Up**, Home checks the series and recently played episodes for a playback date. If either premiere year is missing, you may see both copies. Include the year in the local folder name, such as `Shōgun (2024)`, to distinguish remakes.

If Home says it can't reach Jellyfin, check that the server is running and that you're still signed in, then select **Retry**. Local titles keep working.

To choose which libraries appear on Home, open **Settings > Integrations > Jellyfin > Libraries shown on Home**. Uncheck any libraries you want to hide and select **Save**. This updates Currently Watching, next episodes and suggestions right away. Clear all the checkboxes for local titles only, or use **Reset** and save to include all libraries again. The Jellyfin tab still shows your full library.

To browse the full library, run `subminer app` and choose **Jellyfin**. The tab appears when the integration is enabled and a server URL is set. It loads the web app from that server when you first select it. Server URLs with a path prefix are supported.

If you’re already signed in to SubMiner, the tab opens your account automatically. SubMiner handles Quick Connect in the background, so you don’t need to enter a code. By default, the tab selects this computer as its cast target. Press **Play** to watch in mpv with the mining overlay. You can switch players in the cast menu. Switching tabs keeps Jellyfin Web open.

If the local player takes too long to appear, switch to another tab and return to **Jellyfin**. Home tries again and reloads the page once it finds this computer. If audio or video is playing or paused in Jellyfin Web, Home leaves it alone. Return to the tab after playback ends to try again. Home keeps any player you selected from the cast menu.

If Quick Connect is unavailable, the tab verifies and shares SubMiner’s existing session. In that case, signing out in the web app can also sign SubMiner out. If the server rejects the saved login, you can sign in directly in the tab. If the server is temporarily unreachable, choose **Retry connection** once it’s available. To renew an expired SubMiner session, use **Configure Jellyfin**.

## Casting from Jellyfin

After setting up a server, choose **Settings > Integrations > Jellyfin > Casting mode** and save. Changes take effect immediately.

- **Off** keeps discovery off at startup and sign-in. You can still play videos directly from Home.
- **Discovery only** makes this computer available to Jellyfin clients at startup and sign-in. Choose a player manually in the Jellyfin tab.
- **Discovery and automatic casting** (default) also selects this computer for playback in the Jellyfin tab.

If your configuration file came from 0.23.0 or earlier and has `startupWarmups.jellyfinRemoteSession` set to `false`, the mode stays **Off** until you choose one. Signing in to Jellyfin for the first time switches it to the default, unless you already turned casting off yourself.

Use **Jellyfin Discovery** in the tray to pause or start discovery for this session. Restarting SubMiner restores your saved mode. A tray pause stays in effect until you resume discovery or restart. Changing discovery reloads the Jellyfin tab if automatic casting is enabled.

To cast from another device while discovery is on, follow these steps.

1. In the Jellyfin web or mobile app, start playing an episode.
2. Open the cast menu and pick your computer.

SubMiner starts mpv if it is not already running. On Windows, the mpv window opens while the stream loads. You can leave `force-window` unset in `mpv.conf`.

Pause, seek, stop, and track changes in the Jellyfin app are mirrored in mpv, and watch progress syncs back to Jellyfin. Playback resumes from Jellyfin's saved position.

SubMiner selects a Japanese subtitle track automatically and resets mpv's subtitle delay to zero. If you restart SubMiner while mpv stays open, the downloaded subtitle tracks remain available. SubMiner direct-plays files when it can and asks Jellyfin to transcode the rest.

If an episode has no Japanese subtitles, you can [generate them with Whisper](/subtitle-generation#generating-from-the-overlay) while it plays.

Casting finds mpv through `mpv.executablePath`, then `SUBMINER_MPV_PATH`, then `PATH`. On macOS it then checks `/opt/homebrew/bin/mpv`, `/usr/local/bin/mpv`, and `/Applications/mpv.app`, because an app opened from Finder, the Dock, or Spotlight does not get your shell's `PATH`. If mpv lives somewhere else, set `mpv.executablePath` to its full path (`command -v mpv` prints it). An invalid `mpv.executablePath` stops mpv from starting.

## Episode playlist

When you play an episode, by casting or from the terminal, SubMiner adds the episodes around it from the same series to mpv's playlist. Move between them with mpv's playlist keys (`<` and `>` by default) or your playlist UI, and mpv moves on to the next episode when one ends. The series order runs across seasons. Each switch happens in the running mpv and overlay; nothing restarts.

SubMiner waits until the first episode is playing before it looks up the others, so startup is no slower. Every episode you switch to reports progress like one you picked yourself, and resumes from the position Jellyfin had saved when it was added to the playlist. Its subtitles load the same way. The playlist lists the episodes by title. Before mpv 0.42 that needs the SubMiner mpv plugin; without it, older mpv versions show their stream URLs.

`episodePlaylist.maxEpisodes` caps how many episodes the playlist holds, centered on the playing one. Turn `episodePlaylist.enabled` off to play one episode at a time. Changes apply from the next episode switch.

## Playing from the terminal

The launcher can browse your libraries and play an item without a Jellyfin client:

```bash
subminer jellyfin -p       # fzf picker; `jf` is an alias for `jellyfin`
subminer -R jellyfin -p    # rofi picker
```

Sign in first. Playback resumes from Jellyfin's saved position, and watch progress syncs back the same way it does for casting, whether or not discovery is on. If SubMiner is already running, the picker uses it and leaves it running. Otherwise the launcher starts SubMiner and quits it when you close mpv, the same as playing a local file. See [Launcher script](/launcher-script) for the other `jellyfin` subcommands.

## Options

All options are under **Settings > Integrations > Jellyfin**, or `jellyfin` in `config.jsonc`. See [Configuration](/configuration#jellyfin) for the full list and defaults.

| Key                           | What it does                                                           |
| ----------------------------- | ---------------------------------------------------------------------- |
| `enabled`                     | Turns the integration on. Set for you when you sign in.                |
| `serverUrl`                   | Your Jellyfin server. Filled in when you sign in.                      |
| `castingMode`                 | Choose `off`, `discovery` or `auto` for discovery and player selection. |
| `transcodeVideoCodec`         | Video codec requested when Jellyfin transcodes.                        |
| `episodePlaylist.enabled`     | Adds the surrounding episodes to mpv's playlist.                       |
| `episodePlaylist.maxEpisodes` | Most episodes in that playlist, the playing one included.              |

For headless setups, `SUBMINER_JELLYFIN_ACCESS_TOKEN` and `SUBMINER_JELLYFIN_USER_ID` supply a session without the sign-in window. Treat the token store and `config.jsonc` as secrets.

## Troubleshooting

**SubMiner is missing from the cast menu.** Check that SubMiner is running, that you are signed in (log in again if the token expired), and that discovery is on. The Jellyfin client and SubMiner must use the same server.

**Casting starts but nothing plays.** Confirm the item plays in another Jellyfin client. If mpv was closed, give SubMiner a few seconds to start it.

**mpv cannot play an episode.** SubMiner shows a desktop notification with mpv's error and writes it to the app log. For the full reason, turn on **Mpv** under **Logging** in Settings, restart mpv, and cast again.

**Linux token storage fails.** SubMiner stores the token with `gnome-libsecret` by default. Start your keyring, or pass `--password-store=basic_text`.
