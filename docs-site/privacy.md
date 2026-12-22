---
title: SubMiner privacy and network settings
description: See what SubMiner saves locally, when playback details or search terms reach other services, and how to limit background requests.
---

# Privacy and network activity

SubMiner stores [watch history](/immersion-tracking), subtitle lines, vocabulary statistics, and mining activity in a local SQLite database. The stats dashboard runs on localhost. Some features also make network requests or share playback information.

## What can leave your computer?

| Feature                             | What it uses                                                                                                                                                                                                                                                    | How to control it                                                                                                  |
| ----------------------------------- | --------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------- | ------------------------------------------------------------------------------------------------------------------ |
| [Desktop Home library](/home) | Stores folders, filenames, NFO details and artwork in the configured Stats database (default `immersion.sqlite`). Stats sync shares hidden show identifiers, session IDs and decision times while excluding the Home index and unwatched titles. Automatic lookups send show titles or NFO IDs to AniList and optionally TMDB and can download posters. Missing episode names can trigger a TMDB series search and season request by series ID and season number. Episode title links stay with the local index. Even with automatic lookups off, manual searches send your search or ID to the selected service and linking a result can download its poster. Scans are independent of watch history. | Turn off **Look up artwork, descriptions and episode titles** in **Library → Folders** before adding folders to keep indexing local. |
| Jellyfin Web | Opening the tab contacts your configured server. Automatic sign-in uses an in-memory browser profile and requests a separate session via Quick Connect. If unavailable, the web app uses your verified SubMiner session. | Sign out through **Configure Jellyfin** or disable the integration to hide the tab. |
| Library art and grouping            | Searches AniList with titles derived from media names, fetches related entries, and can try TMDB for live-action titles. These lookups are independent of AniList account sync.                                                                                 | Turn off `immersionTracking.enabled` to stop tracking and its background library lookups.                          |
| Discord Rich Presence               | Can display what you are watching on your Discord profile when the desktop client is available.                                                                                                                                                                 | Set `discordPresence.enabled` to `false`.                                                                          |
| Intro and outro detection           | Reads chapters first. Missing times for local files can trigger online show and episode searches and a request with the video duration.                                                                                                                         | Set `mpv.aniskipEnabled` to `false`. See [AniSkip](/aniskip-integration).                                          |
| Updates                             | Checks GitHub for available releases.                                                                                                                                                                                                                           | Set `updates.enabled` to `false` to use manual checks only.                                                        |
| AniList account and character names | [Progress sync](/anilist-integration) updates your list. [Character dictionaries](/character-dictionary) look up shows and download cast data without needing an account.                                                                                       | Control them separately with `anilist.enabled` and `subtitleStyle.nameMatchEnabled`.                               |
| Dictionaries and mining             | Local dictionaries work on your computer. Pronunciation sources may request audio online. A [linked Hachidori host](/dictionaries#external-dictionary-host) receives lookups and can receive dictionary imports. Notes go to the configured AnkiConnect server. | Check the backend's audio sources, host, and [Anki server](/anki-integration#proxy-mode-setup-yomitan-texthooker). |
| Streaming and downloads             | Playback contacts the media host. Subtitle searches send search terms to the chosen provider. FFmpeg and model downloads contact their distributors. Whisper transcription runs locally.                                                                        | Use local media, installed tools, and existing text tracks to avoid those requests.                                |
| Sync and extensions                 | [Sync](/sync) transfers stats and history to the selected machine. The example [AI plugin](/plugins#example-explain-the-current-line-with-codex) sends nearby subtitle lines to Codex.                                                                          | Check scheduled syncs and enable only plugins you trust.                                                           |

The optional [WebSocket streams and texthooker page](/websocket-texthooker-api) share subtitle text with local clients. They listen on the loopback interface without authentication. Leave them off if you do not use them.

## Reduce background activity

[Discord presence](/configuration#discord-rich-presence), [immersion tracking](/configuration#immersion-tracking), [AniSkip](/configuration#mpv-launcher), and [automatic update checks](/configuration#updates) are enabled on a fresh install.

You can switch them off in the Settings window (**Integrations → Discord Rich Presence**, **Tracking & App → Immersion tracking**, **Behavior → mpv Playback**, and **Tracking & App → Updates**), or merge these entries into [your config](/configuration#configuration-file) and restart SubMiner:

```jsonc
{
  "discordPresence": { "enabled": false },
  "immersionTracking": { "enabled": false },
  "mpv": { "aniskipEnabled": false },
  "updates": { "enabled": false },
}
```

Disabling tracking stops new sessions and the dashboard. Existing history stays on disk. These switches do not block network access for other features.

## Before sharing a bug report

Use **Export Logs** from the tray or `subminer logs -e`. Review the exported copy for media titles, file paths, and subtitle text before sharing. Keep the original logs, config, database, and profile private.
