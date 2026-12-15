---
title: Back up SubMiner and move your watch history
description: Save your profile, settings, dictionaries, and immersion data. Create a watch history snapshot and merge it on another computer.
---

# Backup and migration

[Sync](/sync) merges watch history across machines. Keep a separate backup if you want to return to a particular point in time.

## What to save

| Data                                        | How to back it up                                                                                                                                                                                                              |
| ------------------------------------------- | ------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------ |
| Settings, local dictionaries, and app state | Quit SubMiner from the tray, stop any background stats server with `subminer stats -s`, and copy the entire [SubMiner config folder](/configuration#configuration-file). The dictionary databases live inside the app profile. |
| Watch history and stats                     | Keep a separate snapshot using the command below. If you set `immersionTracking.dbPath`, the live database may be outside the profile.                                                                                         |
| Yomitan on another machine                  | In Yomitan's **Backup** section, export settings and the dictionary collection separately. Keep the original dictionary ZIPs as well.                                                                                          |
| External dictionaries                       | Back up an external Yomitan profile or a linked Hachidori host where it lives. Keep local Hachidori dictionary ZIPs for reimport.                                                                                              |
| Anki notes and media                        | Use Anki's own collection backup or export with media. SubMiner snapshots cover watch history only.                                                                                                                            |
| Videos and subtitles                        | Save these separately, including any [original subtitles](/subtitle-sync#undo-a-sync) you want to keep.                                                                                                                        |

Store backups privately. The profile can include tokens, browser sessions, API keys, and viewing history.

## Move watch history

Close the app and stop the stats server before using the command line. On the old computer, use a new filename for each snapshot.

```bash
subminer sync --snapshot subminer-history.sqlite
```

Copy the snapshot to the new computer. Install the same SubMiner version, finish setup, quit the app, and run the merge command from the folder containing the copy.

```bash
subminer sync --merge subminer-history.sqlite
```

This adds history to the destination. Open the dashboard to check your sessions. Mining from a past line also requires the original video to be accessible at the recorded path.

## Move settings or restore a profile

For a new computer, copy the settings you need from `config.jsonc`, update local paths, and import your dictionaries. Sign in again to services that use OS-protected credentials. Check the deck and note type in [your dictionary settings](/first-card) before mining.

For a full restore on the same machine, quit SubMiner and stop the stats server first. Set the current folder aside, restore the saved folder in its original location, and use the same app version that created it. Restore any separately stored database too. If SubMiner reports a [profile version problem](/troubleshooting), keep the backup intact and check the app version before proceeding.
