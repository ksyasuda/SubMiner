---
title: Sync SubMiner stats and history between computers
description: Merge watch history over SSH, configure automatic sync, and transfer immersion statistics with database snapshots.
---

# Sync stats and watch history

`subminer sync <host>` merges immersion stats and watch history between two computers over SSH. Both end up with the combined sessions, totals, vocabulary, charts, and `-H` history. `<host>` is anything `ssh` accepts, such as `user@hostname` or an alias from your SSH config.

Both machines need the same SubMiner version. The remote only needs the app. The `subminer` command is optional there.

```bash
subminer sync macbook                    # two-way sync
subminer sync macbook --push             # send local data to macbook only
subminer sync macbook --pull             # bring macbook data here only
subminer sync macbook --check            # test SSH and the remote install, change nothing
subminer sync macbook --remote-cmd /opt/SubMiner.AppImage   # SubMiner in a custom place on the remote
subminer sync --ui                       # open the sync window
```

Repeated syncs merge the same sessions without double-counting. Watched and unwatched marks sync along with library grouping choices such as **Move to Another Anime…**. The most recent choice wins. `--push` and `--pull` do not delete anything on the receiving side.

**Currently Watching** removals and Undo in [Home](/home) sync with your history. The most recent choice wins. A new playback session brings the show back on the other computer once that session finishes and syncs. Add your library folders on each computer. If the paths differ, Home looks for a unique local match by title, season and episode. The folder index stays local.

Before a command-line sync, close SubMiner on both machines and stop the stats server with `subminer stats -s`, or pass `--force`. The sync window does not need this. It syncs while SubMiner and playback are running, and skips the session in progress until it finishes.

Transfers are compressed. When both machines have `rsync` (macOS and Linux), later syncs send only what changed. Windows machines use `scp`.

Known-word status from Anki does not sync. Each machine reads it from its own Anki collection.

<details>
<summary><b>More sync options</b></summary>

| Option              | Description                                                 |
| ------------------- | ----------------------------------------------------------- |
| `-f, --force`       | Skip the check that SubMiner is closed                      |
| `--db <file>`       | Use a different local stats database                        |
| `--json`            | Print progress as NDJSON                                    |
| `--snapshot <file>` | Write a snapshot of the local database, e.g. to copy by USB |
| `--merge <file>`    | Merge a snapshot file into the local database               |

A Windows remote needs the built-in **OpenSSH Server** enabled. SubMiner finds itself in the default install location there.

If the remote cannot find SubMiner, point `--remote-cmd` at the app or launcher, or link it as `SubMiner` somewhere on the remote `PATH`.

Received snapshots are cached in `sync-transfer-cache/` in the config directory to speed up later syncs. Deleting it is safe.

</details>

## Sync window

Run `subminer sync --ui` or choose **Sync Stats & History** in the tray to manage devices and snapshots.

- Save devices, each with a direction (two-way, push, or pull), and run **Sync now** or **Test**.
- Turn on **Auto-sync** for a device. It syncs in the background every 60 minutes by default, including during playback.
- Watch progress and see what was merged on each machine.
- Create, merge, or delete database snapshots.

Saved devices live in `sync-hosts.json` in the config directory.

For a separate copy you can restore later, see [Backup and migration](/backup).
