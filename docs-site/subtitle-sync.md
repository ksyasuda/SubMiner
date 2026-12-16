---
title: Fix subtitle timing in mpv
description: Align a Japanese subtitle track with another translation or the audio. Choose a reference, save a separate file, or undo a sync.
---

# Subtitle sync

Use sync when you have the right subtitles for an episode but the lines appear too early or too late. If you just want to adjust playback by a fraction of a second, use `Z` and `X` for mpv's subtitle delay.

::: warning Local subtitle files
By default, a successful sync **rewrites the active external subtitle file**. The first rewrite saves the original beside it as `<file>.orig`. Later syncs keep that first backup. To keep the source untouched, set [`subsync.replace`](/configuration#subtitle-sync) to `false` before syncing. The result goes to `<name>_retimed.<ext>`.
:::

## Sync automatically

1. Select the subtitle track you want to fix. Load another track with good timing if you have one. A translation can work as the reference.
2. Press `Ctrl+Alt+S` or click **Sync** in the [sidebar](/subtitle-sidebar).
3. Check dialogue at the beginning and end. SubMiner reloads the result in the same subtitle slot. If it cannot find a reliable match, it opens the guided picker.

The built-in aligner compares dialogue timing across loaded tracks and nearby subtitle files. It filters signs and songs and can check matches against speech. Two external subtitle files work without extra tools.

| Source                     | Available references                                                                                                                                                                                            |
| -------------------------- | --------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------- |
| Local video                | Another subtitle file or speech in the audio. FFmpeg is needed for embedded tracks and speech detection. A configured [Silero model](/subtitle-generation#prioritizing-spoken-dialogue) can help detect speech. |
| Jellyfin or another stream | Use a downloadable subtitle track or browse to a local subtitle file. Audio-based sync and ffsubsync require a local video.                                                                                     |

For embedded and streamed tracks, SubMiner loads a temporary retimed file. The video and remote source stay unchanged.

## Choose a reference or engine

Hold `Shift` and click **Sync** to open the picker directly. Set `subsync.mode` to `"manual"` to always start here.

- **Wrong reference?** Choose a different dialogue track or use **Browse…** to pick a file.
- **Signs, songs, or different cuts?** Check **Ignore signs & songs** and **Allow scene cuts & ad-break splits**. For a constant difference, try **Manual offset**.
- **Prefer another engine?** Choose [external alass or ffsubsync](#optional-external-engines) if installed. Automatic sync uses the built-in aligner.

## Optional external engines {#optional-external-engines}

Skip this section for automatic sync. If you want to try an external engine, install it for your platform:

| Platform               | alass                     | ffsubsync                           |
| ---------------------- | ------------------------- | ----------------------------------- |
| Arch Linux             | `paru -S --needed alass`  | `paru -S --needed python-ffsubsync` |
| Ubuntu, Debian, Fedora | `cargo install alass-cli` | `pip install ffsubsync`             |
| macOS                  | `brew install alass`      | `pip install ffsubsync`             |

Hold `Shift` and click **Sync** in the subtitle sidebar to choose the engine. If SubMiner cannot find it on `PATH`, set its [executable path](/configuration#subtitle-sync).

## Undo a sync

For an in-place sync of `episode.srt`, save any edits you want to keep, then copy `episode.srt.orig` back to `episode.srt` and reload the track. If you kept the source unchanged, reselect the original track. See [sync troubleshooting](/troubleshooting#subtitle-sync-subsync) for download and alignment errors.
