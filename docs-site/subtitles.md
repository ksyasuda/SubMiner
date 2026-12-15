---
title: Choose Japanese subtitle tracks for mpv lookups
description: Switch between Japanese and translated subtitles, identify text and image tracks, and find a usable SRT, ASS, or WebVTT file.
---

# Subtitle tracks and formats

SubMiner needs text to look up a word. If you can see subtitles in the video but the overlay is empty, first check which track mpv is playing.

## Choose a track

- Press `J` to cycle primary tracks. This is the line you look up and mine.
- Press `Shift+J` to cycle secondary tracks, such as an English translation. Use `Ctrl/Cmd+Shift+V` to change when the translation appears.
- To see both choices together, enable **Settings → Behavior → Subtitle Selection**, then press `g` followed by `s`. [Configure the picker](/configuration#subtitle-selection).
- If mpv has the right track but the bar is hidden, press `V` to cycle display modes. This keeps the selected track.

## Which subtitles work?

| Source                                                               | What to expect                                                                                                                                                   |
| -------------------------------------------------------------------- | ---------------------------------------------------------------------------------------------------------------------------------------------------------------- |
| Separate text file                                                   | SRT, WebVTT, and ASS are good choices. Drop the file onto the overlay or place a matching file such as `episode.srt` beside `episode.mkv`.                       |
| Embedded text track in a local video                                 | mpv supplies the current line. SubMiner can extract supported tracks such as ASS, SSA, SubRip, and WebVTT with FFmpeg for the sidebar and timing tools.          |
| [YouTube](/youtube-integration) or [Jellyfin](/jellyfin-integration) | Use the integration's subtitle selection. A downloaded text track can populate the sidebar. A stream that only supplies the current line may have no transcript. |
| Image subtitles such as PGS or VobSub                                | mpv displays images. Select a text track or load a separate subtitle file for lookups.                                                                           |
| Burned-in subtitles                                                  | The text is part of the picture. Switching tracks cannot remove it. Add a text track for the overlay.                                                            |

## When there is no usable track

1. Search [Jimaku](/jimaku-integration) with `Ctrl+Shift+J` or [TsukiHime](/tsukihime-integration) with `Ctrl+Shift+T`. Check the episode and release before downloading.
2. If no matching subtitles exist, [generate Japanese subtitles](/subtitle-generation) from the audio with `Ctrl+Shift+G`.
3. Check a line near the beginning and another near the end. If the timing drifts, see [Subtitle sync](/subtitle-sync).

Open the [subtitle sidebar](/subtitle-sidebar) with `\` to reread lines and jump to a scene.
