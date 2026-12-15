---
title: How to use Yomitan with mpv
description: Look up Japanese subtitles directly in mpv using SubMiner's bundled Yomitan. Set up a dictionary, test a lookup, and send a word to Anki.
---

# How to use Yomitan with mpv

SubMiner runs Yomitan in an overlay that follows your mpv window. You can hover over a word in a Japanese subtitle, read the definition, and resume the scene when you move away. You can do all of this without a browser, a texthooker, or Anki.

![Yomitan showing a character dictionary entry for 麻衣さん above the subtitle in mpv](/screenshots/yomitan-lookup.png)

## Set up the dictionary

1. [Install mpv and SubMiner](/installation) and open SubMiner. Keep **Yomitan** as the dictionary backend. Install the optional `subminer` command if you plan to use the terminal.
2. Choose **Open Yomitan Settings**. If you have already finished setup, press `Alt+Shift+Y` while SubMiner is running.
3. Under **Dictionaries → Get recommended dictionaries**, install Jitendex for Japanese-to-English definitions. If you already have a dictionary ZIP, use **Configure installed and enabled dictionaries** to import it.
4. Return to first-run setup. The dictionary count updates automatically. If it still shows zero after the import finishes, click **Refresh status**. Then choose **Finish setup**.

**Already use Yomitan in a browser?** SubMiner keeps its own copy. Import your term dictionary here too. You can add [frequency, pitch accent, and character dictionaries](/dictionaries) later.

## Try a lookup with your own subtitles

Put a video and a Japanese subtitle file in the same directory, for example `episode.mkv` and `episode.srt`. A video with an embedded Japanese text track also works. Open it from that directory.

```bash
subminer "episode.mkv"
```

On Windows, you can also drop the video onto the **SubMiner mpv** shortcut.

Press `J` until the Japanese track is selected. Move the pointer over a word in the overlay and hold `Shift` if your scanning settings require it. For example, hovering over 食べた should bring up the dictionary form 食べる.

### Look up a word with the keyboard

Focus the overlay and press `Ctrl/Cmd+Shift+Y` to enter keyboard-only mode. Select a word with the left or right arrow, then press `Ctrl/Cmd+Y` to open Yomitan. If you've connected Anki, press `M` to mine the selected entry. Press `Ctrl/Cmd+Shift+Y` again to exit.

## Keep your existing mpv workflow

For a quick test, launch one file with `subminer`. The launcher loads the [mpv plugin](/mpv-plugin) just for that session. You can still start mpv on its own for ordinary playback.

If you open videos through another player frontend or your own script, [enable mpv's IPC socket and load the plugin](/installation#launching-mpv-yourself). Press `y` then `s` to start SubMiner and `y` then `t` to toggle the overlay.

## Save a word to Anki

Once lookups work, [connect Yomitan to Anki](/first-card#_2-prepare-anki). Click **+** next to the definition you want. SubMiner can add the subtitle sentence, a clip of the dialogue, and a screenshot to the card. [Check your field mapping](/anki-integration#field-mapping) if you use a custom note type.

## If the popup stays closed

- **The player shows text but the overlay is empty.** Check the [subtitle format](/subtitles#which-subtitles-work). Burned-in text and image tracks need a separate text track.
- **The overlay has text but nothing opens.** Check the scan modifier under **Scanning** and enable a term dictionary in the active Yomitan profile. A frequency list alone cannot supply definitions.
- **The popup works but pausing interrupts playback.** In [subtitle style settings](/configuration#subtitle-style), turn off `autoPauseVideoOnHover` and leave `autoPauseVideoOnYomitanPopup` on. Playback will pause only when a dictionary opens.

For more checks, see [troubleshooting lookups](/troubleshooting#hovering-a-word-shows-no-popup).
