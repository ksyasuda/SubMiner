<div align="center">

<img src="assets/SubMiner.png" width="160" alt="SubMiner logo">

# SubMiner

**SubMiner brings Yomitan to mpv for learning Japanese.** Look up words in subtitles, mine Anki cards with audio and screenshots, and track your immersion as you watch. No browser or texthooker required.

[Website](https://subminer.moe/) · [Quick start](#quick-start) · [Requirements](#requirements) · [Mine your first Anki card](https://docs.subminer.moe/first-card) · [Documentation](https://docs.subminer.moe/)

[![Downloads](https://img.shields.io/github/downloads/ksyasuda/SubMiner/total?style=flat-square&color=1a1a2e)](https://github.com/ksyasuda/SubMiner/releases)
[![Release](https://img.shields.io/github/v/release/ksyasuda/SubMiner?style=flat-square&color=1a1a2e)](https://github.com/ksyasuda/SubMiner/releases/latest)
[![AUR](https://img.shields.io/aur/version/subminer-bin?style=flat-square&color=1a1a2e)](https://aur.archlinux.org/packages/subminer-bin)
[![Platform](https://img.shields.io/badge/platform-Linux%20·%20macOS%20·%20Windows-1a1a2e?style=flat-square)](https://github.com/ksyasuda/SubMiner)
[![License](https://img.shields.io/github/license/ksyasuda/SubMiner?style=flat-square&color=1a1a2e)](https://www.gnu.org/licenses/gpl-3.0)
[![TypeScript](https://img.shields.io/badge/TypeScript-1a1a2e?style=flat-square&logo=typescript&logoColor=3178c6)](https://www.typescriptlang.org)

[![SubMiner demo](./assets/minecard.webp)](https://github.com/user-attachments/assets/7abab8a9-4e4e-4f06-9f3c-9783e15a3807)

</div>

## Features

### Yomitan Lookups and Anki Mining

Hover over a word in the subtitles to look it up with Yomitan or [Hachidori](https://docs.subminer.moe/dictionaries#hachidori-setup). One click adds an Anki card with the definition, sentence, audio clip, and screenshot.

[How to use Yomitan with mpv](https://docs.subminer.moe/mpv-yomitan)

<div align="center">
  <img src="docs-site/public/screenshots/yomitan-lookup.png" width="800" alt="Yomitan dictionary popup over annotated subtitles in mpv">
</div>

### Japanese Subtitle Annotations

Use [subtitle annotations](https://docs.subminer.moe/subtitle-annotations) to see word frequency, JLPT levels, and character names. N+1 highlighting helps you spot lines with just one unfamiliar word.

<div align="center">
  <img src="docs-site/public/screenshots/annotations.png" width="800" alt="Annotated subtitles with frequency colors, character portraits, and JLPT underlines">
</div>

### Immersion Dashboard

Track watch time, vocabulary growth, and mined cards in the [local dashboard](https://docs.subminer.moe/immersion-tracking). Search past subtitles to mine words you missed.

<div align="center">
  <img src="docs-site/public/screenshots/stats-overview.png" width="800" alt="Stats dashboard showing watch time, cards mined, streaks, and tracking data">
</div>

### More ways to watch and mine

| Feature                                                                                                                 | What you can do                                                       |
| ----------------------------------------------------------------------------------------------------------------------- | --------------------------------------------------------------------- |
| [Home](https://docs.subminer.moe/home)                                                                                  | Browse local folders, resume shows, and open Stats and Settings.      |
| [Keyboard](https://docs.subminer.moe/shortcuts) and [controller](https://docs.subminer.moe/controller)                  | Select, look up, and mine words without a mouse.                      |
| [Subtitle sidebar](https://docs.subminer.moe/subtitle-sidebar)                                                          | Reread the transcript, jump to a line, or copy a selection.           |
| [Jimaku](https://docs.subminer.moe/jimaku-integration) and [TsukiHime](https://docs.subminer.moe/tsukihime-integration) | Find and load subtitles during playback.                              |
| [Subtitle sync](https://docs.subminer.moe/subtitle-sync)                                                                | Align subtitles to another track or speech with the built-in tool.    |
| [Subtitle generation](https://docs.subminer.moe/subtitle-generation)                                                    | Transcribe Japanese audio locally with whisper.cpp.                   |
| [YouTube](https://docs.subminer.moe/youtube-integration) and [other URLs](https://docs.subminer.moe/usage#other-urls)   | Stream videos with yt-dlp and load matching subtitles.                |
| [Jellyfin](https://docs.subminer.moe/jellyfin-integration)                                                              | Browse a library or cast from a Jellyfin client.                      |
| [AniList](https://docs.subminer.moe/anilist-integration) and [AniSkip](https://docs.subminer.moe/aniskip-integration)   | Sync episode progress and skip openings and endings.                  |
| [Stats sync](https://docs.subminer.moe/sync)                                                                            | Merge watch history across computers over SSH.                        |
| [WebSocket](https://docs.subminer.moe/websocket-texthooker-api) and [plugins](https://docs.subminer.moe/plugins)        | Stream subtitle text to a browser or write your own playback actions. |

## Requirements

- **Playback** needs mpv. Release packages include the launcher runtime.
- **Linux** supports Hyprland, Sway, and X11. On other Wayland desktops use Xwayland. X11 and Xwayland need `xdotool` and `xwininfo`. The AppImage needs FUSE 2.
- **macOS** requires 12 Monterey or later. The published DMG targets Apple Silicon.
- **Windows** requires Windows 10 or later.
- **Mining** needs Anki with AnkiConnect. Install FFmpeg for sentence audio, screenshots, and embedded subtitle extraction.

See [Install SubMiner](https://docs.subminer.moe/installation) for platform commands and optional tools.

## Quick Start

Install [mpv](https://mpv.io/installation/), then choose your platform. See [requirements](#requirements) for Linux window tracking and optional tools.

<details>
<summary><b>Arch Linux (AUR)</b></summary>

```bash
paru -S subminer-bin
```

Includes the AppImage and the `subminer` command.

</details>

<details>
<summary><b>Linux (AppImage)</b></summary>

Download the [SubMiner AppImage](https://github.com/ksyasuda/SubMiner/releases/latest/download/SubMiner.AppImage) to `~/.local/bin/` and make it executable. These commands do both.

```bash
mkdir -p ~/.local/bin
wget https://github.com/ksyasuda/SubMiner/releases/latest/download/SubMiner.AppImage -O ~/.local/bin/SubMiner.AppImage \
 && chmod +x ~/.local/bin/SubMiner.AppImage
```

The AppImage includes the runtime for the optional `subminer` command.

</details>

<details>
<summary><b>macOS (DMG)</b></summary>

On Apple Silicon running macOS 12 or later, get the latest DMG from the [macOS installation guide](https://docs.subminer.moe/installation#macos) and drag `SubMiner.app` into `/Applications`.

Then enable SubMiner under **System Settings > Privacy & Security > Accessibility** (named **Device Control and Data Access** on macOS 27) so the overlay can track the mpv window. Without it, SubMiner falls back to a basic window lookup that cannot tell when mpv is minimized. If macOS blocks the first launch, right-click the app and choose **Open**.

</details>

<details>
<summary><b>Windows</b></summary>

The [Windows installation guide](https://docs.subminer.moe/installation#windows) links to the latest installer (`.exe`) and portable ZIP. Run the installer or extract the ZIP to a permanent folder.

</details>

<details>
<summary><b>From source</b></summary>

See the [build-from-source guide](https://docs.subminer.moe/installation#from-source).

</details>

### Launch and set up

Open SubMiner from your applications menu, or run `~/.local/bin/SubMiner.AppImage --setup` on Linux (`subminer app --setup` for AUR). In first-run setup, choose **Jitendex**, **JMdict**, or both for English definitions. Keep **Jiten** for frequency ranks and click **Install selected**, or [import a dictionary ZIP](https://docs.subminer.moe/dictionaries). Install the optional `subminer` command for the examples below. Setup can also download FFmpeg for card audio and screenshots.

### Mine your first word

1. Install [Anki](https://apps.ankiweb.net/) and [AnkiConnect](https://ankiweb.net/shared/info/2055492159). Restart Anki and leave it running.
2. Choose **Set up Anki** in first-run setup or **Settings → Mining & Anki**. Select your deck and note type, review the field mappings, then click **Test setup** and **Apply**. The [illustrated walkthrough](https://docs.subminer.moe/first-card) uses Lapis as an optional example.
3. Run `subminer video.mkv` with a video that has Japanese text subtitles. On Windows you can also drag the video onto the **SubMiner mpv** shortcut.
4. Hover a word while holding your Yomitan scan modifier (`Shift` by default, or none if disabled), then click **+** in the dictionary popup. Check the new note in Anki's **Browse** window.

For help, run `subminer doctor` or see [Troubleshooting](https://docs.subminer.moe/troubleshooting). If you already launch mpv yourself, see [manual startup](https://docs.subminer.moe/installation#launching-mpv-yourself).

## Documentation and contributing

[Everyday usage](https://docs.subminer.moe/usage) · [Shortcuts](https://docs.subminer.moe/shortcuts) · [Configuration](https://docs.subminer.moe/configuration) · [Privacy](https://docs.subminer.moe/privacy) · [All guides](https://docs.subminer.moe/)

The docs cover the latest stable release. See the [development docs](https://docs.subminer.moe/main/) for unreleased features.

To contribute, start with [building and testing](https://docs.subminer.moe/development) and the [contributor docs](docs/README.md).

## Acknowledgments

SubMiner builds on the work of these open-source projects:

| Project                                                                                     | Role                                                                    |
| ------------------------------------------------------------------------------------------- | ----------------------------------------------------------------------- |
| [ani-skip](https://github.com/synacktraa/ani-skip)                                          | AniSkip API client for anime intro/outro skip timestamps                |
| [Anacreon-Script](https://github.com/friedrich-de/Anacreon-Script)                          | Inspiration for the mining workflow                                     |
| [asbplayer](https://github.com/killergerbah/asbplayer)                                      | Inspiration for subtitle sidebar and logic for YouTube subtitle parsing |
| [Bee's Character Dictionary](https://github.com/bee-san/Japanese_Character_Name_Dictionary) | Character name recognition in subtitles                                 |
| [Bun](https://github.com/oven-sh/bun)                                                       | Bundled runtime for the `subminer` command-line launcher                |
| [GameSentenceMiner](https://github.com/bpwhelan/GameSentenceMiner)                          | Inspiration for Electron overlay with Yomitan integration               |
| [jellyfin-mpv-shim](https://github.com/jellyfin/jellyfin-mpv-shim)                          | Jellyfin integration                                                    |
| [Jimaku.cc](https://jimaku.cc)                                                              | Japanese subtitle search and downloads                                  |
| [Renji's Texthooker Page](https://github.com/Renji-XD/texthooker-ui)                        | Base for the WebSocket texthooker integration                           |
| [Yomitan](https://github.com/yomidevs/yomitan)                                              | Default dictionary engine and morphological parser                      |
| [Hachidori](https://github.com/bee-san/hachidori)                                           | Alternative dictionary backend, powered by HoshiDicts                   |
| [yomitan-jlpt-vocab](https://github.com/stephenmk/yomitan-jlpt-vocab)                       | JLPT level tags for vocabulary                                          |

## License

SubMiner is released under the [GNU General Public License v3.0](LICENSE).

Release packages also bundle an unmodified copy of [Bun](https://github.com/oven-sh/bun), which is MIT licensed and statically links JavaScriptCore (LGPL 2.0) and TinyCC (LGPL 2.1). Its license texts and third-party notices ship inside the app under `resources/bun/licenses`, and each release publishes `bun-v1.3.5-source.tar.gz` with the corresponding source. See [Bundled Bun runtime](https://docs.subminer.moe/installation#bundled-bun-runtime).
