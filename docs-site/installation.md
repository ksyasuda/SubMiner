---
title: Install SubMiner for mpv on Windows, macOS, and Linux
description: Choose a SubMiner download, install mpv, and set up Japanese subtitle lookups with Yomitan or Hachidori. Includes FFmpeg and manual mpv setup.
---

# Installation

Start with [mpv](https://mpv.io) and the tools you need, then [install SubMiner](#_2-install-subminer) and [run setup](#_3-launch-and-first-run-setup). If you already have subtitles and dictionary lookups working, go straight to [your first Anki card](/first-card#_2-prepare-anki).

## 1. Install requirements

For word lookups, install mpv and add a term dictionary during setup. To make cards, install Anki and the AnkiConnect add-on. Setup can download FFmpeg for you.

[Automatic subtitle sync](/subtitle-sync) is built in. You can sync one subtitle file to another without installing `alass` or `ffsubsync`.

| Dependency               | Needed for                                                                                                                          | Platforms    |
| ------------------------ | ----------------------------------------------------------------------------------------------------------------------------------- | ------------ |
| mpv                      | Required. The player SubMiner draws over.                                                                                           | All          |
| fuse2                    | Required to run the AppImage.                                                                                                       | Linux        |
| ffmpeg                   | Recommended. Audio clips and screenshots on cards, plus embedded subtitle extraction and built-in audio subtitle sync/verification. | All          |
| MeCab + mecab-ipadic     | Recommended. More accurate N+1, JLPT, and frequency highlighting.                                                                   | All          |
| yt-dlp                   | YouTube and [other supported URLs](/usage#other-urls).                                                                              | All          |
| xz                       | [TsukiHime](/tsukihime-integration) subtitle downloads. Most Linux distros already have it.                                         | All          |
| guessit                  | Better title, season, and episode detection for [AniSkip](/aniskip-integration) and [AniList](/anilist-integration).                | All          |
| fzf, rofi                | The file pickers in the `subminer` command (rofi is Linux only).                                                                    | Linux, macOS |
| chafa, ffmpegthumbnailer | Thumbnail previews in the pickers.                                                                                                  | Linux, macOS |

To generate Japanese subtitles from audio, you also need whisper.cpp. See [Subtitle generation](/subtitle-generation).

### Linux

SubMiner needs to track the mpv window, and how it does that depends on your desktop:

- **Hyprland**: supported natively through `hyprctl`.
- **Sway**: supported natively through `swaymsg`.
- **Anything else** (X11, GNOME, KDE Plasma, other Wayland compositors): mpv and SubMiner must run under X11 or Xwayland. Install `xdotool` and `xwininfo`. The `subminer` command picks the X11 backend automatically, or you can force it with `--backend x11`.

<details>
<summary><b>Arch Linux</b></summary>

```bash
sudo pacman -S --needed mpv ffmpeg
# Recommended (MeCab is only in the AUR)
paru -S --needed mecab-git mecab-ipadic
# Optional
sudo pacman -S --needed yt-dlp fzf rofi chafa ffmpegthumbnailer
# Only for desktops other than Hyprland or Sway
sudo pacman -S --needed xdotool xorg-xwininfo
```

</details>

<details>
<summary><b>Ubuntu / Debian</b></summary>

```bash
sudo apt install mpv ffmpeg
# Recommended
sudo apt install mecab libmecab-dev mecab-ipadic-utf8
# Optional
sudo apt install yt-dlp fzf rofi chafa ffmpegthumbnailer
# Only for desktops other than Hyprland or Sway
sudo apt install xdotool x11-utils
```

</details>

<details>
<summary><b>Fedora</b></summary>

```bash
sudo dnf install mpv ffmpeg
# Recommended
sudo dnf install mecab mecab-ipadic
# Optional
sudo dnf install yt-dlp fzf rofi chafa ffmpegthumbnailer
# Only for desktops other than Hyprland or Sway
sudo dnf install xdotool xorg-x11-utils
```

</details>

### macOS

You need macOS 12 (Monterey) or later. The release DMG is built for Apple Silicon. On an Intel Mac, use the [macOS source build](#from-source) to build for your processor.

```bash
brew install mpv ffmpeg
# Recommended
brew install mecab mecab-ipadic
# Optional
brew install yt-dlp fzf chafa ffmpegthumbnailer
```

If you install MeCab, make sure `mecab` is on your `PATH` when SubMiner starts. Homebrew puts it in `/opt/homebrew/bin` on Apple Silicon and `/usr/local/bin` on Intel.

### Windows

You need Windows 10 or later. Install mpv and ffmpeg with [winget](https://learn.microsoft.com/windows/package-manager/winget/), which ships with Windows 11 and current Windows 10. In PowerShell or Command Prompt:

```powershell
winget install shinchiro.mpv
winget install Gyan.FFmpeg
winget install yt-dlp.yt-dlp   # optional, for YouTube
```

If you installed both tools with winget, reopen the terminal and check them.

```powershell
mpv --version
ffmpeg -version
```

If FFmpeg is missing, add its folder to `PATH` or let first-run setup download FFmpeg and ffprobe. If `mpv --version` says `not recognized`, find `mpv.exe` (usually in `%LOCALAPPDATA%\Programs\mpv`) and either add that folder to `PATH` or enter the full path to `mpv.exe` during first-run setup (`mpv.executablePath`).

<details>
<summary><b>Alternative: Scoop (no admin rights, includes xz)</b></summary>

[Scoop](https://scoop.sh) installs into your user profile and always adds commands to `PATH`. It is the only Windows package manager that also packages `xz`, which [TsukiHime](/tsukihime-integration) downloads need.

```powershell
# One-time Scoop setup
Set-ExecutionPolicy -ExecutionPolicy RemoteSigned -Scope CurrentUser
Invoke-RestMethod -Uri https://get.scoop.sh | Invoke-Expression

scoop bucket add extras
scoop install extras/mpv main/ffmpeg
# Optional
scoop install main/yt-dlp main/xz
```

</details>

<details>
<summary><b>Alternative: manual download</b></summary>

1. Download mpv from [mpv.io/installation](https://mpv.io/installation/) and ffmpeg from [ffmpeg.org/download.html](https://ffmpeg.org/download.html).
2. Unzip each into a permanent folder, for example `C:\Tools\mpv` and `C:\Tools\ffmpeg`. Find the folders that contain `mpv.exe` and `ffmpeg.exe` (for ffmpeg this is usually `bin`).
3. Press `Win`, search for **Edit the system environment variables**, and open it. Click **Environment Variables**, select **Path** under **User variables**, click **Edit**, and add both folders with **New**.
4. Open a new terminal and run `mpv --version` and `ffmpeg -version`. If either says `not recognized`, the folder you added does not contain the `.exe`.

For `xz` without Scoop, download [XZ Utils](https://tukaani.org/xz/) and add its folder to `PATH` the same way.

</details>

For more accurate highlighting, install [MeCab for Windows](https://taku910.github.io/mecab/#download) with the UTF-8 dictionary. The fzf and rofi pickers do not apply on Windows.

## 2. Install SubMiner

### Arch Linux (AUR) {#arch-aur}

Install [`subminer-bin`](https://aur.archlinux.org/packages/subminer-bin). It includes the AppImage and the `subminer` command.

```bash
paru -S subminer-bin
```

### Linux (AppImage) {#linux-appimage}

```bash
mkdir -p ~/.local/bin
wget https://github.com/ksyasuda/SubMiner/releases/latest/download/SubMiner.AppImage -O ~/.local/bin/SubMiner.AppImage
chmod +x ~/.local/bin/SubMiner.AppImage
```

First-run setup can install the `subminer` command for you.

### macOS (DMG) {#macos-dmg}

1. Download the DMG from [GitHub Releases](https://github.com/ksyasuda/SubMiner/releases/latest), open it, and drag `SubMiner.app` into `/Applications`.
2. If macOS blocks the app on first launch, right-click it and choose **Open**, or run:

   ```bash
   xattr -d com.apple.quarantine /Applications/SubMiner.app
   ```

3. Open **System Settings > Privacy & Security > Accessibility** and enable SubMiner (add it if it is missing). On macOS 27 this list is named **Device Control and Data Access**. SubMiner uses it to track the mpv window. Without it, SubMiner falls back to a basic window lookup that cannot tell when mpv is minimized.

First-run setup can install the `subminer` command for you.

### Windows (installer) {#windows-installer}

Download from [GitHub Releases](https://github.com/ksyasuda/SubMiner/releases/latest):

- `SubMiner-<version>.exe`: the installer. Use this one.
- `SubMiner-<version>-win.zip`: portable version.
- `subminer.cmd`: optional terminal command (setup can install it for you).

### From source

Install [Bun](https://bun.sh) at the version pinned in `package.json`. Linux and macOS also need `make`. For a development build, see [Building and testing](/development).

<details>
<summary><b>Linux</b></summary>

```bash
git clone --recurse-submodules https://github.com/ksyasuda/SubMiner.git
cd SubMiner
make build-linux
```

The AppImage lands in `dist/release/`.

</details>

<details>
<summary><b>macOS</b></summary>

```bash
git clone --recurse-submodules https://github.com/ksyasuda/SubMiner.git
cd SubMiner
make build-macos-unsigned
```

The `.dmg` and `.zip` land in `dist/release/`. If you have signing credentials configured, use `make build-macos` for a signed build.

</details>

<details>
<summary><b>Windows</b></summary>

```powershell
git clone https://github.com/ksyasuda/SubMiner.git
cd SubMiner
git submodule update --init --recursive
bun install
Set-Location stats
bun install --frozen-lockfile
Set-Location ../vendor/texthooker-ui
bun install --frozen-lockfile
bun run build
Set-Location ../..
bun run build:win
```

</details>

## 3. Launch and first-run setup

Start SubMiner. The setup window opens on first launch.

- **Linux (AUR)**: `subminer app --setup`
- **Linux (AppImage)**: `~/.local/bin/SubMiner.AppImage --setup`
- **macOS**: open `SubMiner.app` from `/Applications`
- **Windows**: run SubMiner from the Start menu

The top of the window shows what you need to finish setup.

1. **Config file.** Created at `~/.config/SubMiner/config.jsonc` (Linux and macOS) or `%APPDATA%\SubMiner\config.jsonc` (Windows).
2. **Dictionaries.** Select **Jitendex**, **JMdict**, or both for English definitions. **Jiten** adds optional frequency ranks. Click **Install selected** or use **Import ZIP** for your own [term dictionary](/dictionaries). SubMiner checks for a real definition after import. For manual setup, choose **Open Yomitan Settings** or **Open Hachidori Settings**. Return to setup to check again.

For local dictionaries, **Finish setup** requires a config file and an enabled term dictionary. Frequency ranks alone cannot provide definitions. Before finishing, scroll down to **Optional setup** if you need any of these tools.

- **FFmpeg.** If `ffmpeg` and `ffprobe` are on your `PATH` and run, there is nothing to do. Otherwise **Download FFmpeg** saves a static build to `tools/ffmpeg/` next to your config file. SubMiner and the `subminer` command use it only when FFmpeg is missing from `PATH`, so a system install always takes priority.
- **mpv path and shortcuts** (Windows only). You can specify the full path to `mpv.exe` or create a **SubMiner mpv** Start menu or desktop shortcut that opens mpv with SubMiner attached.
- **The `subminer` command.** Setup installs it into a folder already on your `PATH`. If there is none on Linux or macOS, it uses `~/.local/bin` and shows the `export PATH=...` line to add to your shell config. On Windows it adds `%LOCALAPPDATA%\SubMiner\bin` to your user `PATH`.

To reopen setup later, run `subminer app --setup` or launch the app with `--setup`.

Try [your first Yomitan lookup in mpv](/mpv-yomitan#try-a-lookup-with-your-own-subtitles) or [set up Anki and make your first card](/first-card#_2-prepare-anki).

### Play a video

```bash
subminer video.mkv
```

On Windows, double-click the **SubMiner mpv** shortcut or drag a video onto it.

The overlay appears over mpv, and the subtitle text becomes hoverable. See [Usage](/usage) for everyday use.

### Check your setup

```bash
subminer doctor
```

Look for the app and mpv paths. Doctor also checks your config, FFmpeg, FFprobe and optional tools. The mpv socket can say `not ready` when mpv is closed. If it stays that way during playback, see [Troubleshooting](/troubleshooting#diagnose-first).

## Anki setup

Follow [Mine your first word](/first-card#_2-prepare-anki) to install AnkiConnect, choose a note type, and enable Anki in the bundled dictionary. SubMiner sets the server address for Yomitan. You still need to select a deck and configure its card fields.

## Optional external subtitle sync engines

Skip this section for automatic sync. If you want to try another engine, run the command for that engine on your platform.

| Platform                | alass                     | ffsubsync                          |
| ----------------------- | ------------------------- | ---------------------------------- |
| Arch Linux              | `paru -S --needed alass`  | `paru -S --needed python-ffsubsync` |
| Ubuntu, Debian, Fedora  | `cargo install alass-cli` | `pip install ffsubsync`             |
| macOS                   | `brew install alass`      | `pip install ffsubsync`             |

Hold `Shift` and click **Sync** in the subtitle sidebar to choose the engine. If SubMiner cannot find it on `PATH`, set its [executable path](/configuration#subtitle-sync).

## Updates

```bash
subminer -u
```

The tray menu's **Check for Updates** also installs updates on Linux, macOS, and Windows. If the AppImage sits in a folder you cannot write to, SubMiner prints the command to run instead of asking for admin rights.

If you installed from the AUR, update through your package manager instead.

## Launching mpv yourself

The launcher and **SubMiner mpv** shortcut supply the IPC socket, load the plugin, and start the overlay. When you start mpv yourself, set up each part you need.

1. Start mpv with the socket that matches `mpv.socketPath`. For example, on Linux with the user-installed plugin, run the following command.

   ```bash
   mpv --input-ipc-server=/tmp/subminer-socket \
     --script="$HOME/.local/share/SubMiner/plugin/subminer/main.lua" "episode 01.mkv"
   ```

2. Press `y` then `s` in mpv to start SubMiner. Press `y` then `t` if the overlay is hidden. The [mpv plugin guide](/mpv-plugin#setup) covers other plugin locations and auto-start options.

If you only need the overlay, omit `--script` and run `subminer app --start --show-visible-overlay` in a second terminal. The socket alone does not load the plugin or start SubMiner.

Use `--input-ipc-server=/tmp/subminer-socket` on macOS. On Windows, use `--input-ipc-server=\\.\pipe\subminer-socket`. If you set a custom socket, use the same path in mpv, the plugin, and SubMiner.

## Manual launcher install

Use these if you skipped the launcher during setup. The launcher finds SubMiner in the usual install locations. For a custom location, set `SUBMINER_BINARY_PATH` to the app executable.

### Linux {#manual-launcher-install-linux}

```bash
wget https://github.com/ksyasuda/SubMiner/releases/latest/download/subminer -O ~/.local/bin/subminer
chmod +x ~/.local/bin/subminer
```

### macOS {#manual-launcher-install-macos}

```bash
sudo curl -fSL https://github.com/ksyasuda/SubMiner/releases/latest/download/subminer -o /usr/local/bin/subminer
sudo chmod +x /usr/local/bin/subminer
```

### Windows {#manual-launcher-install-windows}

Download `subminer.cmd` from [GitHub Releases](https://github.com/ksyasuda/SubMiner/releases/latest) and put it in a folder on your user `PATH`.

## Bundled Bun runtime {#bundled-bun-runtime}

The `subminer` command runs on a copy of [Bun](https://bun.sh) 1.3.5 that ships inside the app, so you do not need to install Bun. Bun is MIT licensed and statically links JavaScriptCore (LGPL 2.0) and TinyCC (LGPL 2.1). License texts and a `SOURCE.md` ship in the app under `resources/bun/licenses`, and each GitHub release includes `bun-v1.3.5-source.tar.gz` with the matching sources.

Continue to [your first card](/first-card) or [everyday usage](/usage).
