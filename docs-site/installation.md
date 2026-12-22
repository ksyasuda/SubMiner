---
title: Install SubMiner for mpv on Windows, macOS, and Linux
description: Install mpv and SubMiner on Windows, macOS, or Linux, finish first-run setup, and start looking up Japanese subtitles.
---

<script setup>
import { onMounted, ref } from 'vue';

const releases = 'https://github.com/ksyasuda/SubMiner/releases';
const latest = releases + '/latest';
const installer = ref({ windows: latest, portable: latest, mac: latest });

onMounted(async () => {
  try {
    const response = await fetch('https://api.github.com/repos/ksyasuda/SubMiner/releases/latest', {
      referrerPolicy: 'no-referrer',
    });
    if (!response.ok) return;
    const { assets } = await response.json();
    const download = (suffix) => {
      const url = assets.find((asset) => asset.name.endsWith(suffix))?.browser_download_url;
      return url?.startsWith(releases + '/download/') ? url : latest;
    };
    installer.value = {
      windows: download('.exe'),
      portable: download('-win.zip'),
      mac: download('.dmg'),
    };
  } catch {
    // Keep the release page links when GitHub is unavailable.
  }
});
</script>

# Installation

You only need [mpv](https://mpv.io) and SubMiner to start looking up Japanese subtitles. First-run setup walks you through adding a dictionary and can download FFmpeg automatically for card audio and screenshots.

Jump to your platform: [Windows](#windows) · [macOS](#macos) · [Linux](#linux) · [From source](#from-source).

If a download doesn't start, choose the file for your platform under **Assets** on [GitHub Releases](https://github.com/ksyasuda/SubMiner/releases/latest).

## 1. Install mpv and SubMiner {#_2-install-subminer}

### Windows {#windows}

Requires Windows 10 or later.

1. **Install mpv** with [winget](https://learn.microsoft.com/windows/package-manager/winget/) in PowerShell or Command Prompt:

   ```powershell
   winget install shinchiro.mpv
   ```

   Reopen the terminal and run `mpv --version` to confirm it is on `PATH`. If it says `not recognized`, find `mpv.exe` (usually in `%LOCALAPPDATA%\Programs\mpv`) and either add that folder to `PATH` or point to it during first-run setup.

   <details>
   <summary><b>Alternative: Scoop or manual mpv download</b></summary>

   **Scoop** (no admin rights, adds commands to `PATH`, and also packages `xz` for [TsukiHime](/tsukihime-integration)):

   ```powershell
   Set-ExecutionPolicy -ExecutionPolicy RemoteSigned -Scope CurrentUser
   Invoke-RestMethod -Uri https://get.scoop.sh | Invoke-Expression

   scoop bucket add extras
   scoop install extras/mpv
   ```

   **Manual download**:
   1. Download mpv from [mpv.io/installation](https://mpv.io/installation/) and unzip it into a permanent folder such as `C:\Tools\mpv`.
   2. Press `Win`, search for **Edit the system environment variables**, open **Environment Variables**, select **Path** under **User variables**, and add the folder containing `mpv.exe`.
   3. Open a new terminal and run `mpv --version`.

   </details>

2. **Install SubMiner**. Download and run the <a :href="installer.windows">Windows installer (.exe)</a> or extract the <a :href="installer.portable">portable Windows ZIP</a> to a permanent folder.

First-run setup can download FFmpeg, install the `subminer` command, and create a **SubMiner mpv** Start menu or desktop shortcut.

### macOS {#macos}

Requires macOS 12 (Monterey) or later. The release DMG is built for Apple Silicon. On an Intel Mac, build [from source](#from-source).

1. **Install mpv** with Homebrew:

   ```bash
   brew install mpv
   ```

2. **Install SubMiner**. Download the <a :href="installer.mac">macOS DMG for Apple Silicon</a>.
   1. Open the DMG and drag `SubMiner.app` into `/Applications`.
   2. If macOS blocks the app on first launch, right-click it and choose **Open**, or run:

      ```bash
      xattr -d com.apple.quarantine /Applications/SubMiner.app
      ```

   3. Open **System Settings > Privacy & Security > Accessibility** and enable SubMiner (add it if it is missing). On macOS 27 this list is named **Device Control and Data Access**. SubMiner uses it to track the mpv window. Without it, SubMiner falls back to a basic window lookup that cannot tell when mpv is minimized.

First-run setup can download FFmpeg and install the `subminer` terminal command for you.

### Linux {#linux}

SubMiner tracks the mpv window differently depending on your desktop:

- **Hyprland**: supported natively through `hyprctl`.
- **Sway**: supported natively through `swaymsg`.
- **Anything else** (X11, GNOME, KDE Plasma, other Wayland compositors): mpv and SubMiner must run under X11 or Xwayland. Install `xdotool` and `xwininfo`. The `subminer` command picks X11 automatically, or you can pass `--backend x11`.

#### Arch Linux (AUR) {#arch-aur}

[`subminer-bin`](https://aur.archlinux.org/packages/subminer-bin) includes the AppImage and the `subminer` command.

```bash
sudo pacman -S --needed mpv
paru -S subminer-bin
# Only for desktops other than Hyprland or Sway
sudo pacman -S --needed xdotool xorg-xwininfo
```

#### Other Linux distros (AppImage) {#linux-appimage}

Install `mpv` (and `fuse2` if your distro does not ship it for AppImages).

<details>
<summary><b>Ubuntu / Debian and Fedora mpv commands</b></summary>

**Ubuntu / Debian**:

```bash
sudo apt install mpv
# Only for desktops other than Hyprland or Sway
sudo apt install xdotool x11-utils
```

**Fedora**:

```bash
sudo dnf install mpv
# Only for desktops other than Hyprland or Sway
sudo dnf install xdotool xorg-x11-utils
```

</details>

Download the [SubMiner AppImage](https://github.com/ksyasuda/SubMiner/releases/latest/download/SubMiner.AppImage) to `~/.local/bin/` and make it executable. These commands do both.

```bash
mkdir -p ~/.local/bin
wget https://github.com/ksyasuda/SubMiner/releases/latest/download/SubMiner.AppImage -O ~/.local/bin/SubMiner.AppImage
chmod +x ~/.local/bin/SubMiner.AppImage
```

First-run setup can download FFmpeg and install the `subminer` command for you.

### From source {#from-source}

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

## 2. Launch and first-run setup {#_3-launch-and-first-run-setup}

Start SubMiner. The setup window opens on first launch.

- **Windows**: run SubMiner from the Start menu
- **macOS**: open `SubMiner.app` from `/Applications`
- **Linux (AUR)**: `subminer app --setup`
- **Linux (AppImage)**: `~/.local/bin/SubMiner.AppImage --setup`

The top of the window shows what you need to finish setup:

1. **Config file.** Created automatically at `~/.config/SubMiner/config.jsonc` (Linux and macOS) or `%APPDATA%\SubMiner\config.jsonc` (Windows).
2. **Dictionaries.** Select **Jitendex**, **JMdict**, or both for English definitions. **Jiten** adds optional frequency ranks. Click **Install selected** or use **Import ZIP** for your own [term dictionary](/dictionaries). SubMiner checks for a real definition after import. For manual setup, choose **Open Yomitan Settings** or **Open Hachidori Settings**. Return to setup to check again.

For local dictionaries, **Finish setup** requires a config file and an enabled term dictionary. Frequency ranks alone cannot provide definitions. Before finishing, scroll down to **Optional setup** if you want any of these:

- **FFmpeg.** Needed for Anki audio clips, screenshots, embedded subtitle extraction, and audio-based subtitle sync. If `ffmpeg` and `ffprobe` are already on your `PATH`, there is nothing to do. Otherwise **Download FFmpeg** saves a static build next to your config file under `tools/ffmpeg/`. A system install always takes priority.
- **mpv path and shortcuts** (Windows only). Specify the full path to `mpv.exe` if needed, or create a **SubMiner mpv** Start menu or desktop shortcut.
- **The `subminer` command.** Installs the terminal launcher onto your `PATH` (uses `~/.local/bin` on Linux/macOS if no writable `PATH` folder is found, or `%LOCALAPPDATA%\SubMiner\bin` on Windows).

To reopen setup later, run `subminer app --setup` or launch the app with `--setup`.

### Play a video

- **Windows**: double-click the **SubMiner mpv** shortcut or drag a video onto it.
- **Terminal (all platforms)**:

  ```bash
  subminer video.mkv
  ```

The overlay appears over mpv, and the subtitle text becomes hoverable.

To browse your video folders and resume shows, open [Home](/home) from your applications or Start menu, or run `subminer app`.

### Check your setup

```bash
subminer doctor
```

Doctor checks the app, mpv, config, FFmpeg, FFprobe, and optional tools. The mpv socket can say `not ready` when mpv is closed. If it stays that way during playback, see [Troubleshooting](/troubleshooting#diagnose-first).

**Next steps:**
- Want to make Anki cards? Continue to [Your first card](/first-card).
- Only want word lookups without Anki? See [Yomitan in mpv](/mpv-yomitan) or [Everyday usage](/usage).

## 3. Optional tools

You do not need any of these to get started. [Automatic subtitle sync](/subtitle-sync) is built in, and first-run setup handles FFmpeg. Install optional tools only for the features you use:

| Tool                     | Needed for                                                                                               | Platforms    |
| ------------------------ | -------------------------------------------------------------------------------------------------------- | ------------ |
| ffmpeg                   | Audio clips, screenshots, embedded subtitle extraction, and audio subtitle sync (if not downloaded in setup). | All     |
| MeCab + mecab-ipadic     | More accurate N+1, JLPT, and frequency highlighting.                                                     | All          |
| yt-dlp                   | [YouTube](/youtube-integration) and [other supported URLs](/usage#other-urls).                           | All          |
| xz                       | [TsukiHime](/tsukihime-integration) subtitle downloads (most Linux distros include it).                  | All          |
| guessit                  | Better title, season, and episode detection for [AniSkip](/aniskip-integration) and [AniList](/anilist-integration). | All |
| fzf, rofi                | Interactive file pickers in the `subminer` command (`rofi` is Linux only).                               | Linux, macOS |
| chafa, ffmpegthumbnailer | Thumbnail previews in the pickers.                                                                       | Linux, macOS |
| whisper.cpp              | Local [Japanese subtitle generation](/subtitle-generation) from audio.                                   | All          |

<details>
<summary><b>Install commands by platform</b></summary>

**Windows (winget / Scoop)**:

```powershell
winget install Gyan.FFmpeg
winget install yt-dlp.yt-dlp
# With Scoop (includes xz):
scoop install main/ffmpeg main/yt-dlp main/xz
```

For MeCab on Windows, install [MeCab for Windows](https://taku910.github.io/mecab/#download) with the UTF-8 dictionary.

**macOS (Homebrew)**:

```bash
brew install ffmpeg mecab mecab-ipadic
brew install yt-dlp fzf chafa ffmpegthumbnailer
```

If you install MeCab, make sure `mecab` is on your `PATH` (`/opt/homebrew/bin` on Apple Silicon, `/usr/local/bin` on Intel).

**Arch Linux**:

```bash
sudo pacman -S --needed ffmpeg yt-dlp fzf rofi chafa ffmpegthumbnailer
paru -S --needed mecab-git mecab-ipadic
```

**Ubuntu / Debian**:

```bash
sudo apt install ffmpeg mecab libmecab-dev mecab-ipadic-utf8 yt-dlp fzf rofi chafa ffmpegthumbnailer
```

**Fedora**:

```bash
sudo dnf install ffmpeg mecab mecab-ipadic yt-dlp fzf rofi chafa ffmpegthumbnailer
```

</details>

## Updates

```bash
subminer -u
```

The tray menu's **Check for Updates** also installs updates on Linux, macOS, and Windows. If the AppImage sits in a folder you cannot write to, SubMiner prints the command to run instead of asking for admin rights.

If you installed from the AUR, update through your package manager instead.

## Launching mpv yourself

The launcher and **SubMiner mpv** shortcut supply the IPC socket, load the plugin, and start the overlay. When you start mpv yourself, set up each part you need.

1. Start mpv with the socket that matches `mpv.socketPath`. For example, on Linux with the user-installed plugin:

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

Download [`subminer.cmd`](https://github.com/ksyasuda/SubMiner/releases/latest/download/subminer.cmd) and put it in a folder on your user `PATH`.

## Bundled Bun runtime {#bundled-bun-runtime}

The `subminer` command runs on a copy of [Bun](https://bun.sh) 1.3.5 that ships inside the app, so you do not need to install Bun. Bun is MIT licensed and statically links JavaScriptCore (LGPL 2.0) and TinyCC (LGPL 2.1). License texts and a `SOURCE.md` ship in the app under `resources/bun/licenses`, and each GitHub release includes `bun-v1.3.5-source.tar.gz` with the matching sources.
