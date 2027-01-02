## Highlights
### Breaking Changes
- **Electron 45**:
  - SubMiner now requires macOS 13 Ventura or later.
  - On macOS 12, stay on v0.24.0. SubMiner still offers this update there, but installing it fails with "Please check update first".
  - On every platform, v0.24.0 and older can't open your profile once v0.25.0 has. Back it up first if you may want to go back.

### Fixed
- **Known Words and Stats**:
  - Known-word percentages now follow the same rules on every page and match the overlay's known-word colors.
  - Titles, episodes, and Overview show how much of the vocabulary you've seen you know. Sessions show a percentage instead of a count.
  - Word totals and words per minute now count every subtitle word. Lookup rates are per 100 vocabulary words, so they read higher than before.
  - Vocabulary no longer misses some common words, and conjugated words are recognized as known when the Anki card is in kana.
- **Stats Sync**: The stats database upgrades automatically. Update and open SubMiner on every machine before syncing again.
- **Anki Cards**:
  - Kiku and Senren grouping keeps both cards when the kept card can't hold everything, and no longer drops captions or text next to images.
  - Hachidori's Overwrite now adds only media and MiscInfo, and never groups or deletes the existing card.
  - `ankiConnect.deck` now limits duplicate checks, grouping, and card filling to that deck and its subdecks.
  - When Anki rejects a new card, SubMiner no longer fills in an unrelated recent card.
- **AnkiConnect Proxy**: Only browser extensions and pages served from this computer can use the proxy now. Other websites must connect to AnkiConnect directly. Interrupted or oversized requests no longer crash SubMiner.
- **YouTube**:
  - On Windows, videos play at full quality instead of 360p, and videos that failed with a 403 error now play.
  - On Windows, YouTube videos now work with stats tracking, the subtitle picker, and background media for cards.
  - On all platforms, mpv started by SubMiner now uses the yt-dlp binary set in `SUBMINER_YTDLP_BIN`.
- **Jellyfin**:
  - A desktop notification now explains why when mpv can't open a video.
  - On macOS, mpv can play from a local network server when SubMiner was opened from Finder, the Dock, or Spotlight.
  - The macOS Local Network prompt no longer names another app, and allowing access no longer leaves connections blocked.
- **Home**:
  - A loading screen appears while your shows load, instead of a brief flash of the setup screen.
  - Home reports when it can't reach Jellyfin and offers a Retry button.
  - On macOS, reopening SubMiner from Finder or the Dock after closing Home opens Home again.
- **Hidden Overlay**: On macOS and Windows, a hidden overlay no longer blocks clicks on the screen beneath it.
- **Security Updates**: The `subminer` command now bundles Bun 1.4.5 for security fixes, and the local texthooker server serves only files inside its own folder.

## What's Changed

- fix(home): show loading and Jellyfin connection states instead of the setup panel by @ksyasuda in #360
- fix(anki): harden the local AnkiConnect proxy by @ksyasuda in #361
- fix(anki): protect existing cards when grouping and overwriting by @ksyasuda in #362
- fix(texthooker): serve only files inside the texthooker folder by @ksyasuda in #363
- build!: update Electron from 43 to 45 by @ksyasuda in #364
- fix(launcher): update bundled Bun from 1.3.5 to 1.4.5 by @ksyasuda in #365
- fix(stats): use one known-word definition on every page by @ksyasuda in #371
- fix(youtube): play YouTube page URLs in mpv on Windows by @ksyasuda in #373
- fix(jellyfin): report when mpv cannot open a video by @ksyasuda in #374
- fix(jellyfin): let mpv reach local network servers on macOS by @ksyasuda in #375
- fix(stats): show every word in word totals by @ksyasuda in #376

## Installation

See the README and docs/installation guide for full setup steps.

## Assets

- Linux: `SubMiner.AppImage`
- macOS: `SubMiner-*.dmg` and `SubMiner-*.zip`
- Windows: `SubMiner-*.exe` and `SubMiner-*-win.zip`
- Optional extras: `subminer-assets.tar.gz`, the `subminer` launcher, and the Windows `subminer.cmd` launcher
- Bun corresponding source: `bun-v1.4.5-source.tar.gz` and its `.sha256` file

Both launcher downloads use Bun included with the SubMiner app. Download `subminer` on Linux or macOS and `subminer.cmd` on Windows.

The app bundles an unmodified Bun 1.4.5 runtime. Bun is MIT licensed and statically links JavaScriptCore (LGPL 2.0) and TinyCC (LGPL 2.1). License texts and third-party notices ship inside the app under `resources/bun/licenses`, and the source archive above contains the matching Bun, WebKit, and dependency sources for relinking.
