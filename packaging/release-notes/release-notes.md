## Highlights
### Breaking Changes
- **Stats Sync**: The stats database upgrades automatically to a new format. Update and open SubMiner on both machines before syncing again.

### Added
- **Home**:
  - Resume your last show, play a video, or browse a library built from local folders, with artwork and suggestions.
  - Open it from your applications or Start menu, or with `subminer app`.
  - Show pages track watched and unfinished episodes, and let you resume or play from the beginning.
  - Settings, Stats, and YouTube open as tabs inside Home.
- **Library Matching**: Home and Stats share titles, artwork, and corrections, with separate posters and AniList links for later seasons. Fix wrong matches by title or ID.
- **Jellyfin in Home**:
  - Choose **Set up Jellyfin** on Home to see Jellyfin progress, next episodes, and suggestions alongside local titles.
  - Pick which libraries appear, and set the new **Casting mode**, under Settings > Integrations > Jellyfin.
- **Anki Setup Assistant**: Choose a deck and note type, map fields, and test the setup before applying it to SubMiner and your dictionary. Open it from first-run setup or Settings > Mining & Anki.
- **Dictionary Setup**: Install Jitendex, JMdict, or both, import a ZIP, and verify a lookup for Yomitan or Hachidori. Open it from first-run setup or Settings > Integrations > Dictionary Lookup.

### Changed
- **Hachidori 0.6.0**: Words with many matches show their first result sooner, more compound words get per-kanji furigana, and popups no longer cover vertical text. Dictionaries also no longer appear lost when storage is slow to open after a crash.
- **Character Dictionary Cache**: SubMiner now keeps 10 character dictionaries on disk by default. To keep more, raise `anilist.characterDictionary.maxCached` before the next sync.
- **Stats Storage**: Stats and Home use less disk space through smaller, shared covers. Scheduled database cleanup now respects its interval across restarts and waits for playback to end.

### Fixed
- **Stats**:
  - Older words, including synced ones, no longer count as new every day.
  - Deleted sessions no longer reappear after playback stops.
  - Interrupted database upgrades roll back safely, and watch events stranded by older upgrades are recovered.
  - Episodes identified after playback keep their series vocabulary and card totals.
- **Mining**:
  - Cards keep the original audio track, subtitle range, and screenshot position if playback changes during creation.
  - Notifications now report missing fields, partial updates, and failed saves.
- **Jellyfin**: Casts on Windows no longer open mpv without a visible window. Downloaded subtitles stay available when you restart SubMiner during playback or switch episodes.
- **First-Run Setup**: Dictionary settings and Finish setup are easier to reach on short screens and Windows. Returning from dictionary settings updates the page without clearing unsaved edits.
- **Doctor**: `subminer doctor` now checks the same mpv that playback uses, tests its connection, and checks FFprobe.
- **Shortcut Warning**: Removed an incorrect startup warning asking you to rename `shortcuts.toggleVisibleOverlayGlobal`. No change is needed.

### Docs
- **New Guides**: Added guides for Home and the local library, the Anki Setup Assistant, using Yomitan in mpv, and making a first Anki card.
- **Setup Guides**: Installation is now organized by platform with direct downloads, simpler first-run steps, and instructions for installing and verifying dictionaries.
- **Docs Site**: Navigation and the homepage are reorganized, and broken links in the stable guides are fixed. The stable site now matches the released version exactly.

## What's Changed

- fix(anki): report partial card updates and skip media for missing fields by @ksyasuda in #343
- fix(setup): put dictionary actions first and refresh on return by @ksyasuda in #344
- fix(launcher): align doctor with mpv playback and check socket readiness by @ksyasuda in #345
- feat(setup): install dictionaries and verify lookups in Yomitan and Hachidori by @ksyasuda in #346
- feat(anki): guide users through Lapis and Kiku setup in Yomitan and Hachidori by @ksyasuda in #347
- docs: simplify user guides, navigation, and onboarding flow by @ksyasuda in #348
- fix(docs): repair stable guide links and check versioned builds on PRs by @ksyasuda in #349
- feat(desktop): add Home and share the media catalog with Stats by @ksyasuda in #350
- perf(stats): retire automatic known-word events and compact idle databases by @ksyasuda in #351
- fix(storage): make SQLite upgrades atomic and recover interrupted event migrations by @ksyasuda in #352
- feat(dictionary): limit cached character snapshots to 10 by default by @ksyasuda in #354
- feat(desktop): simplify Jellyfin casting and keep Home in the app switcher by @ksyasuda in #355
- fix(jellyfin): show mpv on Windows and retain loaded subtitles by @ksyasuda in #356
- chore(dictionary): update bundled Hachidori to upstream 0.6.0 by @ksyasuda in #357
- fix: remove bogus shortcut warning and repair millisecond word dates by @ksyasuda in #358

## Installation

See the README and docs/installation guide for full setup steps.

## Assets

- Linux: `SubMiner.AppImage`
- macOS: `SubMiner-*.dmg` and `SubMiner-*.zip`
- Windows: `SubMiner-*.exe` and `SubMiner-*-win.zip`
- Optional extras: `subminer-assets.tar.gz`, the `subminer` launcher, and the Windows `subminer.cmd` launcher
- Bun corresponding source: `bun-v1.3.5-source.tar.gz` and its `.sha256` file

Both launcher downloads use Bun included with the SubMiner app. Download `subminer` on Linux or macOS and `subminer.cmd` on Windows.

The app bundles an unmodified Bun 1.3.5 runtime. Bun is MIT licensed and statically links JavaScriptCore (LGPL 2.0) and TinyCC (LGPL 2.1). License texts and third-party notices ship inside the app under `resources/bun/licenses`, and the source archive above contains the matching Bun, WebKit, and dependency sources for relinking.
