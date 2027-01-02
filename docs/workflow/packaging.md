<!-- read_when: changing platform builds, release assets or updater behavior -->

# Packaging and distribution

Status: active
Last verified: 2026-12-15
Owner: Kyle Yasuda
Read when: changing platform builds, release assets or updater behavior

Use the [release checklist](../RELEASING.md) for the order of operations.

## Package contents checks

Stable and prerelease workflows share `.github/workflows/package-release.yml`.
Both callers explicitly pass the five required macOS signing/notarization
secrets plus the optional `SUBMINER_TMDB_API_KEY`. The build stages the key
in `dist/bundled-integration-keys.json`. Without it users supply `tmdb.apiKey`.
`GITHUB_TOKEN` remains automatically available to the reusable workflow.
Each platform verifies its ASAR and external resources before signing. Missing
runtime assets, foreign SQLite/Koffi binaries, duplicate UI fonts, demo media,
source maps, TypeScript files, and nested test or fixture directories fail the build.
Current targets are Linux x64, macOS arm64, and Windows x64.

macOS packaging gives the main executable its own `LC_UUID` before signing
([macos-executable-uuid.cjs](../../scripts/macos-executable-uuid.cjs)). Stock Electron's UUID is
shared by every app on the same release, and macOS uses it to match Local Network permission.
Check a build with `dwarfdump --uuid`.

The runtime allowlist includes `dist/`, `stats/dist/`, and
`vendor/texthooker-ui/docs/` plus metadata, config example, and license. The
texthooker `docs/` directory is its built UI. Keep the positive `package.json`
pattern in platform `files` lists. Electron-builder otherwise treats an
exclusion-only platform list as a separate include-all matcher. Windows keeps
only its target Koffi binary. Other platforms omit Koffi. Desktop UIs share the
original M PLUS 1 TTF in `dist/fonts/`.

The shared workflow runs `bun run test:package <resources-directory>` with the
pinned Electron runtime and temporary user data. On headless Linux, prefix it
with `xvfb-run -a`. This checks packaged SQLite, Windows FFI loading/polling,
texthooker serving, Yomitan loading, UI assets, and Japanese font loading.
Standalone pages lack app IPC handlers and can log related errors. This check
does not replace an installed app session.

Before shipping packaging changes, check each platform's installed app
for startup and mpv tracking, dictionary lookup and stroke orders, settings/sync UI,
stats persistence, sentence mining with AnkiConnect, and updating from the prior
release. Preserve Electron locales, graphics fallbacks, codecs, dictionaries,
license notices, updater metadata, and the macOS updater ZIP. Trim
files before signing and generating updater hashes, never from a signed app.

## Launcher and source archives

Run `bash scripts/verify-generated-launcher.sh` after a full build. It checks the
two wrappers, `subminer.js`, `prepare.cjs` and `version` under `dist/launcher/`.
Smoke the CLI with `bun dist/launcher/subminer.js --help`. Tagged CI publishes both
wrappers and covers them in `SHA256SUMS.txt`.

Tagged builds run `bun scripts/package-bun-source.mjs`. Check the corresponding
Bun source archive and its checksum alongside the binaries. A mismatch against
`packaging/bun/bun-source-manifest.json` in dependency pins, WebKit, source
checksums, patches or license files blocks publication.

## Distribution

- Both release workflows publish `subminer` for POSIX systems and `subminer.cmd`
  for Windows. Both locate a packaged app and use its private Bun runtime.
  The current corresponding-source archive is `bun-v1.4.5-source.tar.gz`.
- After stable publication the [AUR job](../../.github/workflows/release.yml)
  downloads the three assets directly by tag and uses `AUR_SSH_PRIVATE_KEY`.
  Failed downloads and SSH operations retry, then warn and skip. Check the
  published assets and AUR checkout before any authorized manual `git push aur master`.
- For documentation deployment and archived versions see [publishing](./documentation.md#publishing-between-releases).

## Platform updates

Publish updater metadata (`latest*.yml`) with both channels. Do not publish
blockmaps (`*.blockmap`): the app disables differential downloads, so nothing
reads them. Test prereleases with `updates.channel` set to `"prerelease"` on an
isolated installation. Stable checks skip beta and RC tags.

| Platform | Artifacts and transport |
| --- | --- |
| macOS | Squirrel uses `latest-mac.yml` and `SubMiner-<version>-mac.zip`. The DMG remains the installer. Metadata and full ZIP downloads go through `/usr/bin/curl`. |
| Windows | NSIS needs `latest.yml` and the installer. Keep `SubMiner-<version>-win.zip` as the portable fallback. Updater HTTP uses main-process fetch. |
| Linux | GitHub release metadata and downloads use `/usr/bin/curl`. |

These transport choices avoid crashes in Electron networking. Keep the unqualified
`SubMiner-<version>` basename for DMG and NSIS installers.

For an end-to-end macOS check, install the signed and notarized app in
`/Applications` or `~/Applications` and use a published feed. Local build
outputs outside those folders skip native checks. Manual tray and launcher
checks can still report newer releases via GitHub metadata.
