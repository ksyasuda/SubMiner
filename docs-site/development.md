---
title: Build and test SubMiner from source
description: Set up Bun and the Git submodules, run the Electron overlay locally, and choose the right build and test commands for your changes.
---

# Building and testing

Build, run, and test SubMiner from source. Architecture and workflow rules live in the repo's internal docs, starting at [`docs/README.md`](https://github.com/ksyasuda/SubMiner/blob/main/docs/README.md). Module boundaries and layering rules are in [`docs/architecture/README.md`](https://github.com/ksyasuda/SubMiner/blob/main/docs/architecture/README.md). The lane-by-lane test guide is [`docs/workflow/verification.md`](https://github.com/ksyasuda/SubMiner/blob/main/docs/workflow/verification.md).

## Prerequisites

- [Bun](https://bun.sh), at the version pinned in `package.json`
- A system `lua` interpreter for the mpv plugin tests (`bun run test:launcher`, `bun run test:env`)
- macOS only: `bun run build` compiles Swift window and controller helpers. Set `SUBMINER_SKIP_MACOS_HELPER_BUILD=1` to skip it.

## Setup

```bash
git clone --recurse-submodules https://github.com/ksyasuda/SubMiner.git
cd SubMiner
make deps
```

`make deps` initializes submodules and installs dependencies for the root, `stats/`, and `vendor/texthooker-ui`. The Yomitan submodule installs its own dependencies during `bun run build`.

## Build

```bash
bun run build               # app build, including Yomitan and Hachidori
make build-linux            # Linux AppImage
make build-macos            # macOS DMG + ZIP (signed if configured)
make build-macos-unsigned   # macOS DMG + ZIP (unsigned)
make build-launcher         # launcher only, output: dist/launcher/subminer
```

For Windows, follow the [installer and ZIP build steps](/installation#from-source).

The launcher source is `launcher/*.ts`. `dist/launcher/subminer` is generated, so never edit it by hand. The repo-root `./subminer` is a stale path and verification rejects it. `make install-linux` and `make install-macos` copy from `dist/launcher/subminer`. To check the launcher build:

```bash
make build-launcher
bun dist/launcher/subminer.js --help >/dev/null
bash scripts/verify-generated-launcher.sh
```

## Run locally

```bash
bun run dev                                  # build, then launch with --start --dev
make dev-watch                               # watch TS + renderer and relaunch Electron
make dev-watch-macos                         # same, forcing --backend macos
bun run electron . --start --dev --log-level debug   # verbose launch of an existing build
bun run electron . --background --dev         # tray/background mode
```

Development and debug launches use a separate `SubMiner-dev` profile so runtime experiments cannot modify the installed app's configuration or Yomitan dictionaries. To intentionally use the production profile for a development launch, set `SUBMINER_USE_PRODUCTION_PROFILE=1`. Use that override only after backing up the profile.

Launch source builds through `bun run dev` or `bun run electron`. SubMiner refuses to load its profile when the running Electron major differs from the version pinned by the repository.

To test through the mpv plugin without exporting `SUBMINER_BINARY_PATH` each time, point `mpv.subminerBinaryPath` in your config at the dev script. The launcher passes it to the plugin at runtime:

```json
{
  "mpv": {
    "subminerBinaryPath": "/absolute/path/to/SubMiner/scripts/subminer-dev.sh"
  }
}
```

## Test

Use the [verification guide](https://github.com/ksyasuda/SubMiner/blob/main/docs/workflow/verification.md) to choose a test command for your change and run the full handoff checks before submitting substantial work.

- `bun run test:fast` covers the app source, launcher units, and scripts. The runner batches files in parallel and retries failing batches one file at a time. Use `--per-file` with the lane runner for strict isolation.
- `bun run test:env` covers launcher smoke, the Lua plugin, and SQLite storage.
- For overlay or mining changes, run `bun run build` followed by `bun run test:e2e`. The harness uses a temporary profile, real mpv, and a mock AnkiConnect. See [end-to-end prerequisites](https://github.com/ksyasuda/SubMiner/blob/main/docs/workflow/verification.md#headless-end-to-end-harness).
- For the dashboard, run `bun run test:stats`. For public docs, see [Documentation site](#documentation-site).

## Format

```bash
make pretty               # format the maintained source and stats files
bun run format:check:src  # check the same set without writing
```

`bun run format` runs Prettier over the whole repo. Use it only when you mean to.

## Config generation

```bash
bun run electron . --generate-config   # write a default config to ~/.config/SubMiner/config.jsonc (%APPDATA%\SubMiner\config.jsonc on Windows)
bun run generate:config-example        # regenerate config.example.jsonc from the defaults
```

`make generate-config` and `make generate-example-config` wrap the same commands.

Config definitions are split by domain under `src/config/definitions/`:

- defaults: `defaults-*.ts`
- option metadata: `options-*.ts`
- generated template sections and comments: `template-sections.ts`

`src/config/definitions.ts` composes them into the public API (`DEFAULT_CONFIG`, registries, template export). A new key also needs a resolver entry under `src/config/resolve/`, or the resolved config keeps the default.

## Documentation site

The user docs live in `docs-site/` (VitePress).

```bash
bun --cwd docs-site install
bun run docs:dev      # dev server at http://localhost:5173
bun run docs:test     # docs regression tests (links, pinned strings)
bun run docs:build    # production build into docs-site/.vitepress/dist
bun run docs:preview  # preview the build at http://localhost:4173
```

Run `bun run docs:test` and `bun run docs:build` whenever you change `docs-site/`.

See the [site README](https://github.com/ksyasuda/SubMiner/blob/main/docs-site/README.md) for versioned builds, archives, and deployment.

## Makefile targets

Run `make help` for the full list.

| Target                      | Description                                                  |
| --------------------------- | ------------------------------------------------------------ |
| `make deps`                 | Init submodules and install root, stats, and texthooker deps |
| `make build`                | Build the platform package for the current OS                |
| `make build-linux`          | Build the Linux package                                      |
| `make build-macos`          | Build the signed macOS package                               |
| `make build-macos-unsigned` | Build the unsigned macOS package                             |
| `make build-launcher`       | Generate the launcher in `dist/launcher/`                    |
| `make install`              | Install platform artifacts (wrapper, theme, AppImage or app) |
| `make pretty`               | Run scoped Prettier formatting                               |
| `make generate-config`      | Generate a default config                                    |

## Contributor notes

- See [Architecture](/architecture) for module boundaries and [IPC + runtime contracts](/ipc-contracts) before adding IPC channels.
- `src/core/services/overlay-manager.ts` owns overlay window and visibility state.
- In `src/main/` modules, pass simple dependencies as inline objects. Add a helper or adapter only when it adapts, validates, or gets reused.
- Packaged Linux desktop launches pass `--background` through `build.linux.executableArgs` in `package.json`.

## Environment variables

| Variable                           | Description                                                      |
| ---------------------------------- | ---------------------------------------------------------------- |
| `SUBMINER_APPIMAGE_PATH`           | SubMiner app binary the launcher uses for playback               |
| `SUBMINER_BINARY_PATH`             | Alias for `SUBMINER_APPIMAGE_PATH`                               |
| `SUBMINER_ROFI_THEME`              | rofi theme for the launcher picker                               |
| `SUBMINER_MPV_PLUGIN_PATH`         | mpv plugin directory the launcher injects                        |
| `SUBMINER_LOG_LEVEL`               | App log level (`debug`, `info`, `warn`, `error`)                 |
| `SUBMINER_MPV_LOG`                 | Shared mpv/app log file path                                     |
| `SUBMINER_JELLYFIN_ACCESS_TOKEN`   | Jellyfin access token, used before the stored encrypted session  |
| `SUBMINER_JELLYFIN_USER_ID`        | Jellyfin user ID                                                 |
| `SUBMINER_SKIP_MACOS_HELPER_BUILD` | Set to `1` to skip the macOS helper build during `bun run build` |
