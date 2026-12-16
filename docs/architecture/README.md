<!-- read_when: locating a runtime or deciding which boundary a change crosses -->

# Architecture map

Status: active
Last verified: 2026-12-15
Owner: Kyle Yasuda
Read when: locating a runtime or deciding which boundary a change crosses

## Runtime boundaries

The [launcher](../../launcher/main.ts) reads configuration and starts or attaches
to playback. The [mpv plugin](../../plugin/subminer/main.lua) runs inside the player.
Electron controls playback over mpv JSON IPC. A separate app control socket routes
commands to a running instance. See [playback lifecycle](./playback-lifecycle.md).

The [entry process](../../src/main-entry.ts) establishes the profile before taking
the single-instance lock. Config bootstrap creates defaults only for a missing file.
[Main](../../src/main.ts) coordinates boot and builds the [domain assemblies](../../src/main/assemblies/).
Assemblies own state and supply typed handlers. Services in `src/core/services/`
implement behavior. Keep call sites direct and follow the [layering rules](./layering.md).

Renderer windows use [preload and IPC](./ipc-contracts.md). The stats dashboard
instead gets data over HTTP from the app or a detached daemon. User plugins run
in the main process and have a different trust boundary from the mpv Lua plugin.

## Find a subsystem

| Question | Guide |
| --- | --- |
| Which assembly, service or type owns a change? | [Domain ownership](./domains.md) |
| How does a cue reach the overlay and mining? | [Subtitle pipeline](./subtitle-pipeline.md) |
| Why is the first line late or clipped? | [Overlay priming](./subtitle-overlay-priming.md) |
| Which dictionary session and parser are active? | [Dictionary backends](./dictionary-backends.md) |
| When is a note ready for consumers? | [Mining lifecycle](./mining-lifecycle.md) |
| How do extensions load and unload? | [User plugins](./plugins.md) |
| Which process owns stats and how do records merge? | [Storage and sync](./stats-storage-and-sync.md) |
| How are chart series and rates computed? | [Trends data flow](./stats-trends-data-flow.md) |

## Installed launchers

[Managed launchers](../../src/main/runtime/managed-launcher.ts) and the platform
bootstrap generators use a private Bun runtime. Development uses system Bun.
The [build script](../../scripts/build-launcher.ts) produces `dist/launcher/`.

- macOS runs Bun and the CLI from app resources. Windows stages Bun in
  `%LOCALAPPDATA%\SubMiner\launcher-runtime/<version>` to avoid locking the updater's copy.
- Linux caches Bun, the matching CLI and licenses under
  `${XDG_DATA_HOME:-~/.local/share}/SubMiner/launcher`. A matching app fingerprint
  takes one stat and skips Electron. A missing or changed cache runs the packaged
  `launcher/prepare.cjs` through Electron's Node mode.
- Startup migrates recognized writable legacy launchers and refreshes managed
  payloads after app changes. A serialized update-state store tracks deferred paths.
  Acknowledge only successful or ineligible candidates. Busy Windows launchers and
  inaccessible paths remain pending for retry.

See [packaging](../workflow/packaging.md) for artifact checks.
