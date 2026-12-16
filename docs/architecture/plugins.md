<!-- read_when: changing the plugin API, activation, events or plugin-owned UI -->

# User plugin lifecycle

Status: active
Last verified: 2026-12-15
Owner: Kyle Yasuda
Read when: changing the plugin API, activation, events or plugin-owned UI

User plugins execute **without a sandbox** in Electron's main process. The
[mpv Lua plugin](../../plugin/subminer/main.lua) has a separate lifecycle.
Keep [the public v1 types](../../src/plugin-api.ts) standalone. Internal mpv
event and session-action types derive from them. Reconcile API changes with the
[author guide](../../docs-site/plugins.md) and [examples](../../assets/plugins/).

## Load and dispatch

1. The [assembly](../../src/main/assemblies/plugins.ts) builds the host.
   App-ready starts it after logging is configured. For each enabled ID in
   `plugins`, the [host](../../src/core/services/plugins/plugin-host.ts) reads
   `<config>/plugins/<id>/plugin.json` and [validates the manifest](../../src/core/services/plugins/manifest.ts),
   including an optional API version, before loading code.
2. The host creates `ctx.dataDir` under `<config>/plugin-data/<id>/` and
   calls `activate(ctx)` with a bounded wait. A cold-start action waits only
   for its target plugin's load. Both `--plugin-action <id>/<name>` and
   `__plugin-action:<id>/<name>` route through the `runPluginAction` session action.
3. The playback assembly attaches each replacement mpv client. Keep listeners
   on the host across replacement. [Media state](../../src/core/services/plugins/media-state.ts)
   assigns playback IDs even for repeated loads of the same path. Awaitable
   `ctx.mpv.request` uses the existing request/response transport.

## Owned resources

- Guard callbacks so failures stay local. [Exec](../../src/core/services/plugins/exec.ts)
  launches without a shell and drops AppImage's `LD_LIBRARY_PATH`.
- `ctx.anki.invoke` calls the effective AnkiConnect endpoint once. The
  `card-mined` event comes from the [mining completion path](./mining-lifecycle.md#completion-contract).
- [Plugin windows](../../src/main/runtime/plugin-window-runtime.ts) are keyed
  by plugin and HTML path. Reopening raises the existing window above the overlay.
- The [panel runtime](../../src/main/runtime/plugin-panel-runtime.ts) owns one
  `plugin-panel` modal. Replacing it aborts the previous handle. Updates carry
  `panelId` to both overlay windows. The renderer's open acknowledgement triggers
  another send of the latest content to cover updates during startup.

## Shutdown

Unload plugins at `will-quit` before tearing down their dependencies. Abort
`ctx.signal` first, then bound the combined wait for loading and deactivation.
The host disposes subscriptions, timers and UI even if cleanup fails. Use
`ctx.onDispose` for outside resources. Registrations after abort dispose immediately.
[Host tests](../../src/core/services/plugins/plugin-host.test.ts) exercise these races.
