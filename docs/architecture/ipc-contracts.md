<!-- read_when: changing renderer calls, preload APIs, session bindings or socket routing -->

# IPC contracts

Status: active
Last verified: 2026-12-15
Owner: Kyle Yasuda
Read when: changing renderer calls, preload APIs, session bindings or socket routing

## Pick the boundary

| Caller | Transport | Owner |
| --- | --- | --- |
| Overlay renderer | Electron IPC through [preload](../../src/preload.ts) | [IPC service](../../src/core/services/ipc.ts) and [Anki and Jimaku](../../src/core/services/anki-jimaku-ipc.ts) |
| Settings and sync windows | Window-specific preload bridges | [Settings](../../src/main/runtime/config-settings-ipc.ts) and [sync handlers](../../src/main/runtime/sync-ui-ipc-handlers.ts) |
| Stats dashboard | [HTTP contract](../../src/types/stats-http-contract.ts) | [Stats server](./stats-storage-and-sync.md). Native window functions stay in [stats preload](../../src/preload-stats.ts). |
| Launcher or plugin targeting the app | App control socket carrying CLI arguments | [CLI runtime](../../src/main/cli-runtime.ts) |
| Player | mpv JSON IPC socket carrying commands and property events | [Playback assembly](../../src/main/assemblies/playback.ts) |

The [socket reference](../../docs-site/ipc-contracts.md#runtime-sockets) lists platform
names. Follow [playback startup](./playback-lifecycle.md#playback-startup-flow)
when a command works inside Electron but fails from the launcher.

## Desktop Home

The sandboxed [Home preload](../../src/home/preload.ts) invokes `home:action` and
`home:poster` on the [window](../../src/main/home/window.ts) and receives
`home:update` events. [Home types](../../src/home/types.ts) define the payloads.
The [library](../../src/main/home/library.ts) sends `episodeProgress` by local path
independently of the show's `watching` target. A reset replaces all markers.
Subsequent updates carry changed paths only, with `null` clearing a marker.
Home shows its loading state until `ready` resolves and the `jellyfinCards` state
leaves `loading`, so the setup panel never stands in for content on its way. The
state is `failed` only when every Jellyfin shelf request fails.

Embedded Settings uses the same preload as standalone Settings. The
[Settings assembly](../../src/main/assemblies/settings.ts) accepts either live main frame.
The [Jellyfin tab](../../src/main/home/jellyfin.ts) restricts navigation to its configured
origin. Its isolated [preload](../../src/home/jellyfin-preload.ts) can request the
one-time `home:jellyfin-login` response only from the expected main document.
When automatic casting is active, the response includes the local controllable
session ID for Jellyfin Web’s `autocastPlayerId`. The tab uses a separate device
ID so Jellyfin Web can see the desktop player.

## Trace a renderer action

1. Start at [channel names](../../src/shared/ipc/contracts.ts) and the narrow
   [bridge API](../../src/types/runtime.ts). Check the sender and receiver together.
   Pair `invoke` with `handle`, `send` with `on`, and main events with renderer
   subscriptions. A channel group alone does not guarantee its transport.
2. Expose only the needed method through the correct preload. For events that
   can arrive before the renderer subscribes, check [queued listeners](../../src/preload-ipc-listeners.ts)
   and how the window disposes subscriptions.
3. Treat renderer input as unknown. Validate before dispatch with
   [shared parsers](../../src/shared/ipc/validators.ts) or the owning handler's
   parser. Check the sender for window-specific operations. Keep failure handling
   consistent with the caller's contract.
4. Supply dependencies from the owning assembly through an [IPC slice](../../src/main/assemblies/slices.ts).
   [Main](../../src/main.ts) composes slices and checks handler completeness.
   Follow the [registration path](../../src/main/ipc-runtime.ts) and
   [layering rules](./layering.md) when introducing a new dependency.
5. Exercise valid and malformed inputs at the [handler boundary](../../src/core/services/ipc.test.ts).
   Test observable renderer behavior when the response changes.

For example, `dispatchSessionAction` invokes `IPC_CHANNELS.command.dispatchSessionAction`.
The handler parses the action ID and payload with `parseSessionActionDispatchRequest`,
rejects invalid requests and delegates to the [session action assembly](../../src/main/assemblies/session-actions.ts).
A malformed fire-and-forget mpv command is dropped instead.

## Binding discovery

Session key sequences reserve prefixes used by configured and built-in overlay keys.
The [runtime](../../src/main/runtime/session-bindings-runtime.ts) adds active mpv
bindings, ignoring no-op `ignore` entries. It publishes effective bindings to
the plugin artifact and renderer through `session-bindings:changed`.

Automatic mpv keyboard discovery uses the `get-mpv-input-bindings` IPC request and
`MpvInputBindingsSnapshot` in `src/types/session-bindings.ts`.
`src/main/runtime/mpv-input-bindings.ts` queries the connected player and preserves
configured keys, including disabled entries. `src/shared/mpv-input-bindings.ts`
validates discovered keys and translates browser input. The renderer's
`handlers/mpv-input-forwarding.ts` keeps the session lookup, coalesces asynchronous
refreshes, and releases held keys on blur or disposal. Discovered `WHEEL_*` bindings forward
as `keypress <key> <notches>` (Chromium reports 120 px per notch), which matches mpv's own
precise-scroll scaling. `MBTN_*` buttons forward as held `keydown`/`keyup` when mpv binds the
button or its `_DBL` variant, so mpv synthesizes double-clicks itself. Configured keybindings and
the built-in right-click pause run first. Forwarding is the only way pointer input reaches mpv on
Hyprland, where the overlay cannot be made click-through. `handlers/keyboard.ts` runs
this fallback after SubMiner controls and refreshes on startup, a delayed startup
pass, focus, binding reload, and the `mpv-input-bindings:changed` event. Main sends
that event from `session-bindings-runtime.ts` when mpv's discovered key set changes,
including the first discovery after connecting, because the overlay often loads
before mpv connects and the compiled session bindings may not change. Discovery does not enter compiled session bindings,
the plugin artifact, persistent config, or session help.

## Sidebar state

The subtitle sidebar consumes parsed cues through `SubtitleSidebarSnapshot`. Its `sourceKey`
identifies the media and subtitle source so renderer selections are invalidated on source changes,
including changes whose cue text and timings are identical. While open, the sidebar polls the
cheap `SubtitleSidebarPlaybackState` (cached time, current line, `sourceKey`, `cuesRevision` with no
mpv round-trips) every 80 ms for active-cue tracking. It fetches the full snapshot, which resolves
the source over mpv IPC and carries every cue plus config, only on open, config reload, a
`sourceKey`/`cuesRevision` change, and a ~2 s fallback. Native selection and clean clipboard
serialization live in `src/renderer/modals/subtitle-sidebar-selection.ts`. Electron lets standard
Copy input reach the renderer, where sidebar selection takes priority over the live-subtitle binding.
The preload bridge writes selections through Electron's clipboard API so copying does not depend
on Chromium document focus or require activating the overlay window.
