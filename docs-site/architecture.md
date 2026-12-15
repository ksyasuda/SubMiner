---
title: How SubMiner connects Electron, mpv, and the launcher
description: Follow startup, subtitle prefetch, and communication between SubMiner’s desktop app, launcher, and mpv plugin. Find the source modules for each step.
---

# Architecture

A contributor-facing map of how SubMiner is put together. The canonical internal guidance, including domain ownership and layering rules, is [`docs/architecture/README.md`](https://github.com/ksyasuda/SubMiner/blob/main/docs/architecture/README.md) in the repo.

SubMiner has three main components.

- The Electron app (`src/`) runs the overlay, settings windows, and integrations.
- The launcher CLI (`launcher/`) starts mpv and sends commands to the app.
- The Lua plugin (`plugin/subminer/`) runs inside mpv and connects player controls to SubMiner.

Inside the app, `src/main.ts` is a composition root. It owns wiring and state, and delegates behavior to small runtime and domain modules that can be tested without Electron or mpv.

## Project layout

```text
launcher/
  main.ts                 # entrypoint and command dispatch
  commands/               # one module per subcommand (playback, jellyfin, stats, sync, ...)
  config/                 # launcher config readers and CLI parser
plugin/subminer/          # mpv plugin; main.lua loads init.lua, which boots the other modules
src/
  main-entry.ts           # bootstrap wrapper that runs before main.js
  main.ts                 # composition root
  preload*.ts             # preload bridges (overlay, settings, stats, sync, Jellyfin setup)
  main/                   # main-process runtime modules and IPC/CLI wiring
    boot/                 # pre-ready boot helpers
    assemblies/           # per-domain assemblies main.ts builds once (startup, overlay, playback, mining, stats, Yomitan, shortcuts, session actions, plugins, subtitle generation, tray, first-run setup, YouTube, Jellyfin, AniList, settings, sync, dictionaries, overlay modals)
    runtime/composers/    # larger runtime clusters assembled for main.ts
    runtime/domains/      # domain barrels (startup, overlay, mpv, ipc, shortcuts, anilist, jellyfin, mining)
  core/services/          # focused services: mpv client, overlay, tokenizer, mining, integrations, stats
  core/utils/             # pure helpers
  shared/ipc/             # IPC channel constants and payload validators
  renderer/               # overlay renderer: subtitle rendering, input handlers, modals
  config/                 # definitions/ (defaults + option registries) and resolve/ (resolution pipeline)
  cli/                    # app CLI parsing and help output
  settings/, syncui/      # settings and sync windows
  window-trackers/        # Hyprland, Sway, X11, macOS, and Windows trackers
  anki-integration/       # AnkiConnect proxy and note-update workflow
  jimaku/, subsync/, tsukihime/  # integration helpers
  types/                  # shared domain types
stats/                    # stats dashboard UI (Vite)
vendor/                   # Yomitan, Hachidori, texthooker-ui, JLPT vocab
```

### Where to make changes

- mpv access is split into transport (`mpv-transport.ts`), protocol (`mpv-protocol.ts`), and property modules under `src/core/services/`.
- The renderer keeps `renderer.ts` to orchestration. Keyboard, mouse, and gamepad input live in `renderer/handlers/`, and each modal flow has its own file in `renderer/modals/`.
- Intro/outro detection runs in the app (`src/main/runtime/aniskip-runtime.ts`), which reads the file's chapters, asks AniSkip for what they lack, and drives mpv chapters and the skip key over the mpv IPC socket. The plugin does not handle it.

## Component diagram

The main process drives one primary overlay window plus modal surfaces. Primary and secondary subtitle layers render in the same overlay renderer, connected to the main process through `preload.ts`. The launcher runs separately. The Lua plugin runs inside mpv. Both can send commands to the app.

```mermaid
flowchart TB
  classDef entry fill:#c6a0f6,stroke:#494d64,color:#24273a,stroke-width:2px,font-weight:bold
  classDef comp fill:#b7bdf8,stroke:#494d64,color:#24273a,stroke-width:1.5px
  classDef svc fill:#8aadf4,stroke:#494d64,color:#24273a,stroke-width:1.5px
  classDef bridge fill:#f5a97f,stroke:#494d64,color:#24273a,stroke-width:1.5px
  classDef rend fill:#8bd5ca,stroke:#494d64,color:#24273a,stroke-width:1.5px
  classDef ext fill:#a6da95,stroke:#494d64,color:#24273a,stroke-width:1.5px
  classDef extrt fill:#eed49f,stroke:#494d64,color:#24273a,stroke-width:1.5px

  subgraph ExtRt["External Runtimes"]
    direction LR
    Launcher["Launcher CLI"]:::extrt
    Plugin["mpv Plugin"]:::extrt
  end

  Main["main.ts"]:::entry

  subgraph Comp["Composition"]
    direction LR
    Startup["Startup & Lifecycle"]:::comp
    Wiring["Runtime Wiring"]:::comp
    Composers["Domain Composers"]:::comp
  end

  subgraph Svc["Services"]
    direction LR
    Mpv["MPV Stack"]:::svc
    OverlaySvc["Overlay Manager"]:::svc
    Mining["Mining & Subtitles"]:::svc
    AnkiProxy["Anki Proxy"]:::svc
    Integrations["Integrations"]:::svc
    Tracking["Tracking"]:::svc
    Config["Config & Options"]:::svc
  end

  Bridge(["preload.ts"]):::bridge

  subgraph Rend["Renderer"]
    direction LR
    OverlayWin["Overlay Window"]:::rend
    UI["Subtitles & Modals"]:::rend
  end

  subgraph Ext["External Systems"]
    direction LR
    mpvExt["mpv"]:::ext
    AnkiExt["AnkiConnect"]:::ext
    JimakuExt["Jimaku"]:::ext
    TrackerExt["Window Tracker"]:::ext
    AnilistExt["AniList"]:::ext
    JellyfinExt["Jellyfin"]:::ext
    DiscordExt["Discord"]:::ext
  end

  Launcher -->|"CLI"| Main
  Plugin -->|"IPC"| mpvExt

  Main --> Comp
  Comp --> Svc

  Svc --> Bridge
  Bridge --> Rend

  mpvExt <-->|"socket"| Mpv
  AnkiExt <-->|"HTTP"| AnkiProxy
  JimakuExt <-->|"HTTP"| Integrations
  TrackerExt <-->|"platform"| OverlaySvc
  AnilistExt <-->|"HTTP"| Tracking
  JellyfinExt <-->|"HTTP"| Tracking
  DiscordExt <-->|"RPC"| Integrations

  style Comp fill:#363a4f,stroke:#494d64,color:#cad3f5
  style Svc fill:#363a4f,stroke:#494d64,color:#cad3f5
  style Rend fill:#363a4f,stroke:#494d64,color:#cad3f5
  style Ext fill:#363a4f,stroke:#494d64,color:#cad3f5
  style ExtRt fill:#363a4f,stroke:#494d64,color:#cad3f5
```

## Composition pattern

`src/main.ts` connects domain assemblies in `src/main/assemblies/` to services and event handlers. Each assembly owns its state and supplies the handlers for its part of the app. See the [domain map](https://github.com/ksyasuda/SubMiner/blob/main/docs/architecture/domains.md) and [layering rules](https://github.com/ksyasuda/SubMiner/blob/main/docs/architecture/layering.md) when adding a feature.

### IPC boundary

Declare channels in `src/shared/ipc/contracts.ts` and validate renderer payloads at the IPC boundary. See [IPC and runtime contracts](/ipc-contracts).

### Runtime state ownership

The [playback lifecycle](https://github.com/ksyasuda/SubMiner/blob/main/docs/architecture/playback-lifecycle.md) covers state transitions, startup, and shutdown.

## Playback startup flow

The launcher starts mpv with its IPC socket and the [bundled plugin](/mpv-plugin). The plugin can start SubMiner when a file loads. If SubMiner is already running, the launcher can attach through the [app control socket](/ipc-contracts#runtime-sockets) instead. For independent mpv sessions see [manual startup](/installation#launching-mpv-yourself).

## Program lifecycle

The desktop app selects a profile, loads settings, and connects to mpv. The overlay follows mpv's window and displays subtitles from the selected track. Closing SubMiner shuts down integrations and flushes watch history to SQLite.

## Subtitle prefetch

SubMiner prepares upcoming lines from a [text track](/subtitles) so the overlay can display them promptly. The current line takes priority. Seeking moves the prefetch window.

## Extension rules

- Add behavior to a service in `src/core/services/` or a focused module under `src/main/runtime/`. Keep new logic out of `main.ts`.
- For changes that span startup, overlay, mpv, or integration wiring, compose through `src/main/runtime/domains/` and `src/main/runtime/composers/` instead of wiring directly in `main.ts`.
- Add a cross-process channel in `src/shared/ipc/contracts.ts` first, validate it in `src/shared/ipc/validators.ts`, then wire the handler. See [IPC + runtime contracts](/ipc-contracts#add-a-new-ipc-action).
- Config is split by domain under `src/config/definitions/` and `src/config/resolve/`. Keep config changes in the matching domain file.
- Keep CLI flags and IPC channels stable unless a change is meant to break them.
- Add or update focused tests when a runtime boundary or contract changes, including malformed-payload tests for IPC.
