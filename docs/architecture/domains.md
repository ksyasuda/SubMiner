<!-- read_when: finding the assembly, service or contract to change -->

# Domain ownership

Status: active
Last verified: 2026-12-15
Owner: Kyle Yasuda
Read when: finding the assembly, service or contract to change

## Runtime entry points

- [Desktop Home](../../src/main/home/window.ts) opens with `subminer app`. [Home](../../src/main/home/) owns tabs, folder scanning, matching and playback selection. Its [renderer](../../src/home/) receives library updates through window-scoped IPC.
- [Desktop entry](../../src/main-entry.ts) and [composition root](../../src/main.ts)
- [Launcher CLI](../../launcher/main.ts) and `launcher/commands/`
- [mpv Lua plugin](../../plugin/subminer/main.lua)
- [Overlay renderer](../../src/renderer/renderer.ts), `src/settings/` and `src/syncui/`
- [Stats dashboard](../../stats/src/) and [background runner](../../src/stats-daemon-runner.ts)

## Product and integration owners

Assembly names below are relative to [src/main/assemblies](../../src/main/assemblies/).
Start there for wiring. Follow the service or guide for behavior.

| Area | Assembly | Behavior and dependencies |
| --- | --- | --- |
| Boot and warmup | `startup.ts` | `src/main/boot/`, app-ready, headless known-word refresh, overlay prerequisites |
| Config and reload | `settings.ts` | `src/config/`, including [Anki resolution](../../src/config/resolve/anki-connect.ts) and its focused resolvers |
| Setup | `first-run-setup.ts` | `src/main/runtime/first-run-setup-*.ts`, [backend state](./dictionary-backends.md) |
| Dictionary setup | `first-run-setup.ts` | [Consent and retries](../../src/main/runtime/dictionary-onboarding.ts), [imports and verification](./dictionary-backends.md#startup-and-setup) |
| Anki Setup Assistant | `first-run-setup.ts`, `settings.ts` | [Setup and save](../../src/main/runtime/anki-setup.ts), [field mappings](../../src/shared/anki-setup.ts), [dictionary profiles](../../src/core/services/tokenizer/anki-setup-backend.ts) |
| Windows, visibility and pointer input | `overlay.ts`, `overlay-modals.ts` | `src/window-trackers/`, `src/core/services/overlay-*`, [overlay priming](./subtitle-overlay-priming.md) |
| Player and subtitles | `playback.ts` | `src/core/services/mpv*.ts`, AniSkip, startup gate, track selection, prefetch, sidebar and [cue delivery](./subtitle-pipeline.md) |
| Actions and bindings | `session-actions.ts`, `shortcuts.ts` | CLI, controller and renderer actions, secondary display cycle, global and numeric shortcuts, [mpv input](./ipc-contracts.md#binding-discovery) |
| Tray | `tray.ts` | System menu and actions |
| Readers | `yomitan.ts` | Both [dictionary backends](./dictionary-backends.md), parser and settings windows |
| Annotations | `dictionaries.ts` | `src/main/jlpt-runtime.ts`, `frequency-dictionary-runtime.ts`, `runtime/annotation-options.ts` |
| Whisper and sync | `subtitle-generation.ts` (Whisper) | [Generation and alignment](./subtitle-pipeline.md#generating-a-track), `src/subsync/`, `src/core/services/subsync*.ts` |
| Cards and media | `mining.ts` | [Mining lifecycle](./mining-lifecycle.md), `src/anki-integration/`, timing review, grouping, `anki-jimaku*.ts` |
| Stats and transfers | `stats.ts`, `sync.ts` | [Storage, HTTP and sync](./stats-storage-and-sync.md), [dashboard queries](./stats-trends-data-flow.md) |
| AniList and character dictionary | `anilist.ts`, `character-dictionary.ts` | `src/core/services/anilist/`, `src/main/character-dictionary-runtime/`, AniList composers |
| Jellyfin | `jellyfin.ts` | `src/core/services/jellyfin*.ts`, Jellyfin composers, [playlist handoff](./playback-lifecycle.md#jellyfin-playlist-handoff) |
| YouTube | `youtube.ts` | `src/core/services/youtube/`, `src/main/runtime/youtube-*`, cache, subtitles and browser |
| Extensions | `plugins.ts` | [Plugin lifecycle](./plugins.md), host, panels and windows |

## Cross-domain dependencies

- First-run **Set up Anki** sends `config-settings:open-anki-setup` to Settings.
  The renderer waits for the settings draft so unrelated edits survive. The
  Settings-only `config-settings:anki-setup` handler checks the draft against
  AnkiConnect and coordinates dictionary writes with the JSONC save. The hidden
  dictionary page keeps profile revisions and rollback state.
- A change to [season resolution](../../src/core/services/anilist/season-resolver.ts)
  that changes returned matches needs a `MEDIA_RESOLUTION_CACHE_VERSION` bump in
  [the character cache](../../src/main/character-dictionary-runtime/cache.ts).
  Otherwise `anilist-resolution-cache.json` keeps old matches.
- The AniList cover fetcher falls back to the TMDB exact-title resolver.
  [Live action linking](../../src/core/services/immersion-tracker/live-action-link.ts)
  merges entries for the same title. `imm_anime.media_kind` excludes them from
  season repair.
- [Windows process creation](../../src/main/runtime/mpv-process.ts) is shared
  by the Windows launcher and Jellyfin. Each retains its own connection workflow.

## Shared contract entry points

- Config + app-state contracts: `src/types/config.ts`
- Subtitle/token/media annotation contracts: `src/types/subtitle.ts`
- Runtime/window/controller/Electron bridge contracts: `src/types/runtime.ts`
- Anki-specific contracts: `src/types/anki.ts`
- External integration contracts: `src/types/integrations.ts`
- Runtime-option contracts: `src/types/runtime-options.ts`
- Settings UI contracts: `src/types/settings.ts`
- Session-binding contracts: `src/types/session-bindings.ts`
- Stats HTTP wire contracts: `src/types/stats-wire.ts`, `src/types/stats-http-contract.ts`
- Compatibility-only barrel: `src/types.ts`

Extend the narrowest domain entry point. Follow [layering](./layering.md) and
[IPC contracts](./ipc-contracts.md) when passing dependencies across processes.
