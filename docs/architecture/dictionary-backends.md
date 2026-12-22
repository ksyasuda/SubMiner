<!-- read_when: changing extension loading, profile isolation, imports or reader interactions -->

# Dictionary backends

Status: active
Last verified: 2026-12-21
Owner: Kyle Yasuda
Read when: changing extension loading, profile isolation, imports or reader interactions

## Startup and setup

Resolve `dictionaryBackend` once at startup. The [dictionary assembly](../../src/main/assemblies/yomitan.ts)
wires both readers, parser dependencies and settings windows. Choose the overlay
session before loading the extension, including on deferred startup. Named settings
commands can open either backend without injecting another reader into the overlay.
The detached stats word helper reads the same configuration key.

[Setup state](../../src/shared/setup-state.ts) stores one active backend's status
and a list of previously completed backends in `completedDictionaryBackends`.
The [setup service](../../src/main/runtime/first-run-setup-service.ts) projects
the stored state onto the selected backend and stamps it on startup. With a
running app, the launcher checks that stamp. Restart to apply a backend change.

Settings reopens setup through `config-settings:open-dictionary-setup`.
The [setup service](../../src/main/runtime/first-run-setup-service.ts) checks the
[active library](../../src/core/services/tokenizer/dictionary-library.ts) and tries
a sample lookup on first run and when finishing setup. If Yomitan's active
profile changes during the lookup, setup discards the result. Completed
installations skip sample lookups at playback startup.

[Onboarding](../../src/main/runtime/dictionary-onboarding.ts) handles consent and
retries. The [installer](../../src/core/services/tokenizer/dictionary-install.ts)
uses Yomitan automation or Hachidori's native catalogue. SubMiner downloads
JMdict for both readers because Hachidori's catalogue lacks it. The bundled
[worker bridge](../../scripts/hachidori-dictionary-setup.js) checks the confirmed
destination and routes each install, enable and ZIP upload message on the same
queue as host changes. Setup uploads disable replacement.

## Profiles and builds

- **Yomitan** builds from `vendor/subminer-yomitan/` via [build:yomitan](../../scripts/build-yomitan.mjs).
  A configured external profile is [read-only](../../src/main/runtime/yomitan-profile-policy.ts).
  Check character dictionary availability before attempting writes.
- **Hachidori** uses `persist:hachidori`. The [loader](../../src/core/services/hachidori-extension.ts)
  clears service worker registrations before loading current code while retaining
  dictionary databases and settings. A fixed manifest key stabilizes the extension
  ID and storage origin across user-data paths.

Initialize submodules recursively. Merge upstream Hachidori updates in the
`subminer` branch of the fork, test them and pin the resulting submodule commit.
Keep upstream HoshiDicts and WASM artifacts aligned with `SOURCE.json`.
[build:hachidori](../../scripts/build-hachidori.mjs) verifies checksums and
changes only the staged copy. It enables overlay mode, disables custom JavaScript
(including overlay mode's page-world user scripts, which would run in SubMiner's
renderer), removes `userScripts` and seeds lookup highlighting on first install. Captures
come from mpv, so the highlight can remain visible in the sidebar.

## Hachidori imports and lookups

Setup links or unlinks external hosts and checks live inventory using
[sharing messages](../../src/shared/hachidori-sharing.ts). Chunked ZIP imports
run locally when unlinked and go to the host when linked. Hosts lacking
`linked-import-v1` require manual import at the host. Dictionary edits follow the
link. Anki settings, pronunciations, custom buttons and mining stay local.

The [parser bridge](../../src/core/services/tokenizer/hachidori-parser-bridge.ts)
adapts reader messages for subtitle scanning and dictionary automation. Retain
term-entry frequencies and look up only missing ranks. A matching definition
entry is required and frequency-source reading provenance is unavailable.

The reader dispatches `hachidori-popup-shown` and `hachidori-popup-hidden`.
Attention can also mean a left press starting a selection. After the first
reader event, check for an unhidden popup pane in the host shadow root before
auto-pausing, routing keys, enabling controller lookup or blocking forwarded mpv
input. Recheck after each lookup. Wheel events over the in-document host scroll
the popup. The fork supplies host attributes and private reader commands.

Run the [dictionary window checks](../workflow/verification.md#cheap-first-lane-selection)
after a full build. For a lookup-to-card failure, follow the [Anki proxy](./mining-lifecycle.md).
