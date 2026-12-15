<!-- read_when: assessing architecture health, doc gaps, or where cleanup effort should go next -->

# Quality Scorecard

Status: active  
Last verified: 2026-12-12
Owner: Kyle Yasuda  
Read when: triaging internal quality gaps or deciding where follow-up work is needed

The December review covers documentation and verification. Runtime grades remain the earlier assessment.

## Product / Runtime Domains

| Area | Grade | Notes |
| --- | --- | --- |
| Desktop runtime composition | B | strong modularization; still easy for `main` wiring drift to reappear |
| Launcher CLI | B | focused surface; generated/stale artifact hazards need constant guarding |
| mpv plugin | B | modular, but Lua/runtime coupling still specialized |
| Overlay renderer | B | improved modularity; interaction complexity remains |
| Config system | A- | clear defaults/definitions split and good validation surface |
| Immersion / AniList / Jellyfin surfaces | B- | growing product scope; ownership spans multiple services |
| Internal docs system | B | domain and lifecycle maps cover startup and ownership. Keep the catalog in sync |
| Public docs site | B | first-card walkthrough and task guides now cover setup, playback, and local data |

## Architectural Layers

| Layer | Grade | Notes |
| --- | --- | --- |
| `src/main.ts` composition root | B | direction good; still needs vigilance against logic creep |
| `src/main/` runtime adapters | B | mostly clear; can accumulate wiring debt |
| `src/core/services/` | B+ | good extraction pattern; some domains remain broad |
| `src/renderer/` | B | cleaner than before; UI/runtime behavior still dense |
| `launcher/` | B | clear command boundaries |
| `docs/` internal KB | B | checks cover metadata and entry points. Behavior still needs manual review |

## Current Gaps

- Link and navigation tests catch missing pages and headings. They cannot tell whether a shortcut, screenshot, or setup step matches the installed app. Check those against a clean profile when changing onboarding.
- When a release changes the Electron version, verify the supported macOS floor against the packaged app and Swift helpers. Check the README and installation guide together.
- Keep implementation diagrams in [Playback lifecycle](../architecture/playback-lifecycle.md). Public architecture should stay useful to a first-time contributor.
