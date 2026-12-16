<!-- read_when: evaluating known gaps or prioritizing follow-up work -->

# Maintenance notes

Status: active
Last verified: 2026-12-15
Owner: Kyle Yasuda
Read when: evaluating known gaps or prioritizing follow-up work

Record concrete risks here with a way to verify them. Remove entries when resolved.

| Risk | Consequence | Where to check |
| --- | --- | --- |
| The root TypeScript project excludes the stats UI. The shared CI gate runs stats formatting, tests and a Vite build. | A dashboard type error can pass those checks. | Run `bun run typecheck:stats` for dashboard work. See the [root config](../../tsconfig.typecheck.json) and [quality gate](../../.github/workflows/quality-gate.yml). |
| Selected setup guides ship from the checkout between releases. | A valid link can still lead a stable user to an unreleased setting. | Check the [guide list](../../docs-site/.vitepress/stable-pages.ts) with a clean stable profile and the [versioned build](../workflow/documentation.md#publishing-between-releases). |
| Electron and the Swift helpers have separate macOS compatibility requirements. | A build can succeed while the oldest advertised macOS version cannot start a helper. | When bumping Electron, check the packaged app and [helper targets](../../scripts/prepare-build-assets.mjs) against the README and installation guide. |
| The headless Linux suite runs without a compositor. | A renderer screenshot can pass while placement or click-through fails on the desktop. | Follow the [E2E scope](../workflow/verification.md#headless-end-to-end-harness) and verify compositor changes on the affected desktop. |
