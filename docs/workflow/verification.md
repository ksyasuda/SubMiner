<!-- read_when: choosing what tests/build steps to run before handoff -->

# Verification

Status: active  
Last verified: 2026-12-15
Owner: Kyle Yasuda  
Read when: selecting the right verification lane for a change

## Lane Infrastructure

- Lane membership is defined once in `scripts/test-lanes.ts` and discovered by
  directory, so new test files join their lane automatically; never hand-list test
  files in `package.json`.
- `scripts/run-test-lane.mjs` runs test files in parallel worker batches (capped at
  24 files per batch, or 1 for `e2e`) so startup overhead stays low while keeping
  cores busy. When a batch fails or times out, the runner automatically re-runs its
  files individually to isolate the exact failing file and detect cross-file leaks.
  Use `--per-file` for strict one-process-per-file mode, `--jobs 1` for serial runs,
  or `--single-process` for shared-process debugging. `--per-file` overrides
  `--batch-size`. Each batch gets `--timeout-secs` multiplied by its file count,
  and each isolated retry gets the original timeout.
- `bun run test:fast` is the full source gate: discovered `src/**`, launcher
  unit, and `scripts/**`.
- `.github/workflows/quality-gate.yml` is the reusable `workflow_call` gate for
  pull requests, stable tags, and prerelease tags. Keep common quality steps
  there instead of copying them into caller workflows.
- The reusable gate installs Lua and runs launcher smoke plus the shipped mpv
  plugin tests for every pull request and tagged release (the immersion SQLite source
  tests run immediately after in `test:coverage:src`, avoiding duplicate execution).
  Lua installation uses only the runner's Ubuntu package sources so unrelated
  third-party repository failures do not block the gate.
- In the reusable gate, `test:coverage:src` is also the blocking execution of the
  discovered `src/**` test lane. The coverage runner returns the failing test's
  status, so CI does not rerun that lane through `test:fast`. Launcher unit and
  script tests still run separately because they are outside the coverage lane.
- On failure the reusable gate uploads available launcher smoke artifacts from
  `.tmp/launcher-smoke/` without running launcher smoke again.

Compared with the local gate, [CI](../../.github/workflows/quality-gate.yml)
also checks native launcher behavior on Windows and macOS, fragments, stats formatting
and tests, generated config, compiled SQLite, dependency audit and launcher artifacts.
The separate [E2E job](../../.github/workflows/ci.yml) runs on main and pull requests.
Public site checks run in [Docs Pages](./documentation.md#publishing-between-releases).

## Default Handoff Gate

Run from the repo root after `make deps`. The environment suite needs Lua on PATH.
For substantial changes, run the relevant focused checks below plus this sequence.

```bash
bun run typecheck
bun run test:fast
bun run test:env
bun run build
bun run test:smoke:dist
```

For `docs-site/` changes, install its separate dependencies with `(cd docs-site && bun install --frozen-lockfile)`, then run these checks.

```bash
bun run docs:test
bun run docs:build
```

## Cheap-First Lane Selection

- User-facing `docs-site/` changes: `bun run docs:test`, `bun run docs:build`
- Internal KB, `AGENTS.md`, or `.agents/skills/**` changes: `bun run test:docs:kb`
- Config/schema/defaults: `bun run test:config`, then `bun run generate:config-example` and `bun run verify:config-example` for changes to definitions, defaults or templates
- Launcher logic or mpv plugin: `bun run test:launcher` covers launcher unit and smoke tests plus Lua tests. Use `bun run test:env` for launcher smoke, Lua and source SQLite together. It omits launcher unit tests.
- Subtitle synchronization: `bun run test:subtitle` covers `src/subsync/` and selected service and modal tests. Use `bun run test:coverage:subtitle:src` for focused coverage. Other subtitle processing belongs to `bun run test:src`.
- macOS window and controller helpers: compile the Swift sources on macOS with `bun run build`.
- Runtime-compat / compiled behavior after `bun run build`: `bun run test:runtime:compat`
- Stats dashboard UI: `bun run typecheck:stats` and `bun run test:stats`. The root typecheck excludes `stats/`.
- Overlay, renderer, mpv, or mining behavior that unit tests cannot show: `bun run build`,
  then `bun run test:e2e` (see [Headless End-to-End Harness](#headless-end-to-end-harness))
- Build/release scripts (`scripts/**`): `bun run test:scripts`
- Packaging: build the platform package, then run `bun run test:package <resources-directory>`.
  On headless Linux: `xvfb-run -a bun run test:package dist/release/linux-unpacked/resources`.
  Content checks run inside the electron-builder afterPack hook. See the
  [packaging guide](./packaging.md#package-contents-checks) for the
  installed-app verification checklist.
- Dictionary backend windows: after a full build, run `xvfb-run -a bun run test:dictionary:electron` on headless Linux (CI runs it in the Linux E2E job). It uses temporary profiles to check both named settings commands, backend session isolation, the overlay's external-link bridge, and Hachidori's native dictionary parser.
- Coverage for the maintained source lane: `bun run test:coverage:src`
- Deep/local full gate: default handoff gate above

## Coverage Reporting

- `bun run test:coverage:src` runs the same discovered `bun-src-full` membership as
  `test:src` through a sharded coverage runner: parallel batched Bun coverage shards
  (with automatic per-file isolation fallback on shard failure), then merged LCOV
  output.
- A failing coverage shard stops the runner with a nonzero status. Coverage is a
  source test gate, not a report-only step.
- Machine-readable output lands at `coverage/test-src/lcov.info`.
- Every reusable quality-gate run uploads that LCOV file as the
  `coverage-test-src` artifact.

## Compiled Runtime Smoke

- `bun run test:smoke:dist` and its `test:runtime:compat` alias require an existing
  full build and fail with the missing artifact paths when `dist/` or the stats UI
  bundle is absent.
- The check runs the emitted stats daemon under Electron's Node runtime. It opens
  the production HTTP server, queries the overview endpoint through native
  libsql-backed storage, and leaves an HTTP request body unfinished before
  shutting the daemon down. It verifies a clean exit and that the port and
  ownership state are released despite the unfinished request.
- The check also occupies the configured port, requires startup to fail without
  stale ownership state, releases the conflict, and verifies a clean retry.
- This is not a full Electron UI startup check. It does not require a display and
  makes no claims about renderer, window, tray, or mpv behavior.

## Headless End-to-End Harness

`bun run test:e2e` boots the built app against a real mpv and asserts on what the
overlay renders and what reaches AnkiConnect. Use it instead of a live desktop test
whenever the behavior does not depend on a specific compositor.

- Needs an existing `bun run build`, plus `mpv` and `ffmpeg` on `PATH` (and `Xvfb` on
  Linux). It is not part of `test:fast` or the handoff gate. The `e2e` job in
  `.github/workflows/ci.yml` runs it on Linux, macOS, and Windows for pull requests and
  `main`, outside the reusable quality gate, and uploads the session logs when it fails.
- Every run is sandboxed in a temp dir: its own config and Electron profile, mpv IPC
  socket, and a fake AnkiConnect on a free port. Immersion tracking, auto-updates,
  and Anki background polling are disabled so the harness never touches the user's
  running SubMiner, Anki, stats database, or external cover-art services.
- Media is synthetic: an ffmpeg test-pattern clip, a three-cue Japanese `.srt`, and a
  tiny Yomitan dictionary covering those cues (`e2e/harness/fixtures.ts`). The harness
  imports the dictionary on a first boot, then restarts the app for the scenario. Set
  `dictionaryBackend: 'hachidori'` in the scenario config to seed and run Hachidori instead.
- Display: Linux runs everything inside a private Xvfb server, so no window reaches the
  desktop. macOS and Windows have no offscreen display server, so windows open in the
  current session there; `SUBMINER_E2E_DISPLAY=host` forces the same on Linux. The
  CI job runs all three. On macOS and Windows the app pre-creates a hidden modal window
  that loads the same renderer document, so window matching must include the
  `layer=visible` query (`OVERLAY_PAGE`).
- The app is driven over the Chrome DevTools Protocol (DOM queries, input events,
  per-window screenshots), mpv over its JSON IPC socket, and app commands through the
  normal CLI handoff (`--mine-sentence`, `--toggle-subtitle-sidebar`, ...).
- Scenarios live in `e2e/*.e2e.test.ts` and share one session per file through
  `startE2eSession()`. Pass `config` to override settings for a scenario file, and `files`
  to write files such as plugins into the isolated config dir before launch.
- On a failed startup the temp dir is kept and its path is in the error. Set
  `SUBMINER_E2E_KEEP=1` to keep it after any run (`app-stdio.log`, `app.log`, `mpv.log`,
  `mpv-stdio.log`).

For exploratory checks, keep one session up and poke at it:

```bash
bun run e2e start &                 # prints the session JSON, stays up until stopped
bun run e2e mpv seek 2 absolute+exact
bun run e2e eval overlay 'document.getElementById("subtitleRoot").textContent'
bun run e2e shot overlay /tmp/overlay.png
bun run e2e app --mine-sentence
bun run e2e anki                    # AnkiConnect requests received so far
bun run e2e stop
```

Out of scope: compositor-specific behavior (Hyprland placement, stacking, fullscreen,
click-through), real GPU video output, and global shortcuts. Xvfb runs without a window
manager or compositor, so the transparent overlay is not composited over the video;
check overlay visuals with per-window screenshots, and use the live desktop for the rest.

## Dependency Audit Policy

- `bun audit --audit-level high` blocks the reusable quality gate.
- Keep security overrides and dependency patches at the minimum fixed version.
  Remove them after the owning package ships and adopts a compatible fix.

## Rules

- Capture exact failing command and error when verification breaks.
- Prefer the cheapest sufficient lane first.
- Escalate when the change crosses boundaries or touches release-sensitive behavior.
- Never hand-edit `dist/launcher/subminer`; validate it through build/test flow instead.
