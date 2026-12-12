type: internal
area: testing

- Removed 45 pass-through, option-restatement, source-text regex, and duplicate test files across `src/`, `launcher/`, `stats/`, and `docs-site/`, consolidating workflow policy checks into `src/workflow-policy.test.ts`.
- Eliminated hardcoded multi-second waits, real `gh`/`ffprobe`/`guessit` subprocess calls, and keep-alive/timer races across slow and flaky unit, launcher, and script tests.
- Batched parallel execution in `scripts/run-test-lane.mjs` and `scripts/run-coverage-lane.ts` with automatic per-file isolation fallback on batch failure.
- Hardened E2E tests and CI workflows by disabling external network calls and Anki background polling in E2E, adding per-command IPC/CDP timeouts and post-seek readiness checks, caching E2E dependencies, and removing duplicate CI steps.
