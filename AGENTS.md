# AGENTS.md

## Start here

- [Internal docs](./docs/README.md) are the source of truth for contributors. `docs-site/` is user-facing.
- [Architecture](./docs/architecture/README.md) covers runtime boundaries and [domain owners](./docs/architecture/domains.md).
- [Workflow](./docs/workflow/README.md) covers planning, [testing](./docs/workflow/testing.md) and [repository skills](./docs/workflow/agent-skills.md).
- [Knowledge base](./docs/knowledge-base/README.md) explains how to maintain internal guides.
- Read the [release checklist](./docs/RELEASING.md) before preparing or publishing a release.

## Local development

- Use the Bun version pinned in `package.json`.
- Run `make deps` to initialize submodules and install dependencies.
- Without Make, run `git submodule update --init --recursive`, then `bun install` at the root and
  `bun install --frozen-lockfile` in both `stats/` and `vendor/texthooker-ui/`.
- Run `make dev-watch` for the watch loop or `bun run dev` for a full build and launch.
- After a build, debug with `bun x --no-install electron . --start --dev --log-level debug`.
  Keep the isolated `SubMiner-dev` profile for experiments.

## Verification

- Use the `subminer-change-verification` skill and [verification guide](./docs/workflow/verification.md).
  Start with the cheapest sufficient lane. Run the [full handoff gate](./docs/workflow/verification.md#default-handoff-gate)
  for substantial changes. Report failed or skipped checks and any remaining risk.
- Follow [testing guidelines](./docs/workflow/testing.md). Define lane membership in
  `scripts/test-lanes.ts` and prefer directory discovery over hand-listed tests.
- Prefer `make pretty` and `bun run format:check:src`.

## Documentation and PRs

- Reconcile documentation in the same change as behavior, architecture, or workflow updates.
  Use the [documentation map](./docs/workflow/documentation.md) for affected pages and publishing rules.
- Read defaults from the generated `config.example.jsonc`. Link to one authoritative example.
- Follow [fragment rules](./changes/README.md). Reconcile existing PR bullets before adding new
  outcomes. User-visible docs changes use `type: docs`. Use `skip-changelog` for an intentional bypass.
- Use the `subminer-release` skill for hands-on release work. Keep CI repairs within the requested scope.

## Files to protect

- Edit `launcher/` and the bootstrap generators in `src/main/runtime/`. The entire
  `dist/launcher/` directory is generated. Never revive the root `./subminer` artifact.
- The build stages both dictionary backends from `vendor/subminer-yomitan/` and `vendor/hachidori/`.
  Follow the [backend guide](./docs/architecture/dictionary-backends.md) when updating them.
- Preserve signing and packaging identifiers unless the task explicitly requires a change.
