<!-- read_when: changing behavior, defaults, public guides, or docs publishing -->

# Documentation workflow

Status: active
Last verified: 2026-12-15
Owner: Kyle Yasuda
Read when: changing behavior, defaults, public guides, or docs publishing

## Choose the affected pages

Update the guides that explain the resulting behavior in the same PR. Check the
[README](../../README.md) when features, requirements or installation change.

| Change | Public pages under `docs-site/` |
| --- | --- |
| Config definitions, templates and defaults | [Configuration](../../docs-site/configuration.md) and the affected feature guide |
| Shortcuts, session keys, sidebar or controller bindings | [Shortcuts](../../docs-site/shortcuts.md), [controller](../../docs-site/controller.md) |
| CLI flags and subcommands | [Usage](../../docs-site/usage.md), [launcher](../../docs-site/launcher-script.md) and the integration guide |
| Setup and dictionary backends | [Installation](../../docs-site/installation.md), [dictionaries](../../docs-site/dictionaries.md), [first card](../../docs-site/first-card.md) |
| Mining | [Anki](../../docs-site/anki-integration.md), [mining workflow](../../docs-site/mining-workflow.md) |
| Subtitle behavior | [Annotations](../../docs-site/subtitle-annotations.md), [sidebar](../../docs-site/subtitle-sidebar.md), [generation](../../docs-site/subtitle-generation.md), [sync](../../docs-site/subtitle-sync.md) |
| Stats, retention and transfers | [Immersion](../../docs-site/immersion-tracking.md), [backup](../../docs-site/backup.md), [sync](../../docs-site/sync.md) |
| Desktop Home and local library | [Home](../../docs-site/home.md) |
| Media and metadata | [Jellyfin](../../docs-site/jellyfin-integration.md), [YouTube](../../docs-site/youtube-integration.md), [Jimaku](../../docs-site/jimaku-integration.md), [AniList](../../docs-site/anilist-integration.md), [AniSkip](../../docs-site/aniskip-integration.md), [character dictionary](../../docs-site/character-dictionary.md) |
| Extension points | [User plugins](../../docs-site/plugins.md), [mpv plugin](../../docs-site/mpv-plugin.md), [WebSocket API](../../docs-site/websocket-texthooker-api.md), [IPC](../../docs-site/ipc-contracts.md) |

For architecture, IPC and process changes, maintain the [internal guides](../README.md)
and follow the [knowledge-base rules](../knowledge-base/README.md).

## Configuration and fragments

After changing `src/config/definitions/`, run `bun run generate:config-example` and
`bun run verify:config-example`. Review both the root and `docs-site/public/` copies.
Read defaults from the generated example and link to one place instead of duplicating values.
For removals or renames, search both docs trees for the old key and value. Check
`LEGACY_HIDDEN_CONFIG_PATHS` in `src/config/settings/registry.ts` before documenting a setting.

Reconcile the PR's [fragments](../../changes/README.md) and run `bun run changelog:lint`.
The [PR check](../../scripts/build-changelog.ts) ignores changes confined to `docs/`,
`AGENTS.md`, the root README and certain maintenance paths. It checks `docs-site/`,
scripts and skills. Use `type: docs` for public documentation, `internal` for
internal outcomes, or the `skip-changelog` label when appropriate.

## Publishing between releases

The [Docs Pages workflow](../../.github/workflows/docs-pages.yml) runs the docs tests
and versioned build on pull requests to main that touch the deployment paths.
PRs run without archive credentials and skip deployment. Relevant main pushes, stable
tags and manual runs deploy the site. Prerelease tags skip deployment.

- The root site is built from the latest stable tag, including page text, titles,
  screenshots and icons. Only the site shell comes from the checkout: the
  [VitePress config and theme](../../docs-site/.vitepress/), theme fonts and `robots.txt`.
  The sidebar hides pages the release does not have.
- `/main/` is the development build. Unreleased instructions appear only there,
  so write guides for the next release without version notes.
- Tagged pages cannot change. To correct stable docs, publish a patch release.
- `/v/<version>/` serves tagged snapshots through a Pages Function. R2 stores each
  archive once. The workflow's `rebuild_archives` input accepts comma-separated
  stable tags or `all` for an intentional rebuild. Keep Pages Git auto-deploy
  disabled. Actions deploys directly with Wrangler on branch `main`.

Run the [public docs checks](./verification.md#cheap-first-lane-selection).
For deployment changes and before a release, also check `bun run docs:build:versioned`
with release tags available and R2 credentials **unset**. The [builder](../../scripts/build-versioned-docs.ts)
can upload missing archives whenever credentials are present. A local run without
them skips archive sync and checks links on both the stable and `/main/` builds under
`.tmp/docs-versioned-site/`. Fix `/main/` links before tagging, since they become the stable site.
Deployments require archive access. See [deployment setup](../../docs-site/README.md#stable-archives-in-r2)
for bucket bindings and credential names.
