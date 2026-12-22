<!-- read_when: preparing, tagging, publishing or repairing a release -->

# Releasing

Status: active
Last verified: 2026-12-15
Owner: Kyle Yasuda
Read when: preparing, tagging, publishing or repairing a release

## Before either release

1. Check the branch, working tree, latest tags, pending [fragments](../changes/README.md)
   and CI for the intended commit (`gh run list --workflow CI --branch main --limit 5`).
   Reconcile the README, affected guides and config examples.
2. Use the pinned Bun version, install dependencies with `make deps` and check
   `bun run changelog:lint`. The local generator invokes authenticated Claude Code
   (`claude -p` with Opus, medium effort and `bypassPermissions`). Review fragment
   input and run in a trusted checkout. Authenticate `gh` for contributor credits.
   Attribution lookups use Git history and the GitHub API. Failures warn and can
   leave credits out, so check the result.
3. Bump `package.json` first. Use unprefixed versions in commands and a leading
   `v` on tags. Keep the project on 0.x, with a minor bump for major changes.
4. Follow one preparation path below, then complete the shared gate before tagging.
   A preparation-only request stops before commit, tag and publication.

## Stable release

1. Choose a fresh version. Run `bun run changelog:build --version <version> --date <yyyy-mm-dd>`.
   Without an explicit date the generator uses UTC. It consumes the pending fragments
   and produces `CHANGELOG.md`, `docs-site/changelog.md` and
   `packaging/release-notes/release-notes.md`. An existing section with pending
   fragments stops the command. Check the version and reconcile any interrupted
   generation before retrying. Preserve pending work.
2. Review the version section in `CHANGELOG.md`. It supplies the stable highlights
   locally and in [release CI](../.github/workflows/release.yml). Internal details
   stay in the changelog. CI regenerates the body and keeps contributor sections
   from the committed release notes. Make wording corrections in the changelog,
   then run `bun run changelog:docs` and `bun run changelog:release-notes --version <version>`.
   Review all three files and the consumed fragments.
3. Run `bun run changelog:check --version <version>`. The version must match
   the package, with a changelog section and no pending fragments.

## Prerelease

1. Use `x.y.z-beta.N` or `x.y.z-rc.N`. Run
   `bun run changelog:prerelease-notes --version <version>` for **every** tag.
   Keep fragments for the stable release. Leave the two changelogs unchanged.
2. Review `packaging/release-notes/prerelease-notes.md` alongside the package bump.
   [Prerelease CI](../.github/workflows/prerelease.yml) publishes this file directly.
   The generator uses same-base notes as a cumulative baseline and compares fragment
   changes against the preceding beta or RC tag for the opening delta. Ensure local
   tags are available. Check removed or superseded features and contributor credits.
3. Preserve the hidden version marker when editing. Verify it with
   `bun run changelog:check-prerelease-notes --version <version>`.

## Shared gate and publication

1. Run `bun run verify:config-example` and the [full handoff gate](./workflow/verification.md#default-handoff-gate),
   including compiled smoke after build. Check the [launcher artifacts](./workflow/packaging.md#launcher-and-source-archives).
   For packaging or updater changes, also run the [installed-app checks](./workflow/packaging.md#package-contents-checks).
2. When `docs-site/` changes, including the generated stable changelog, run the
   [public docs checks](./workflow/verification.md#default-handoff-gate) and
   [local versioned build](./workflow/documentation.md#publishing-between-releases) with archive credentials unset.
3. Review the diff. For an authorized release, commit the preparation, tag that
   commit with `git tag v<version>`, then push both together with
   `git push --atomic origin main v<version>`. The stable docs follow the tag.
   Stop on failed gates, unexpected changes, missing outputs or version mismatches.
4. Check the shared quality gate, platform packages, publication and
   [release assets](./workflow/packaging.md). Only stable releases trigger AUR
   publication and stable tag docs deployment. Check Docs Pages separately.

For a stable body repair, regenerate notes from the correct changelog section,
verify the credits for that version, then use `gh release edit` with the exact
tag and `--notes-file` only when authorized to edit the published release.
