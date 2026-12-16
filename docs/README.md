<!-- read_when: finding runtime owners, contributor workflows or release instructions -->

# SubMiner internal docs

Status: active
Last verified: 2026-12-15
Owner: Kyle Yasuda
Read when: finding runtime owners, contributor workflows or release instructions

Start with the smallest guide that answers the question. `docs/` owns internal
process and architecture. The public product guides live in `docs-site/`.

| Task | Start here |
| --- | --- |
| Find the owner of a behavior | [Architecture](./architecture/README.md) and [domain map](./architecture/domains.md) |
| Trace activation and teardown | [Playback lifecycle](./architecture/playback-lifecycle.md) |
| Change a dependency or IPC channel | [Layering](./architecture/layering.md) and [IPC contracts](./architecture/ipc-contracts.md) |
| Plan or implement a change | [Workflow](./workflow/README.md) and [testing](./workflow/testing.md) |
| Choose tests or find coverage | [Verification](./workflow/verification.md) |
| Update behavior, configuration examples or public docs | [Documentation workflow](./workflow/documentation.md) |
| Prepare a tag or verify packages | [Releasing](./RELEASING.md) and [packaging](./workflow/packaging.md) |
| Maintain these guides | [Knowledge base](./knowledge-base/README.md), [catalog](./knowledge-base/catalog.md) and [maintenance notes](./knowledge-base/quality.md) |
