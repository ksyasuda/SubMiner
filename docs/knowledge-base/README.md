<!-- read_when: maintaining internal documentation or investigating drift -->

# Knowledge base rules

Status: active
Last verified: 2026-12-15
Owner: Kyle Yasuda
Read when: maintaining internal documentation or investigating drift

Keep `AGENTS.md` small and route readers to the [internal home](../README.md).
The [core beliefs](./core-beliefs.md) explain the structure. Use the
[documentation workflow](../workflow/documentation.md) for public guides.

## Maintaining a guide

1. Give the page one H1 and the same header as this page. Include a short
   `read_when` comment, status, verification date (YYYY-MM-DD), owner and reading cue.
2. Link it from the nearest section index or related guide. Every page should be
   reachable from the internal home without going through the catalog.
3. Check claims against source and tests before updating the verification date.
   Mark known inaccurate pages stale and record unresolved risks in
   [maintenance notes](./quality.md).
4. Run `bun run docs:catalog` after adding, moving or changing guide metadata.
   Commit the regenerated [catalog](./catalog.md) with the guides.
5. Run `bun run test:docs:kb`. It checks metadata and catalog consistency,
   navigation, local Markdown links and anchors, named package scripts and entry points.
   Review behavior and command prerequisites separately.
