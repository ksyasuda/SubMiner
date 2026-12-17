<!-- read_when: debugging missing, duplicate, partially updated or late Anki cards -->

# Mining lifecycle

Status: active
Last verified: 2026-12-15
Owner: Kyle Yasuda
Read when: debugging missing, duplicate, partially updated or late Anki cards

The [mining assembly](../../src/main/assemblies/mining.ts) connects subtitle context,
review UI and session actions. [AnkiIntegration](../../src/anki-integration.ts)
coordinates note identity, enrichment and completion. Keep its two milestones separate.
Stats count additions. Plugins hear about notes after processing settles.

## Entry paths

| Source | Capture and ownership |
| --- | --- |
| Sentence action | [Card creation](../../src/anki-integration/card-creation.ts) snapshots media and subtitle provenance before asynchronous work. Track the created note and hold its ready notification through field grouping. |
| Dictionary request | [AnkiConnect proxy](../../src/anki-integration/anki-connect-proxy.ts) captures provenance before forwarding. Strip local duplicate and overwrite metadata. Enrich only confirmed writes, including successful entries in a batch. |
| Background detection | [Polling](../../src/anki-integration/polling.ts) establishes a baseline on the first read and detects newly seen IDs on later polls. Provenance is null. Stats dashboard notes count and update known words but skip plugin delivery. A failed source check suppresses plugin delivery for that batch. |

Polling uses a separate in-flight flag while reading Anki. Holding the update lock
during that read would cause concurrent mining to give up. Recheck the lock after
the read and preserve notes tracked while the baseline request was outstanding.
Process failures per note so a bad response cannot skip the remainder of a batch.

## Enrichment and grouping

1. [Note updates](../../src/anki-integration/note-update-workflow.ts) read actual
   fields and determine duplicate and grouping eligibility. Missing expression
   text can skip duplicate detection while other fields remain writable.
2. Capture the path, audio track, playback position and live [subtitle context](./subtitle-pipeline.md)
   together before waiting for Anki. A matching queued subtitle takes precedence
   over live timings. Confirmed timing edits override the captured range. In timing review,
   `MediaTimingPreviewSession` waits for mpv and acknowledges playback commands.
   The modal follows `media-timing-review:preview-position` observations. An
   inactivity timer guards a stalled preview. Skipping media still permits text updates.
3. [Media preparation](../../src/anki-integration/note-media.ts) resolves each
   destination field before generating or uploading that asset. A missing field
   contributes an error while the other fields can still succeed. The update
   reports partial success when fields were written despite errors, or failure
   when errors prevented all writes.
4. If the required YouTube cache is still downloading, the [queue](../../src/anki-integration/pending-youtube-media-queue.ts)
   keeps the page URL and timing captured before note lookup or timing review.
   Only a matching download can settle that job. If caching is optional and
   playback changes, an uncached watch page cannot supply media. The resolver
   logs the miss and skips extraction. Direct media URLs remain usable if
   playback changes while mpv is resolving the stream.
5. [Field grouping](../../src/anki-integration/field-grouping-workflow.ts) may
   merge the new note into another. Resolve the surviving ID before reporting it.

## Completion contract

`reportCardsReady` waits for held sentence work and pending media on either
the original or surviving note. `emitCardsReady` maps retained provenance to
the surviving IDs. The [plugin event](./plugins.md) carries unique `noteIds`
plus one record per original note. For example, two merged notes can produce
one kept ID and two provenance records. With auto-update disabled, detected
notes can be reported immediately. Completion alone says nothing about whether
every media field succeeded.

Exercise these boundaries with [integration tests](../../src/anki-integration.test.ts),
the focused tests beside each workflow and the [mpv and fake AnkiConnect harness](../workflow/verification.md#headless-end-to-end-harness).
