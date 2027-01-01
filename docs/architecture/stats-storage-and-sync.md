<!-- read_when: changing the tracker schema, retention, repairs, HTTP ownership or snapshot merges -->

# Stats storage and sync

Status: active
Last verified: 2026-12-15
Owner: Kyle Yasuda
Read when: changing the tracker schema, retention, repairs, HTTP ownership or snapshot merges

## Process ownership

The [stats assembly](../../src/main/assemblies/stats.ts) wires the tracker, window
and in-app server. Background commands take a separate path through
[daemon entry](../../src/stats-daemon-entry.ts), [control](../../src/stats-daemon-control.ts)
and the [runner](../../src/stats-daemon-runner.ts). The app and daemon coordinate
through `stats-daemon.json`. When startup waits on a database or maintenance
lock, the runner writes a `waitingForDatabase` timestamp to the response file.
Each new timestamp extends the launcher and daemon control timeouts.
[Server routing](../../src/main/runtime/stats-server-routing.ts)
discards stale state, reuses a live background server or starts the local server.
For port conflicts or shutdown hangs, run the [compiled smoke test](../workflow/verification.md#compiled-runtime-smoke).

Both serve the same [HTTP API](../../src/core/services/stats-server.ts).
Change [wire models](../../src/types/stats-wire.ts) and [endpoint types](../../src/types/stats-http-contract.ts)
together. The [trends guide](./stats-trends-data-flow.md) explains chart aggregation.

## Writes, migrations and retention

- [Tracker startup](../../src/core/services/immersion-tracker-service.ts) opens storage,
  prepares statements and reconciles interrupted sessions. [Storage](../../src/core/services/immersion-tracker/storage.ts)
  owns `ensureSchema`, `imm_schema_version`, indexes, upgrade steps and queued writes.
  Schema setup takes a SQLite writer lock before reading the version. Keep upgrades,
  repairs and the version marker in that transaction. Table rebuilds rely on the
  outer scope to disable foreign key cascades and restore the connection setting.
  Startup checks for interrupted event copies even on current databases. If both
  histories use the same session and event ID, recovery stops with both tables intact.
  Check both a fresh database and an upgrade with existing records. Revisit snapshot
  compatibility when changing columns used by sync.
- [Retention](../../src/core/services/immersion-tracker/maintenance.ts) prunes raw events,
  telemetry, sessions and daily/monthly rollups on separate schedules. A lifetime
  total can include activity older than every retained session. Preserve that history.
- The [delete scheduler](../../src/core/services/immersion-tracker/delete-maintenance-scheduler.ts)
  coalesces and serializes deletes on a worker while playback writes queue. Each
  batch uses one transaction with lexical and rollup maintenance. Subtract removals
  with `planLifetimeRemovals` and `applyLifetimeRemovals` in [lifetime](../../src/core/services/immersion-tracker/lifetime.ts).
  For merges, moves, AniList reassignments and `stats cleanup -l`, use
  `repairLifetimeSummariesFromMedia` over the per-video ledger. Reserve a full
  reconstruction from retained sessions for empty-table bootstrap.

## Words and known words

`imm_words` holds one row per form, unique on (headword, word, reading, is_name).
`is_name` is set at write time for a character-dictionary match or a MeCab proper noun
tag, and readers check nothing else. It is part of the key so 唯 the character and 唯
the adverb keep separate counts through deletes, retention and sync. Names are still recorded, so nothing is lost, but no vocabulary count includes them.

[Name backfill](../../src/core/services/immersion-tracker/name-backfill.ts) runs each
time a season's character dictionary is ready and moves its older matching sightings to
name rows. It needs spelling and reading to match, and has no "done" marker because a
repeat run costs about 15 ms and also fixes sessions that arrived by sync. A season is the
episodes with its AniList id, falling back to their title's id. In the playing title,
episodes with another season number are left out. In other titles, seasons sharing the id are
skipped, since it could mean any of them. A missing season number rules nothing out, because
file names often leave it off within one season. Stats can file a season
under another id than the dictionary uses, so episodes filed exactly like the playing one
(same title, season number and id) are included too.

One machine can have turned a word into a name while the other hasn't. When sync copies a
word row that is new here, it therefore leaves out the counts and dates of sessions it skips,
because the ones already stored here are counted under the other row. It can't do this for a session
the other machine has expired, since only the word's total outlives it.

`headword_reading` comes from the latest sighting, including a synced one. The schema 31
upgrade fills it in for old rows only where a
[recorded reading](../../src/core/services/immersion-tracker/headword-readings.ts)
fits how the form was read, and leaves it blank otherwise.

Two rules in [countable words](../../src/core/services/immersion-tracker/countable-words.ts)
decide which words the vocabulary lists and rates use:

- Listed: `vocabulary_visible` and not hidden by the user.
- Countable: listed and not a name. Use `countableWordSql` for any count, percentage
  or word list. Never filter names by spelling, because a name in one show is a word in another.

[Visibility](../../src/core/services/immersion-tracker/vocabulary-visibility.ts) is
stored, so a change to its rules needs a `LEXICAL_DAILY_ROLLUP_VERSION` bump. Sync
derives it again, because a peer may not have rebuilt yet. POS tags
come from the first sighting unless a later one turns a hidden word into vocabulary.

[Known-word lookups](../../src/core/services/tokenizer/known-word-match.ts) and the
[known-word index](../../src/anki-integration/known-word-index.ts) are shared with the
subtitle overlay. Stats wrap them in a
[matcher](../../src/core/services/immersion-tracker/known-word-matcher.ts). A dictionary
word is known when any countable form of it is.

Pages show two counts, and the field names keep them apart:

- `tokensSeen`, `totalTokensSeen` and `wordsToday` are every token, including grammar and
  names. Word totals, words per minute and new words per 1,000 use them. Lifetime rows and
  rollups save this count, so it stays comparable after sessions expire.
- `wordsSeen` and `totalWordsSeen` are countable words. Known-word percentages and lookup
  rates divide by them, and the UI calls them vocabulary. `sessionWordsSeenSql` counts them
  from a session's stored lines, and falls back to `tokens_seen` when it has none. They only
  cover stored sessions, which are also the only ones lookups are summed from.

Never show a percentage or rate next to the full total without naming its own base.

## Stats compaction

Schema 30 keeps automatic known-word totals in session and telemetry rows. Sync skips
type 3 events, including snapshots from peers still cleaning up. The indexed rows and
a pending flag in `imm_rollup_state` let [compaction](../../src/core/services/immersion-tracker/compaction.ts)
resume after any batch or before the final vacuum. The same table stores successful
vacuum and space check times across restarts.

The [launcher probe](../../launcher/stats-migration.ts) invokes the headless app
through `--sync-cli migrate-stats` for cold playback. Failure warns and allows playback.
Explicit cancellation stops the launch. Desktop and daemon trackers start an
[idle child process](../../src/core/services/immersion-tracker/idle-compaction.ts)
after five minutes without a session. Disconnects and path clears end the session
immediately, including when mpv reloads the same file. Raw retention waits
until legacy lookup rows are gone so it cannot bypass batched deletion on startup.

Playback, Home catalog writes, dashboard edits, local sync and shutdown can
terminate the local child during a vacuum. The [playback writer](../../src/core/services/immersion-tracker/playback-writer.ts)
buffers each session until its transaction succeeds. Final events, counters and
lifetime summaries commit together with the affected daily and monthly totals.

[Retention](../../src/core/services/immersion-tracker/rollup-archive.ts) moves
expired counters into `imm_archived_daily` and then `imm_archived_monthly` as
daily history expires. Each counter contributes once. Schema 30 infers older
history from saved totals and retained sessions. Early schema 29 databases
with only a daily archive keep their counters while setup adds missing
columns and fills gaps once. Repairing historical totals queues a rebuild
even if the saved timezone already matches the current one. Older rollups
lack a timezone.
The last processed sample can be a session's start time, so the cutoff
includes that session. Later sessions count toward the saved period only
if it was refreshed at or after their start, as can happen during sync.
A zero sample time means the global cutoff is unknown.

For sessions still playing at the later of the last sample and the period's
refresh time, the upgrade subtracts the highest counters recorded by then.
If those samples have expired, it falls back to the session counters, so
the historical split can be approximate. The rebuild adds the full session
once.

The upgrade looks for dates with more retained sessions than the saved totals
account for. It follows possible timezone shifts from those dates
to nearby dates with a surplus. Consecutive shifts can leave a date in the
middle with an unchanged count. The same check applies to months, where
expired daily activity already accounts for part of the monthly total.
Legacy snapshots use the same rules. The archive subtracts the counters
of identified shifts, including unique matches on all saved metrics.
Matching zero counters alone cannot establish that a session moved.
Each shortfall is allocated once, even if a date-line change maps one local
day to two saved days. When several shifts reach the same date, each
displaces a distinct retained session after the date's own shortfall is
accounted for. A shift stops if it returns to a date it already visited.
For a partial shift the upgrade takes the
earliest sessions for a previous date or the latest for a later date. This is
an estimate because the old totals lack session IDs. Saved lookup hit rates
survive on archive-only days. When raw counts exist, those determine the rate.

The cold CLI migration finishes the initial trend rebuild before playback.
An interrupted rebuild leaves the timezone marked `unknown` so the next
cold launch retries even if compaction finished. Desktop and daemon launches
use a cancellable child process for this work and later timezone changes.
It revisits old months even if their daily rows have expired. Only active
sessions need telemetry during the rebuild. The transaction updates the saved timezone after
rebuilding and applying retention. New sessions update their own dates on
finalization even while the rebuild is pending.

For each newly expired session, `imm_archived_sessions` keeps its UUID, video
ID and local day for the lifetime of the video. Sync and recovery check these
IDs before replay. The `folded` column distinguishes daily members (0), monthly
members (1) and IDs whose monthly totals expired (2). Expired IDs still block
replay locally. Sync excludes them from overlap checks and membership counts
for replacement totals and never exports them as members of a new month.
Sync accepts a late day below an existing monthly cutoff only if both archives
identify every session and their IDs are disjoint. Sync copies
disjoint archived totals and their IDs before merging retained sessions. It
marks imported IDs as `details_pending` until a peer supplies a full session.
That import replaces the archived contribution, restores the session details
and credits lifetime totals once. Locally expired IDs stay final. Local totals
win when archives overlap or a month no longer has enough daily detail to
rule out overlap. Older databases cannot recover the UUIDs of sessions that
were already pruned.

If shutdown cannot flush, tracker startup, CLI migration or a compaction run
replays private files in `<db>.pending/` by session UUID before
reconciling interrupted sessions. After detecting a dead owner, reconciliation
checks for newly published files under the writer lock. Replay commits each
session with its Jellyfin metadata and refreshes the affected days and months,
even for samples older than the last rollup. Invalid entries are isolated and
the original file is kept with a `.bad` suffix. Startup and sync share a
maintenance lock. Snapshots replay pending activity on the copy, and merges
replay local activity before importing a peer's sessions.
Recovered videos awaiting metadata are recorded in `imm_rollup_state` so the
tracker can link them even if a headless process performed recovery. Later syncs
fill missing library links and rebuild the affected series or channel totals
without replacing local assignments. When a video is identified after playback,
its subtitle lines and lifetime totals follow the new series or channel.

Startup installs vocabulary trend triggers in one transaction. A missing trigger
invalidates the rollup version so the background rebuild includes missed words
and kanji.

Each tracker holds a unique [SQLite owner lock](../../src/core/services/immersion-tracker/session-owner.ts)
during playback. The OS releases the lock on exit. Reconciliation and cascading
deletes check it while holding the database writer. Dashboard and background
tasks finish network and tokenizer work before acquiring a write transaction,
and retry contention asynchronously.

The `.maintenance` SQLite sidecar serializes cleanup, snapshots and merges across
processes. Cold playback waits up to three seconds for this lock. Snapshots from
read-only directories can use SQLite's read transaction alone. Idle work retries contention with backoff up to one hour. A space
check suppresses further checks for a day only when compaction was unnecessary.

## Library identity

Home and Stats share a [catalog](../../src/core/services/immersion-tracker/library-catalog.ts)
in the tracker database. [Migration](../../src/core/services/immersion-tracker/library-migration.ts)
imports the legacy Home cache in the tracker upgrade transaction. If the cache
is in a separate file, migration holds its writer lock until the tracker commits
and only then retires the old tables. Home keeps its folder and file index in
`home_*`. On Windows, schema initialization creates a case-insensitive
path index even when Stats opens the database first. The `library_*` tables hold series and season matches, local episode
titles, poster references and bindings to Stats entries. Home checks `library_revision`
inside the write transaction before publishing scan results or background lookups.
Home reuses parsed files after concurrent Stats edits and discards stale lookups
when the corresponding match or season link has changed. Stats polls
`/api/stats/library-version` while the library is visible. Republishing identical
Stats metadata and poster hashes leaves the revision unchanged.
Provider cover downloads, including retries from synced records, require HTTPS on
an AniList subdomain or `image.tmdb.org`. Images must be JPEG, PNG or WebP, at most
10 MiB, and cannot redirect.

`imm_videos`, `imm_media_art` and `imm_youtube_videos` hold media metadata.
Keep identity aliases and merge recommendations in the storage domain.
[Franchise grouping](../../src/core/services/immersion-tracker/query-library-groups.ts)
builds a view over `imm_anime` using union-find and the relation types in
[the AniList graph](../../src/core/services/anilist/franchise-graph.ts). Grouping
leaves individual rows intact. The grouped library read, new cover-art links
and manual changes trigger bounded, rate-limited refreshes with a seven-day
staleness window. Failed fetches preserve cached relations.

`/api/stats/anime/groups` and `PUT /api/stats/anime/:id/group` expose
`group_override`. Null follows AniList, zero stands alone, and a positive
value joins the franchise containing that AniList ID.

## Synchronization

[Snapshot creation](../../src/core/services/stats-sync/shared.ts) stages a copy beside
the destination, fills missing watched descriptions and removes Home and catalog
tables before publishing it by rename. Both peers must use the same schema.
Schema 29 records the latest completion or explicit clear in `imm_videos.watched_updated_at_ms`.
The latest decision wins during sync, with clears winning ties. A partial session
that starts after a completion is a rewatch, even if retention removed the original
session. Older records have no decision time. They keep the watched flag from
either machine and use retained sessions and the earliest lifetime start as clues.
Sync preserves that start in `imm_videos.legacy_first_watched_ms` even when all
source sessions expired, without creating a lifetime summary on the receiving device.
Home ignores playback positions below one second unless a watched decision covers
the session. This keeps an accidental reopen from replacing a rewatch checkpoint.
`imm_watching_dismissals` syncs the latest hide or undo decision per series.
The session UUID ties each decision to playback across different local paths.

[CLI bindings](../../src/main/sync-cli.ts) and the [sync assembly](../../src/main/assemblies/sync.ts)
connect the UI and scheduler to [the sync flow](../../src/core/services/stats-sync/sync-flow.ts).

1. For the tracker database, check for a live stats daemon or mpv socket.
   A separate database path avoids that guard. `--force` explicitly bypasses it.
2. A two-way run snapshots both sides before merging either. [Transfer](../../src/core/services/stats-sync/snapshot-transfer.ts)
   selects compressed rsync or scp. [Transfer cache](../../src/core/services/stats-sync/transfer-cache.ts)
   retains the last received snapshot per hashed peer/database under
   `sync-transfer-cache/`. Copies seed isolated directories. Older peers can
   fall back to temp helpers without `--transfer-cache`.
3. [Merge](../../src/core/services/stats-sync/merge.ts) checks both schemas, opens
   the incoming snapshot read-only and applies a local transaction. Map natural
   identities (names and words apart) to local IDs, copy missing archived days, skip unfinished and known
   sessions, apply lexical deltas and refresh affected rollups. Replaying the
   same snapshot must leave counts unchanged.
4. Franchise overrides use the latest `group_override_updated_at`, including
   clears. The AniList ID needs no remapping. Each peer rebuilds its own relation
   cache (`imm_anilist_media` and `imm_anilist_relations`).
5. The remote merge follows the local commit. A remote failure can leave one
   side updated. Correct the remote error and retry the same direction.

Exercise changes with the [merge tests](../../src/core/services/stats-sync/merge-occurrences.test.ts)
and [sync flow tests](../../src/core/services/stats-sync/sync-flow.test.ts) using
temporary databases. Check an overlapping session, a replay and history outside
the raw retention window.
