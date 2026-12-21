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
through `stats-daemon.json`. [Server routing](../../src/main/runtime/stats-server-routing.ts)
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
   identities to local IDs, skip unfinished and known sessions, apply lexical
   deltas, refresh affected rollups and copy remote-only rollups. Replaying the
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
