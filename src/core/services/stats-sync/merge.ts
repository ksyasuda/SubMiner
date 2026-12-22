import fs from 'node:fs';
import { initializeRollupArchive } from '../immersion-tracker/rollup-archive';
import { repairMillisecondSeenDates } from '../immersion-tracker/lexical-rollups';
import { recoverForSync } from '../immersion-tracker/playback-writer';
import { withMaintenanceLock } from '../immersion-tracker/compaction-file';
import {
  LexiconResolver,
  mergeAnime,
  mergeExcludedWords,
  mergeMediaMetadata,
  mergeVideos,
} from './merge-catalog';
import { mergeSessions } from './merge-sessions';
import { copyRemoteOnlyRollups, refreshRollupsForNewSessions } from './merge-rollups';
import {
  assertMergeableSchema,
  createEmptyMergeSummary,
  tableExists,
  type SyncMergeSummary,
} from './shared';
import { openLibsqlSyncDb, selectAll, type SyncDb } from './libsql-driver';
import { publishStats, reconcileLibrary } from '../immersion-tracker/library-catalog';
import { WATCHING_DISMISSALS_SCHEMA } from '../immersion-tracker/library-schema';

export type { SyncMergeSummary } from './shared';

function mergeWatchingDismissals(local: SyncDb, remote: SyncDb) {
  if (!tableExists(remote, 'imm_watching_dismissals')) return;
  local.exec(WATCHING_DISMISSALS_SCHEMA);
  // A tie favors Undo. Session identity breaks remaining ties in both directions.
  const merge = local.query(`INSERT INTO imm_watching_dismissals
    (show_key,session_uuid,started_at_ms,dismissed,updated_at_ms) VALUES(?,?,?,?,?)
    ON CONFLICT(show_key) DO UPDATE SET session_uuid=excluded.session_uuid,
      started_at_ms=excluded.started_at_ms,dismissed=excluded.dismissed,updated_at_ms=excluded.updated_at_ms
    WHERE (excluded.updated_at_ms,-excluded.dismissed,excluded.started_at_ms,excluded.session_uuid)
        > (updated_at_ms,-dismissed,started_at_ms,session_uuid)`);
  for (const row of selectAll(remote, 'SELECT * FROM imm_watching_dismissals')) {
    merge.run(row.show_key, row.session_uuid, row.started_at_ms, row.dismissed, row.updated_at_ms);
  }
}

/**
 * Merge a snapshot of another machine's immersion database into the local
 * one. Insert-only union keyed on natural keys (session_uuid, video_key,
 * normalized_title_key, word/kanji identity); lifetime and rollup aggregates
 * are updated incrementally so history older than the session retention
 * window is preserved on both sides. Idempotent: re-merging the same
 * snapshot is a no-op.
 *
 * A library entry's franchise override (`group_override`) is last-writer-wins
 * by `group_override_updated_at`. The AniList relation cache
 * (`imm_anilist_media`, `imm_anilist_relations`) is not merged: each machine
 * rebuilds it from AniList.
 */
export function mergeSnapshotIntoDb(localDbPath: string, snapshotPath: string): SyncMergeSummary {
  if (!fs.existsSync(localDbPath)) {
    throw new Error(`Local stats database not found: ${localDbPath}`);
  }
  if (!fs.existsSync(snapshotPath)) {
    throw new Error(`Snapshot database not found: ${snapshotPath}`);
  }

  return withMaintenanceLock(localDbPath, 'sync', (file) => mergeSnapshot(file, snapshotPath));
}

function mergeSnapshot(localDbPath: string, snapshotPath: string): SyncMergeSummary {
  const remote = openLibsqlSyncDb(snapshotPath, { readonly: true });
  let local: ReturnType<typeof openLibsqlSyncDb>;
  try {
    local = openLibsqlSyncDb(localDbPath, { create: false });
  } catch (error) {
    remote.close();
    throw error;
  }
  try {
    assertMergeableSchema(remote, 'Snapshot');
    assertMergeableSchema(local, 'Local');
    recoverForSync(localDbPath);

    const summary = createEmptyMergeSummary();
    local.exec('PRAGMA foreign_keys = ON');
    local.exec('PRAGMA busy_timeout = 5000');
    local.exec('BEGIN IMMEDIATE');
    try {
      initializeRollupArchive({ prepare: (sql) => local.query(sql) });
      const animeIdMap = mergeAnime(local, remote, summary);
      const { videoIdMap, addedVideoIds } = mergeVideos(local, remote, animeIdMap, summary);
      mergeMediaMetadata(local, remote, videoIdMap, addedVideoIds);
      // A sync snapshot may itself be the destination and has no private catalog.
      if (tableExists(local, 'library_bindings')) {
        // Bind newly imported shows before updating existing incomplete matches.
        reconcileLibrary(local.database);
        const updates = selectAll(
          local,
          `WITH bound AS (
          SELECT a.anime_id, a.description, a.episodes_total, COALESCE(a.anilist_id, a.tmdb_id) provider,
            CASE WHEN b.season=1 THEN t.data ELSE s.data END details
          FROM library_bindings b JOIN imm_anime a USING(anime_id)
          LEFT JOIN library_titles t USING(key)
          LEFT JOIN library_seasons s ON b.key=s.key AND b.season=s.season
          WHERE b.manual=0 AND a.media_kind!='youtube'
        ) SELECT anime_id FROM bound WHERE description IS NOT NULL
          OR (provider IS NOT NULL AND json_extract(details,'$.providerId') IS NULL)
          OR (episodes_total IS NOT NULL AND json_extract(details,'$.episodesTotal') IS NULL)
          OR (json_extract(details,'$.poster') IS NULL AND EXISTS (
            SELECT 1 FROM imm_videos v JOIN imm_media_art m USING(video_id)
            WHERE v.anime_id=bound.anime_id AND m.cover_url LIKE 'https://%'))`,
        );
        const merged = new Set(animeIdMap.values());
        for (const row of updates) {
          const id = Number(row.anime_id);
          if (merged.has(id)) publishStats(local.database, id);
        }
      }
      mergeExcludedWords(local, remote, summary);
      mergeWatchingDismissals(local, remote);

      copyRemoteOnlyRollups(local, remote, videoIdMap, summary);
      repairMillisecondSeenDates(local.database);
      const lexicon = new LexiconResolver(local, remote, summary);
      const { newSessionIds } = mergeSessions(
        local,
        remote,
        videoIdMap,
        animeIdMap,
        lexicon,
        summary,
      );
      lexicon.applyFrequencyDeltas();
      refreshRollupsForNewSessions(local, newSessionIds, summary);

      local.exec('COMMIT');
      return summary;
    } catch (error) {
      local.exec('ROLLBACK');
      throw error;
    }
  } finally {
    local.close();
    remote.close();
  }
}

export function formatMergeSummary(summary: SyncMergeSummary): string {
  const lines = [
    `Sessions merged: ${summary.sessionsMerged} (${summary.sessionsAlreadyPresent} already present, ${summary.activeSessionsSkipped} unfinished skipped)`,
  ];
  const detail: string[] = [];
  if (summary.animeAdded) detail.push(`${summary.animeAdded} series`);
  if (summary.videosAdded) detail.push(`${summary.videosAdded} videos`);
  if (summary.wordsAdded) detail.push(`${summary.wordsAdded} words`);
  if (summary.kanjiAdded) detail.push(`${summary.kanjiAdded} kanji`);
  if (summary.subtitleLinesAdded) detail.push(`${summary.subtitleLinesAdded} subtitle lines`);
  if (summary.excludedWordsAdded) detail.push(`${summary.excludedWordsAdded} excluded words`);
  if (detail.length > 0) lines.push(`Added: ${detail.join(', ')}`);
  if (summary.dailyRollupsCopied || summary.monthlyRollupsCopied) {
    lines.push(
      `Historical rollups copied: ${summary.dailyRollupsCopied} daily, ${summary.monthlyRollupsCopied} monthly`,
    );
  }
  if (summary.rollupGroupsRecomputed) {
    lines.push(`Rollup groups recomputed: ${summary.rollupGroupsRecomputed}`);
  }
  return lines.join('\n');
}
