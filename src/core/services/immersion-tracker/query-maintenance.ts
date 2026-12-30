import { createHash } from 'node:crypto';
import { immediateTransaction, type DatabaseSync } from './sqlite';
import { buildCoverBlobReference, normalizeCoverBlobBytes } from './storage';
import {
  recomputeLifetimeAnimeFromMedia,
  recomputeLifetimeGlobalFromSummaries,
  repairLifetimeSummariesInTransaction,
  shouldBackfillLifetimeSummaries,
} from './lifetime';
import { nowMs } from './time';
import { resolveAnimeAnilistConflictInTransaction } from './anime-season-repair';
import { deleteMaintenanceBatch } from './query-delete-maintenance';
import { PartOfSpeech } from '../../../types';
import { deriveStoredPartOfSpeech } from '../tokenizer/part-of-speech';
import { isCompleteReadingForSurface } from '../tokenizer/known-word-match';
import { isProperNoun } from './countable-words';
import { isVocabularyStatsRowVisible, type VocabularyVisibilityRow } from './vocabulary-visibility';
import {
  cleanupUnusedCoverArtBlobHash,
  findSharedCoverBlobHash,
  toDbTimestamp,
} from './query-shared';

type CleanupVocabularyRow = {
  id: number;
  word: string;
  headword: string;
  reading: string | null;
  headword_reading: string;
  part_of_speech: string | null;
  pos1: string | null;
  pos2: string | null;
  pos3: string | null;
  first_seen: number | null;
  last_seen: number | null;
  frequency: number | null;
};

type ResolvedVocabularyPos = {
  headword: string;
  reading: string;
  hasPosMetadata: boolean;
  partOfSpeech: PartOfSpeech;
  pos1: string;
  pos2: string;
  pos3: string;
};

type CleanupVocabularyStatsOptions = {
  write?: <T>(work: () => T) => Promise<T>;
  resolveLegacyPos?: (row: CleanupVocabularyRow) => Promise<{
    headword: string;
    reading: string;
    partOfSpeech: string;
    pos1: string;
    pos2: string;
    pos3: string;
  } | null>;
};

function normalizePosField(value: string | null | undefined): string {
  return typeof value === 'string' ? value.trim() : '';
}

function resolveStoredVocabularyPos(row: CleanupVocabularyRow): ResolvedVocabularyPos | null {
  const headword = normalizePosField(row.headword);
  const reading = normalizePosField(row.reading);
  const partOfSpeechRaw = typeof row.part_of_speech === 'string' ? row.part_of_speech.trim() : '';
  const pos1 = normalizePosField(row.pos1);
  const pos2 = normalizePosField(row.pos2);
  const pos3 = normalizePosField(row.pos3);

  if (!headword && !reading && !partOfSpeechRaw && !pos1 && !pos2 && !pos3) {
    return null;
  }

  return {
    headword: headword || normalizePosField(row.word),
    reading,
    hasPosMetadata: Boolean(partOfSpeechRaw || pos1 || pos2 || pos3),
    partOfSpeech: deriveStoredPartOfSpeech({
      partOfSpeech: partOfSpeechRaw,
      pos1,
    }),
    pos1,
    pos2,
    pos3,
  };
}

function hasStructuredPos(pos: ResolvedVocabularyPos | null): boolean {
  return Boolean(pos?.hasPosMetadata && (pos.pos1 || pos.pos2 || pos.pos3 || pos.partOfSpeech));
}

function needsLegacyVocabularyMetadataRepair(
  row: CleanupVocabularyRow,
  stored: ResolvedVocabularyPos | null,
): boolean {
  if (!stored) {
    return true;
  }

  if (!hasStructuredPos(stored)) {
    return true;
  }

  if (!stored.reading) {
    return true;
  }

  if (!stored.headword) {
    return true;
  }

  return stored.headword === normalizePosField(row.word);
}

function shouldUpdateStoredVocabularyPos(
  row: CleanupVocabularyRow,
  next: ResolvedVocabularyPos,
): boolean {
  return (
    normalizePosField(row.headword) !== next.headword ||
    normalizePosField(row.reading) !== next.reading ||
    (next.hasPosMetadata &&
      (normalizePosField(row.part_of_speech) !== next.partOfSpeech ||
        normalizePosField(row.pos1) !== next.pos1 ||
        normalizePosField(row.pos2) !== next.pos2 ||
        normalizePosField(row.pos3) !== next.pos3))
  );
}

/** The stored dictionary-form reading, or the word's own reading when it is the dictionary form. */
function resolveHeadwordReading(
  row: CleanupVocabularyRow,
  resolved: ResolvedVocabularyPos | null,
): string {
  const headword = resolved?.headword ?? row.headword;
  if (headword === row.headword && row.headword_reading) return row.headword_reading;
  const reading = resolved?.reading ?? '';
  return row.word === headword && reading && isCompleteReadingForSurface(headword, reading)
    ? reading
    : '';
}

function chooseMergedPartOfSpeech(
  current: string | null | undefined,
  incoming: ResolvedVocabularyPos,
): string {
  const normalizedCurrent = normalizePosField(current);
  if (
    normalizedCurrent &&
    normalizedCurrent !== PartOfSpeech.other &&
    incoming.partOfSpeech === PartOfSpeech.other
  ) {
    return normalizedCurrent;
  }
  return incoming.partOfSpeech;
}

async function maybeResolveLegacyVocabularyPos(
  row: CleanupVocabularyRow,
  options: CleanupVocabularyStatsOptions,
): Promise<ResolvedVocabularyPos | null> {
  const stored = resolveStoredVocabularyPos(row);
  if (!needsLegacyVocabularyMetadataRepair(row, stored) || !options.resolveLegacyPos) {
    return stored;
  }

  const resolved = await options.resolveLegacyPos(row);
  if (resolved) {
    const headword = normalizePosField(resolved.headword) || normalizePosField(row.word);
    // The recorded reading comes from the subtitle line. The resolver only sees the word
    // alone, so it would guess あく for a 開く that was read ひらく.
    const recordedReading =
      row.word === headword && row.headword === headword ? row.headword_reading : '';
    return {
      headword,
      reading: recordedReading || normalizePosField(resolved.reading),
      hasPosMetadata: true,
      partOfSpeech: deriveStoredPartOfSpeech({
        partOfSpeech: resolved.partOfSpeech,
        pos1: resolved.pos1,
      }),
      pos1: normalizePosField(resolved.pos1),
      pos2: normalizePosField(resolved.pos2),
      pos3: normalizePosField(resolved.pos3),
    };
  }

  return stored;
}

export async function cleanupVocabularyStats(
  db: DatabaseSync,
  options: CleanupVocabularyStatsOptions = {},
): Promise<{ scanned: number; kept: number; deleted: number; repaired: number }> {
  const selectWords = `SELECT id, word, headword, reading, headword_reading, part_of_speech, pos1, pos2, pos3, first_seen, last_seen, frequency
       FROM imm_words`;
  // Names are left alone: a character name's POS tags describe an unrelated parse.
  const rows = db.prepare(selectWords + ' WHERE is_name = 0').all() as CleanupVocabularyRow[];
  const readCurrent = db.prepare(selectWords + ' WHERE id = ?');
  const findDuplicateStmt = db.prepare(
    `SELECT id, part_of_speech, pos1, pos2, pos3, first_seen, last_seen, frequency
     FROM imm_words
     WHERE headword = ? AND word = ? AND reading = ? AND is_name = ? AND id != ?`,
  );
  const deleteStmt = db.prepare('DELETE FROM imm_words WHERE id = ?');
  const updateStmt = db.prepare(
    `UPDATE imm_words
     SET headword = ?, reading = ?, headword_reading = ?, is_name = ?,
         part_of_speech = ?, pos1 = ?, pos2 = ?, pos3 = ?
     WHERE id = ?`,
  );
  const mergeWordStmt = db.prepare(
    `UPDATE imm_words
     SET
       frequency = COALESCE(frequency, 0) + ?,
       headword_reading = COALESCE(NULLIF(headword_reading, ''), ?),
       part_of_speech = ?,
       pos1 = ?,
       pos2 = ?,
       pos3 = ?,
       first_seen = MIN(COALESCE(first_seen, ?), ?),
       last_seen = MAX(COALESCE(last_seen, ?), ?)
     WHERE id = ?`,
  );
  const moveOccurrencesStmt = db.prepare(
    `INSERT INTO imm_word_line_occurrences (line_id, word_id, occurrence_count, seen_ms)
     SELECT line_id, ?, occurrence_count, seen_ms
     FROM imm_word_line_occurrences
     WHERE word_id = ?
     ON CONFLICT(line_id, word_id) DO UPDATE SET
       occurrence_count = imm_word_line_occurrences.occurrence_count + excluded.occurrence_count,
       seen_ms = COALESCE(imm_word_line_occurrences.seen_ms, excluded.seen_ms)`,
  );
  const deleteOccurrencesStmt = db.prepare(
    'DELETE FROM imm_word_line_occurrences WHERE word_id = ?',
  );
  const selectVisibilityInputsStmt = db.prepare(
    `SELECT word, headword, reading, headword_reading AS headwordReading,
       is_name AS isName, part_of_speech AS partOfSpeech,
       pos1, pos2, pos3, frequency_rank AS frequencyRank
     FROM imm_words
     WHERE id = ?`,
  );
  const updateVisibilityStmt = db.prepare(
    `UPDATE imm_words SET vocabulary_visible = ? WHERE id = ? AND vocabulary_visible IS NOT ?`,
  );
  // Repairs rewrite the visibility predicate's inputs, and the vocabulary summary
  // and new-word rollups read the persisted result, so re-derive it after each one.
  const syncWordVisibility = (wordId: number): void => {
    // The scan awaits POS resolution, so another writer may have removed the word.
    const stored = selectVisibilityInputsStmt.get(wordId) as VocabularyVisibilityRow | null;
    if (!stored) return;
    const visible = isVocabularyStatsRowVisible(stored) ? 1 : 0;
    updateVisibilityStmt.run(visible, wordId, visible);
  };
  const mergedRows = new Map<number, CleanupVocabularyRow>();
  const keptIds = new Set<number>();
  const sameInputs = (a: CleanupVocabularyRow, b: CleanupVocabularyRow) =>
    a.word === b.word &&
    a.headword === b.headword &&
    a.reading === b.reading &&
    a.part_of_speech === b.part_of_speech &&
    a.pos1 === b.pos1 &&
    a.pos2 === b.pos2 &&
    a.pos3 === b.pos3;
  const summary = { scanned: rows.length, kept: 0, deleted: 0, repaired: 0 };

  // Tokenization may take seconds. Only hold the writer during each short
  // batch of database changes, including merges and occurrence updates.
  const write = options.write ?? (async <T>(work: () => T) => immediateTransaction(db, work));
  for (let start = 0; start < rows.length; ) {
    const batch: { row: CleanupVocabularyRow; resolvedPos: ResolvedVocabularyPos | null }[] = [];
    for (const row of rows.slice(start, start + 100)) {
      batch.push({ row, resolvedPos: await maybeResolveLegacyVocabularyPos(row, options) });
    }
    start += batch.length;
    const committed = await write(() => {
      const merged = new Map<number, CleanupVocabularyRow>();
      const rescan: CleanupVocabularyRow[] = [];
      const kept: number[] = [];
      let deleted = 0;
      let repaired = 0;
      for (const { row: scanned, resolvedPos } of batch) {
        const row = readCurrent.get(scanned.id) as CleanupVocabularyRow | undefined;
        if (!row) continue;
        // Don't apply a tokenizer result to a replaced or reclassified word.
        if (!sameInputs(row, scanned)) {
          const destination = merged.get(row.id) ?? mergedRows.get(row.id);
          // Re-tokenize our own merge outside this transaction. Leave a
          // subsequent edit from another writer alone.
          if (destination && sameInputs(row, destination)) rescan.push(row);
          else kept.push(row.id);
          continue;
        }
        const headwordReading = resolveHeadwordReading(row, resolvedPos);
        const shouldRepair = Boolean(
          resolvedPos &&
          (shouldUpdateStoredVocabularyPos(row, resolvedPos) ||
            headwordReading !== row.headword_reading),
        );
        if (resolvedPos && shouldRepair) {
          const isName = isProperNoun(resolvedPos.pos2) ? 1 : 0;
          const duplicate = findDuplicateStmt.get(
            resolvedPos.headword,
            row.word,
            resolvedPos.reading,
            isName,
            row.id,
          ) as {
            id: number;
            part_of_speech: string | null;
            pos1: string | null;
            pos2: string | null;
            pos3: string | null;
            first_seen: number | null;
            last_seen: number | null;
            frequency: number | null;
          } | null;
          if (duplicate) {
            moveOccurrencesStmt.run(duplicate.id, row.id);
            deleteOccurrencesStmt.run(row.id);
            mergeWordStmt.run(
              row.frequency ?? 0,
              headwordReading,
              chooseMergedPartOfSpeech(duplicate.part_of_speech, resolvedPos),
              normalizePosField(duplicate.pos1) || resolvedPos.pos1,
              normalizePosField(duplicate.pos2) || resolvedPos.pos2,
              normalizePosField(duplicate.pos3) || resolvedPos.pos3,
              row.first_seen ?? duplicate.first_seen ?? 0,
              row.first_seen ?? duplicate.first_seen ?? 0,
              row.last_seen ?? duplicate.last_seen ?? 0,
              row.last_seen ?? duplicate.last_seen ?? 0,
              duplicate.id,
            );
            syncWordVisibility(duplicate.id);
            const destination = readCurrent.get(duplicate.id) as CleanupVocabularyRow;
            if (
              !isName &&
              (destination.part_of_speech !== duplicate.part_of_speech ||
                destination.pos1 !== duplicate.pos1 ||
                destination.pos2 !== duplicate.pos2 ||
                destination.pos3 !== duplicate.pos3)
            )
              merged.set(duplicate.id, destination);
            deleteStmt.run(row.id);
            repaired += 1;
            deleted += 1;
            continue;
          }

          updateStmt.run(
            resolvedPos.headword,
            resolvedPos.reading,
            headwordReading,
            isName,
            resolvedPos.partOfSpeech,
            resolvedPos.pos1,
            resolvedPos.pos2,
            resolvedPos.pos3,
            row.id,
          );
          syncWordVisibility(row.id);
          repaired += 1;
        }

        const effectiveRow = {
          word: row.word,
          headword: resolvedPos?.headword ?? row.headword,
          reading: resolvedPos?.reading ?? row.reading,
          headwordReading,
          partOfSpeech: resolvedPos?.hasPosMetadata ? resolvedPos.partOfSpeech : row.part_of_speech,
          pos1: resolvedPos?.pos1 ?? row.pos1,
          pos2: resolvedPos?.pos2 ?? row.pos2,
          pos3: resolvedPos?.pos3 ?? row.pos3,
        };
        const missingPos =
          !normalizePosField(effectiveRow.partOfSpeech) &&
          !normalizePosField(effectiveRow.pos1) &&
          !normalizePosField(effectiveRow.pos2) &&
          !normalizePosField(effectiveRow.pos3);
        if (missingPos || !isVocabularyStatsRowVisible(effectiveRow)) {
          deleteStmt.run(row.id);
          deleted += 1;
          continue;
        }
        kept.push(row.id);
      }
      return { kept, deleted, repaired, merged, rescan };
    });
    for (const id of committed.kept) keptIds.add(id);
    for (const [id, row] of committed.merged) {
      mergedRows.set(id, row);
      // A destination earlier in the scan has already contributed to kept.
      if (keptIds.delete(id)) rows.push(row);
    }
    rows.push(...committed.rescan);
    summary.kept = keptIds.size;
    summary.deleted += committed.deleted;
    summary.repaired += committed.repaired;
  }
  return summary;
}

/**
 * Drop the cached art of every episode in a library entry. Used when a manual
 * relink points at a title with no artwork, so the previous link's cover does
 * not keep standing in for it.
 */
export function clearAnimeCoverArt(db: DatabaseSync, animeId: number): void {
  const rows = db
    .prepare(
      `SELECT m.cover_blob_hash AS coverBlobHash
       FROM imm_media_art m
       JOIN imm_videos v ON v.video_id = m.video_id
       WHERE v.anime_id = ?`,
    )
    .all(animeId) as Array<{ coverBlobHash: string | null }>;
  if (rows.length === 0) return;
  db.prepare(
    'DELETE FROM imm_media_art WHERE video_id IN (SELECT video_id FROM imm_videos WHERE anime_id = ?)',
  ).run(animeId);
  for (const hash of new Set(rows.map((row) => row.coverBlobHash))) {
    cleanupUnusedCoverArtBlobHash(db, hash);
  }
}

export function upsertCoverArt(
  db: DatabaseSync,
  videoId: number,
  art: {
    anilistId: number | null;
    coverUrl: string | null;
    coverBlob: ArrayBuffer | Uint8Array | Buffer | null;
    titleRomaji: string | null;
    titleEnglish: string | null;
    episodesTotal: number | null;
  },
): void {
  const existing = db
    .prepare(
      `
        SELECT cover_blob_hash AS coverBlobHash
        FROM imm_media_art
        WHERE video_id = ?
      `,
    )
    .get(videoId) as { coverBlobHash: string | null } | undefined;
  const sharedCoverBlobHash = findSharedCoverBlobHash(db, videoId, art.anilistId, art.coverUrl);
  const fetchedAtMs = toDbTimestamp(nowMs());
  const coverBlob = normalizeCoverBlobBytes(art.coverBlob);
  const computedCoverBlobHash =
    coverBlob && coverBlob.length > 0 ? createHash('sha256').update(coverBlob).digest('hex') : null;
  let coverBlobHash = computedCoverBlobHash ?? sharedCoverBlobHash ?? null;
  if (!coverBlobHash && (!coverBlob || coverBlob.length === 0)) {
    coverBlobHash = existing?.coverBlobHash ?? null;
  }

  if (computedCoverBlobHash && coverBlob && coverBlob.length > 0) {
    db.prepare(
      `
        INSERT INTO imm_cover_art_blobs (blob_hash, cover_blob, CREATED_DATE, LAST_UPDATE_DATE)
        VALUES (?, ?, ?, ?)
        ON CONFLICT(blob_hash) DO UPDATE SET
          LAST_UPDATE_DATE = excluded.LAST_UPDATE_DATE
      `,
    ).run(computedCoverBlobHash, coverBlob, fetchedAtMs, fetchedAtMs);
  }

  db.prepare(
    `
    INSERT INTO imm_media_art (
      video_id, anilist_id, cover_url, cover_blob, cover_blob_hash,
      title_romaji, title_english, episodes_total,
      fetched_at_ms, CREATED_DATE, LAST_UPDATE_DATE
    ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
    ON CONFLICT(video_id) DO UPDATE SET
      anilist_id = excluded.anilist_id,
      cover_url = excluded.cover_url,
      cover_blob = excluded.cover_blob,
      cover_blob_hash = excluded.cover_blob_hash,
      title_romaji = excluded.title_romaji,
      title_english = excluded.title_english,
      episodes_total = excluded.episodes_total,
      fetched_at_ms = excluded.fetched_at_ms,
      LAST_UPDATE_DATE = excluded.LAST_UPDATE_DATE
  `,
  ).run(
    videoId,
    art.anilistId,
    art.coverUrl,
    coverBlobHash ? buildCoverBlobReference(coverBlobHash) : coverBlob,
    coverBlobHash,
    art.titleRomaji,
    art.titleEnglish,
    art.episodesTotal,
    fetchedAtMs,
    fetchedAtMs,
    fetchedAtMs,
  );

  if (existing?.coverBlobHash !== coverBlobHash) {
    cleanupUnusedCoverArtBlobHash(db, existing?.coverBlobHash ?? null);
  }
}

export function updateAnimeAnilistInfo(
  db: DatabaseSync,
  videoId: number,
  info: {
    anilistId: number;
    titleRomaji: string | null;
    titleEnglish: string | null;
    titleNative: string | null;
    episodesTotal: number | null;
    exactTitleMatch?: boolean;
  },
): void {
  immediateTransaction(db, () => updateAnimeAnilistInfoInTransaction(db, videoId, info));
}

export function updateAnimeAnilistInfoInTransaction(
  db: DatabaseSync,
  videoId: number,
  info: Parameters<typeof updateAnimeAnilistInfo>[2],
): void {
  const row = db.prepare('SELECT anime_id FROM imm_videos WHERE video_id = ?').get(videoId) as {
    anime_id: number | null;
  } | null;
  if (!row?.anime_id) return;

  const repair = resolveAnimeAnilistConflictInTransaction(db, row.anime_id, info.anilistId, {
    matchConfidence:
      info.exactTitleMatch === true ? 'exact' : info.exactTitleMatch === false ? 'weak' : undefined,
  });
  if (repair.mergeRecommended || repair.anilistAssignmentBlocked) return;
  const targetRow = db
    .prepare('SELECT anime_id FROM imm_videos WHERE video_id = ?')
    .get(videoId) as {
    anime_id: number | null;
  } | null;
  if (!targetRow?.anime_id) return;

  db.prepare(
    `
    UPDATE imm_anime
    SET
      anilist_id = COALESCE(?, anilist_id),
      title_romaji = COALESCE(?, title_romaji),
      title_english = COALESCE(?, title_english),
      title_native = COALESCE(?, title_native),
      episodes_total = COALESCE(?, episodes_total),
      LAST_UPDATE_DATE = ?
    WHERE anime_id = ?
  `,
  ).run(
    info.anilistId,
    info.titleRomaji,
    info.titleEnglish,
    info.titleNative,
    info.episodesTotal,
    toDbTimestamp(nowMs()),
    targetRow.anime_id,
  );
  if (shouldBackfillLifetimeSummaries(db)) {
    repairLifetimeSummariesInTransaction(db);
  } else {
    const affectedAnimeIds = new Set(repair.affectedAnimeIds);
    affectedAnimeIds.add(row.anime_id);
    affectedAnimeIds.add(targetRow.anime_id);
    recomputeLifetimeAnimeFromMedia(db, [...affectedAnimeIds]);
    recomputeLifetimeGlobalFromSummaries(db);
  }
}

export function markVideoWatched(
  db: DatabaseSync,
  videoId: number,
  watched: boolean,
  completionMs?: number,
): void {
  // A delayed completion must not overwrite a newer decision or a clear at the same time.
  const at = completionMs ?? nowMs();
  db.prepare(
    `UPDATE imm_videos SET watched = ?, watched_updated_at_ms = ?, LAST_UPDATE_DATE = ?
     WHERE video_id = ? AND (? IS NULL OR watched_updated_at_ms IS NULL OR watched_updated_at_ms < ?)`,
  ).run(watched ? 1 : 0, at, toDbTimestamp(nowMs()), videoId, completionMs ?? null, at);
}

export function getVideoDurationMs(db: DatabaseSync, videoId: number): number {
  const row = db.prepare('SELECT duration_ms FROM imm_videos WHERE video_id = ?').get(videoId) as {
    duration_ms: number;
  } | null;
  return row?.duration_ms ?? 0;
}

export function isVideoWatched(db: DatabaseSync, videoId: number): boolean {
  const row = db.prepare('SELECT watched FROM imm_videos WHERE video_id = ?').get(videoId) as {
    watched: number;
  } | null;
  return row?.watched === 1;
}

export function deleteSession(db: DatabaseSync, sessionId: number): void {
  deleteMaintenanceBatch(db, [{ kind: 'session', sessionId }]);
}

export function deleteSessions(db: DatabaseSync, sessionIds: number[]): void {
  if (sessionIds.length === 0) return;
  deleteMaintenanceBatch(db, [{ kind: 'sessions', sessionIds }]);
}

/**
 * Delete an entire library entry: every episode of the anime, all of their
 * sessions and derived stats, and the anime row itself.
 */
export function deleteAnime(db: DatabaseSync, animeId: number): void {
  deleteMaintenanceBatch(db, [{ kind: 'anime', animeId }]);
}

export function deleteVideo(db: DatabaseSync, videoId: number): void {
  deleteMaintenanceBatch(db, [{ kind: 'video', videoId }]);
}
