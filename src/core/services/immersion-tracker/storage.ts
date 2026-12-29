import { sameTitleNamespaceSql, type MediaKind } from '../../../shared/media-kind';
import { createHash } from 'node:crypto';
import { isCompleteReadingForSurface } from '../tokenizer/known-word-match';
import path from 'node:path';
import { parseMediaInfo, parseMediaTitleInfo } from '../../../jimaku/utils';
import { normalizeTitleIdentity } from '../../utils/title-normalization';
import type { DatabaseSync } from './sqlite';
import { initializeRollupArchive } from './rollup-archive';
import { nowMs } from './time';
import { recomputeLifetimeAnimeCompleted, recomputeLifetimeAnimeFromMedia } from './lifetime';
import { ensureLexicalDailyRollupTables, markLexicalDailyRollupsReady } from './lexical-rollups';
import { isVocabularyStatsRowVisible, type VocabularyVisibilityRow } from './vocabulary-visibility';
import { migrateLibrary, withLegacyHome } from './library-migration';
import { SCHEMA_VERSION } from './types';
import type { QueuedWrite, VideoMetadata, YoutubeVideoMetadata } from './types';
import { toDbTimestamp } from './query-shared';
import { ensureAnimeGroupingSchema } from './anilist-relation-cache';

export interface TrackerPreparedStatements {
  telemetryInsertStmt: ReturnType<DatabaseSync['prepare']>;
  sessionCheckpointStmt: ReturnType<DatabaseSync['prepare']>;
  eventInsertStmt: ReturnType<DatabaseSync['prepare']>;
  wordUpsertStmt: ReturnType<DatabaseSync['prepare']>;
  kanjiUpsertStmt: ReturnType<DatabaseSync['prepare']>;
  subtitleLineInsertStmt: ReturnType<DatabaseSync['prepare']>;
  wordSelectStmt: ReturnType<DatabaseSync['prepare']>;
  wordVisibilityUpdateStmt: ReturnType<DatabaseSync['prepare']>;
  kanjiIdSelectStmt: ReturnType<DatabaseSync['prepare']>;
  wordLineOccurrenceUpsertStmt: ReturnType<DatabaseSync['prepare']>;
  kanjiLineOccurrenceUpsertStmt: ReturnType<DatabaseSync['prepare']>;
  videoAnimeIdSelectStmt: ReturnType<DatabaseSync['prepare']>;
}

export interface AnimeRecordInput {
  mediaKind?: MediaKind;
  parsedTitle: string;
  canonicalTitle: string;
  seasonScope?: number | null;
  anilistId: number | null;
  titleRomaji: string | null;
  titleEnglish: string | null;
  titleNative: string | null;
  metadataJson: string | null;
}

export interface VideoAnimeLinkInput {
  animeId: number | null;
  parsedBasename: string | null;
  parsedTitle: string | null;
  parsedSeason: number | null;
  parsedEpisode: number | null;
  parserSource: string | null;
  parserConfidence: number | null;
  parseMetadataJson: string | null;
}

function buildYoutubeChannelAnimeIdentity(metadata: YoutubeVideoMetadata): {
  parsedTitle: string;
  canonicalTitle: string;
  metadataJson: string;
} | null {
  const channelId = metadata.channelId?.trim() || null;
  const channelUrl = metadata.channelUrl?.trim() || null;
  const channelName = metadata.channelName?.trim() || null;
  const uploaderId = metadata.uploaderId?.trim() || null;
  const videoTitle = metadata.videoTitle?.trim() || null;

  const parsedTitle = channelId
    ? `youtube-channel:${channelId}`
    : channelUrl
      ? `youtube-channel-url:${channelUrl}`
      : channelName
        ? `youtube-channel-name:${channelName}`
        : null;
  if (!parsedTitle) {
    return null;
  }

  return {
    parsedTitle,
    canonicalTitle: channelName || uploaderId || videoTitle || parsedTitle,
    metadataJson: JSON.stringify({
      source: 'youtube-channel',
      channelId,
      channelUrl,
      channelName,
      uploaderId,
    }),
  };
}

const COVER_BLOB_REFERENCE_PREFIX = '__subminer_cover_blob_ref__:';
const WAL_JOURNAL_SIZE_LIMIT_BYTES = 64 * 1024 * 1024;

export type CoverBlobBytes = ArrayBuffer | Uint8Array | Buffer;

export function buildCoverBlobReference(hash: string): Buffer {
  return Buffer.from(`${COVER_BLOB_REFERENCE_PREFIX}${hash}`, 'utf8');
}

export function normalizeCoverBlobBytes(blob: CoverBlobBytes | null | undefined): Buffer | null {
  if (!blob) {
    return null;
  }
  if (Buffer.isBuffer(blob)) {
    return blob;
  }
  if (blob instanceof ArrayBuffer) {
    return Buffer.from(blob);
  }
  return Buffer.from(blob.buffer, blob.byteOffset, blob.byteLength);
}

export function parseCoverBlobReference(blob: CoverBlobBytes | null | undefined): string | null {
  const normalizedBlob = normalizeCoverBlobBytes(blob);
  if (!normalizedBlob || normalizedBlob.length === 0) {
    return null;
  }
  const value = normalizedBlob.toString('utf8');
  if (!value.startsWith(COVER_BLOB_REFERENCE_PREFIX)) {
    return null;
  }
  const hash = value.slice(COVER_BLOB_REFERENCE_PREFIX.length);
  return hash.length > 0 ? hash : null;
}

function deduplicateExistingCoverArtRows(db: DatabaseSync): void {
  const rows = db
    .prepare(
      `
        SELECT video_id, cover_blob, cover_blob_hash
        FROM imm_media_art
        WHERE cover_blob IS NOT NULL
      `,
    )
    .all() as Array<{
    video_id: number;
    cover_blob: CoverBlobBytes | null;
    cover_blob_hash: string | null;
  }>;

  if (rows.length === 0) {
    return;
  }

  const nowMsValue = toDbTimestamp(nowMs());
  const upsertBlobStmt = db.prepare(`
    INSERT INTO imm_cover_art_blobs (blob_hash, cover_blob, CREATED_DATE, LAST_UPDATE_DATE)
    VALUES (?, ?, ?, ?)
    ON CONFLICT(blob_hash) DO UPDATE SET
      LAST_UPDATE_DATE = excluded.LAST_UPDATE_DATE
  `);
  const updateMediaStmt = db.prepare(`
    UPDATE imm_media_art
    SET cover_blob = ?, cover_blob_hash = ?, LAST_UPDATE_DATE = ?
    WHERE video_id = ?
  `);

  for (const row of rows) {
    const coverBlob = normalizeCoverBlobBytes(row.cover_blob);
    if (!coverBlob || coverBlob.length === 0) {
      continue;
    }

    const refHash = parseCoverBlobReference(coverBlob);
    if (refHash) {
      if (row.cover_blob_hash !== refHash) {
        updateMediaStmt.run(coverBlob, refHash, nowMsValue, row.video_id);
      }
      continue;
    }

    const hash = createHash('sha256').update(coverBlob).digest('hex');
    upsertBlobStmt.run(hash, coverBlob, nowMsValue, nowMsValue);
    updateMediaStmt.run(buildCoverBlobReference(hash), hash, nowMsValue, row.video_id);
  }
}

function hasColumn(db: DatabaseSync, tableName: string, columnName: string): boolean {
  return db
    .prepare(`PRAGMA table_info(${tableName})`)
    .all()
    .some((row: unknown) => (row as { name: string }).name === columnName);
}

function getColumnType(db: DatabaseSync, tableName: string, columnName: string): string | null {
  const row = (
    db.prepare(`PRAGMA table_info(${tableName})`).all() as Array<{
      name: string;
      type: string;
    }>
  ).find((entry) => entry.name === columnName);
  return row?.type ?? null;
}

function addColumnIfMissing(
  db: DatabaseSync,
  tableName: string,
  columnName: string,
  columnType = 'INTEGER',
): void {
  if (!hasColumn(db, tableName, columnName)) {
    db.exec(`ALTER TABLE ${tableName} ADD COLUMN ${columnName} ${columnType}`);
  }
}

/**
 * Copy each subtitle line's timestamp onto its word/kanji occurrence rows.
 *
 * Vocabulary aggregates used to be recomputed by joining every occurrence back
 * to `imm_subtitle_lines` just to read two timestamps, which meant one random
 * read into the widest table per occurrence — the reason deleting a session cost
 * seconds on a large library. With the timestamp stored alongside the count, the
 * covering index answers those aggregates on its own.
 */
function backfillLexicalOccurrenceSeenMs(db: DatabaseSync): void {
  for (const table of ['imm_word_line_occurrences', 'imm_kanji_line_occurrences']) {
    addColumnIfMissing(db, table, 'seen_ms', 'INTEGER');
    db.exec(`
      UPDATE ${table}
      SET seen_ms = (
        SELECT COALESCE(sl.CREATED_DATE, sl.LAST_UPDATE_DATE)
        FROM imm_subtitle_lines sl
        WHERE sl.line_id = ${table}.line_id
      )
      WHERE seen_ms IS NULL
    `);
  }
  // Superseded by the covering (entity, seen_ms, occurrence_count, line_id) indexes.
  db.exec('DROP INDEX IF EXISTS idx_word_line_occurrences_word');
  db.exec('DROP INDEX IF EXISTS idx_kanji_line_occurrences_kanji');
}

function dropColumnIfExists(db: DatabaseSync, tableName: string, columnName: string): void {
  if (hasColumn(db, tableName, columnName)) {
    db.exec(`ALTER TABLE ${tableName} DROP COLUMN ${columnName}`);
  }
}

const rebuiltEventColumns = `event_id, session_id, ts_ms, event_type, line_index,
  segment_start_ms, segment_end_ms, tokens_delta, cards_delta, payload_json,
  CREATED_DATE, LAST_UPDATE_DATE`;

// Older builds committed each step of the timestamp rebuild separately. A retry
// could even create an empty TEXT table and stamp the current version.
function recoverSessionEvents(db: DatabaseSync): boolean {
  if (
    !db
      .prepare("SELECT 1 FROM sqlite_master WHERE type='table' AND name='imm_session_events_new'")
      .get()
  ) {
    return false;
  }
  const liveType = getColumnType(db, 'imm_session_events', 'ts_ms');
  if (!liveType) {
    db.exec('ALTER TABLE imm_session_events_new RENAME TO imm_session_events');
  } else if (liveType === 'INTEGER') {
    // The original still exists. Rebuild the copy from it in this transaction.
    if (
      db
        .prepare(
          `SELECT event_id, session_id FROM imm_session_events_new
      EXCEPT SELECT event_id, session_id FROM imm_session_events LIMIT 1`,
        )
        .get()
    ) {
      throw new Error('The interrupted event copy contains events missing from the original.');
    }
    db.exec('DROP TABLE imm_session_events_new');
  } else {
    // A replacement table may have reused IDs starting at 1. Keep the original
    // IDs and move only conflicting later events and their own subtitle links.
    if (
      db
        .prepare(
          `SELECT 1 FROM imm_session_events
      JOIN imm_session_events_new USING(event_id, session_id) LIMIT 1`,
        )
        .get()
    ) {
      throw new Error(
        'Cannot safely recover conflicting session events with the same session and event IDs.',
      );
    }
    // Retention may have deleted the highest ID from either table. Check both
    // sequences before remapping and include the moved rows before dropping the copy.
    const highestEventId = `(SELECT MAX(id) FROM (
      SELECT MAX(event_id) AS id FROM imm_session_events
      UNION ALL SELECT MAX(event_id) FROM imm_session_events_new
      UNION ALL SELECT seq FROM sqlite_sequence
        WHERE name IN ('imm_session_events', 'imm_session_events_new')
    ))`;
    db.exec(`
      CREATE TEMP TABLE event_id_moves AS
        SELECT live.session_id, live.event_id,
          ${highestEventId} + ROW_NUMBER() OVER (ORDER BY live.event_id) AS new_id
        FROM imm_session_events live JOIN imm_session_events_new USING(event_id);
      UPDATE imm_subtitle_lines AS line SET event_id = move.new_id
        FROM event_id_moves AS move
        WHERE line.event_id = move.event_id AND line.session_id = move.session_id;
      UPDATE imm_session_events AS live SET event_id = move.new_id
        FROM event_id_moves AS move WHERE live.event_id = move.event_id;
      DROP TABLE temp.event_id_moves;
      INSERT INTO imm_session_events(${rebuiltEventColumns})
        SELECT ${rebuiltEventColumns} FROM imm_session_events_new;
      UPDATE sqlite_sequence SET seq = ${highestEventId} WHERE name = 'imm_session_events';
      DROP TABLE imm_session_events_new;
    `);
  }
  return true;
}

function migrateSessionEventTimestampsToText(db: DatabaseSync): void {
  if (getColumnType(db, 'imm_session_events', 'ts_ms') === 'TEXT') {
    return;
  }

  const lineIndexExpr = hasColumn(db, 'imm_session_events', 'line_index') ? 'line_index' : 'NULL';
  const segmentStartExpr = hasColumn(db, 'imm_session_events', 'segment_start_ms')
    ? 'segment_start_ms'
    : 'NULL';
  const segmentEndExpr = hasColumn(db, 'imm_session_events', 'segment_end_ms')
    ? 'segment_end_ms'
    : 'NULL';
  const tokensDeltaExpr = hasColumn(db, 'imm_session_events', 'tokens_delta')
    ? 'tokens_delta'
    : '0';
  const cardsDeltaExpr = hasColumn(db, 'imm_session_events', 'cards_delta') ? 'cards_delta' : '0';
  const payloadExpr = hasColumn(db, 'imm_session_events', 'payload_json') ? 'payload_json' : 'NULL';
  const createdDateExpr = hasColumn(db, 'imm_session_events', 'CREATED_DATE')
    ? 'CAST(CREATED_DATE AS TEXT)'
    : 'NULL';
  const lastUpdateExpr = hasColumn(db, 'imm_session_events', 'LAST_UPDATE_DATE')
    ? 'CAST(LAST_UPDATE_DATE AS TEXT)'
    : 'NULL';
  const repairedTimestampExpr = `CASE WHEN ts_ms < 0
    THEN COALESCE(${createdDateExpr}, ${lastUpdateExpr}, CAST(ts_ms AS TEXT))
    ELSE CAST(ts_ms AS TEXT) END`;

  db.exec(`
    CREATE TABLE imm_session_events_new(
      event_id INTEGER PRIMARY KEY AUTOINCREMENT,
      session_id INTEGER NOT NULL,
      ts_ms TEXT NOT NULL,
      event_type INTEGER NOT NULL,
      line_index INTEGER,
      segment_start_ms INTEGER,
      segment_end_ms INTEGER,
      tokens_delta INTEGER NOT NULL DEFAULT 0,
      cards_delta INTEGER NOT NULL DEFAULT 0,
      payload_json TEXT,
      CREATED_DATE TEXT,
      LAST_UPDATE_DATE TEXT,
      FOREIGN KEY(session_id) REFERENCES imm_sessions(session_id) ON DELETE CASCADE
    );
  `);
  db.exec(`
    INSERT INTO imm_session_events_new(${rebuiltEventColumns})
    SELECT
      event_id,
      session_id,
      ${repairedTimestampExpr},
      event_type,
      ${lineIndexExpr},
      ${segmentStartExpr},
      ${segmentEndExpr},
      ${tokensDeltaExpr},
      ${cardsDeltaExpr},
      ${payloadExpr},
      ${createdDateExpr},
      ${lastUpdateExpr}
    FROM imm_session_events
  `);
  db.exec(`UPDATE sqlite_sequence SET seq = MAX(seq, COALESCE(
    (SELECT seq FROM sqlite_sequence WHERE name = 'imm_session_events'), 0))
    WHERE name = 'imm_session_events_new'`);
  db.exec('DROP TABLE imm_session_events');
  db.exec('ALTER TABLE imm_session_events_new RENAME TO imm_session_events');
}

export function applyPragmas(db: DatabaseSync, timeoutMs = 2500): void {
  // Install the wait policy before WAL negotiation, which can briefly contend with
  // another connection closing or checkpointing the same database.
  db.exec(`PRAGMA busy_timeout = ${timeoutMs}`);
  db.exec('PRAGMA journal_mode = WAL');
  db.exec('PRAGMA synchronous = NORMAL');
  db.exec('PRAGMA foreign_keys = ON');
  db.exec(`PRAGMA journal_size_limit = ${WAL_JOURNAL_SIZE_LIMIT_BYTES}`);
}

export const normalizeAnimeIdentityKey = normalizeTitleIdentity;

function normalizeSeasonScope(value: number | null | undefined): number | null {
  if (typeof value !== 'number' || !Number.isSafeInteger(value) || value <= 0) {
    return null;
  }
  return value;
}

function titleAlreadyHasSeasonScope(title: string, season: number): boolean {
  const normalized = title.normalize('NFKC').toLowerCase();
  const padded = String(season).padStart(2, '0');
  return (
    new RegExp(`\\bseason\\s*0?${season}\\b`, 'i').test(normalized) ||
    new RegExp(`\\bs0?${season}\\b`, 'i').test(normalized) ||
    new RegExp(`\\bs${padded}\\b`, 'i').test(normalized)
  );
}

function buildSeasonScopedAnimeTitle(title: string, season: number | null): string {
  const trimmed = title.trim();
  if (!trimmed || season === null || titleAlreadyHasSeasonScope(trimmed, season)) {
    return trimmed;
  }
  return `${trimmed} Season ${season}`;
}

function looksLikeEpisodeOnlyTitle(title: string): boolean {
  const normalized = title.normalize('NFKC').toLowerCase().replace(/\s+/g, ' ').trim();
  return /^(episode|ep)\s*\d{1,3}$/.test(normalized) || /^第\s*\d{1,3}\s*話$/.test(normalized);
}

function parserConfidenceToScore(confidence: 'high' | 'medium' | 'low'): number {
  switch (confidence) {
    case 'high':
      return 1;
    case 'medium':
      return 0.6;
    default:
      return 0.2;
  }
}

function parseLegacyAnimeBackfillCandidate(
  sourcePath: string | null,
  canonicalTitle: string,
): {
  basename: string | null;
  title: string;
  season: number | null;
  episode: number | null;
  source: 'fallback';
  confidenceScore: number;
  metadataJson: string;
} | null {
  const fromPath =
    sourcePath && sourcePath.trim().length > 0 ? parseMediaInfo(sourcePath.trim()) : null;
  if (fromPath?.title && !looksLikeEpisodeOnlyTitle(fromPath.title)) {
    return {
      basename: fromPath.filename || null,
      title: fromPath.title,
      season: fromPath.season,
      episode: fromPath.episode,
      source: 'fallback',
      confidenceScore: parserConfidenceToScore(fromPath.confidence),
      metadataJson: JSON.stringify({
        confidence: fromPath.confidence,
        filename: fromPath.filename,
        rawTitle: fromPath.rawTitle,
        migrationSource: 'source_path',
      }),
    };
  }

  const fallbackTitle = canonicalTitle.trim();
  if (!fallbackTitle) return null;
  const fromTitle = parseMediaTitleInfo(fallbackTitle);
  if (!fromTitle.title || looksLikeEpisodeOnlyTitle(fromTitle.title)) {
    return null;
  }

  return {
    basename: null,
    title: fromTitle.title,
    season: fromTitle.season,
    episode: fromTitle.episode,
    source: 'fallback',
    confidenceScore: parserConfidenceToScore(fromTitle.confidence),
    metadataJson: JSON.stringify({
      confidence: fromTitle.confidence,
      filename: fromTitle.filename,
      rawTitle: fromTitle.rawTitle,
      migrationSource: 'canonical_title',
    }),
  };
}

function ensureLifetimeSummaryTables(db: DatabaseSync): void {
  const nowMsValue = toDbTimestamp(nowMs());

  db.exec(`
    CREATE TABLE IF NOT EXISTS imm_lifetime_global(
      global_id INTEGER PRIMARY KEY CHECK(global_id = 1),
      total_sessions INTEGER NOT NULL DEFAULT 0,
      total_active_ms INTEGER NOT NULL DEFAULT 0,
      total_cards INTEGER NOT NULL DEFAULT 0,
      active_days INTEGER NOT NULL DEFAULT 0,
      episodes_started INTEGER NOT NULL DEFAULT 0,
      episodes_completed INTEGER NOT NULL DEFAULT 0,
      anime_completed INTEGER NOT NULL DEFAULT 0,
      last_rebuilt_ms TEXT,
      CREATED_DATE TEXT,
      LAST_UPDATE_DATE TEXT
    )
  `);

  db.exec(`
    INSERT INTO imm_lifetime_global(
      global_id,
      total_sessions,
      total_active_ms,
      total_cards,
      active_days,
      episodes_started,
      episodes_completed,
      anime_completed,
      last_rebuilt_ms,
      CREATED_DATE,
      LAST_UPDATE_DATE
    )
    SELECT
      1,
      0,
      0,
      0,
      0,
      0,
      0,
      0,
      NULL,
      ${nowMsValue},
      ${nowMsValue}
    WHERE NOT EXISTS (SELECT 1 FROM imm_lifetime_global LIMIT 1)
  `);

  db.exec(`
    CREATE TABLE IF NOT EXISTS imm_lifetime_anime(
      anime_id INTEGER PRIMARY KEY,
      total_sessions INTEGER NOT NULL DEFAULT 0,
      total_active_ms INTEGER NOT NULL DEFAULT 0,
      total_cards INTEGER NOT NULL DEFAULT 0,
      total_lines_seen INTEGER NOT NULL DEFAULT 0,
      total_tokens_seen INTEGER NOT NULL DEFAULT 0,
      episodes_started INTEGER NOT NULL DEFAULT 0,
      episodes_completed INTEGER NOT NULL DEFAULT 0,
      first_watched_ms TEXT,
      last_watched_ms TEXT,
      CREATED_DATE TEXT,
      LAST_UPDATE_DATE TEXT,
      FOREIGN KEY(anime_id) REFERENCES imm_anime(anime_id) ON DELETE CASCADE
    )
  `);

  db.exec(`
    CREATE TABLE IF NOT EXISTS imm_lifetime_media(
      video_id INTEGER PRIMARY KEY,
      total_sessions INTEGER NOT NULL DEFAULT 0,
      total_active_ms INTEGER NOT NULL DEFAULT 0,
      total_cards INTEGER NOT NULL DEFAULT 0,
      total_lines_seen INTEGER NOT NULL DEFAULT 0,
      total_tokens_seen INTEGER NOT NULL DEFAULT 0,
      completed INTEGER NOT NULL DEFAULT 0,
      first_watched_ms TEXT,
      last_watched_ms TEXT,
      CREATED_DATE TEXT,
      LAST_UPDATE_DATE TEXT,
      FOREIGN KEY(video_id) REFERENCES imm_videos(video_id) ON DELETE CASCADE
    )
  `);

  db.exec(`
    CREATE TABLE IF NOT EXISTS imm_lifetime_applied_sessions(
      session_id INTEGER PRIMARY KEY,
      applied_at_ms TEXT NOT NULL,
      CREATED_DATE TEXT,
      LAST_UPDATE_DATE TEXT,
      FOREIGN KEY(session_id) REFERENCES imm_sessions(session_id) ON DELETE CASCADE
    )
  `);
  initializeRollupArchive(db);
}

function ensureStatsExcludedWordsTable(db: DatabaseSync): void {
  db.exec(`
    CREATE TABLE IF NOT EXISTS imm_stats_excluded_words(
      headword TEXT NOT NULL,
      word TEXT NOT NULL,
      reading TEXT NOT NULL,
      CREATED_DATE TEXT,
      LAST_UPDATE_DATE TEXT,
      PRIMARY KEY(headword, word, reading)
    )
  `);
}

function ensureAnimeMergeTables(db: DatabaseSync): void {
  db.exec(`
    CREATE TABLE IF NOT EXISTS imm_anime_title_aliases(
      normalized_title_key TEXT PRIMARY KEY,
      anime_id INTEGER NOT NULL,
      CREATED_DATE TEXT,
      LAST_UPDATE_DATE TEXT,
      FOREIGN KEY(anime_id) REFERENCES imm_anime(anime_id) ON DELETE CASCADE
    );
    CREATE INDEX IF NOT EXISTS idx_anime_title_aliases_anime_id
    ON imm_anime_title_aliases(anime_id);

    CREATE TABLE IF NOT EXISTS imm_anime_merge_recommendations(
      recommendation_id INTEGER PRIMARY KEY AUTOINCREMENT,
      first_anime_id INTEGER NOT NULL,
      second_anime_id INTEGER NOT NULL,
      anilist_id INTEGER NOT NULL,
      status TEXT NOT NULL DEFAULT 'pending' CHECK(status IN ('pending', 'dismissed')),
      CREATED_DATE TEXT,
      LAST_UPDATE_DATE TEXT,
      CHECK(first_anime_id < second_anime_id),
      UNIQUE(first_anime_id, second_anime_id, anilist_id),
      FOREIGN KEY(first_anime_id) REFERENCES imm_anime(anime_id) ON DELETE CASCADE,
      FOREIGN KEY(second_anime_id) REFERENCES imm_anime(anime_id) ON DELETE CASCADE
    );
    CREATE INDEX IF NOT EXISTS idx_anime_merge_recommendations_status
    ON imm_anime_merge_recommendations(status, recommendation_id);
  `);
}

function ensureSubtitleLineEventIndex(db: DatabaseSync): void {
  // The event_id FK is ON DELETE SET NULL; without this index every deleted
  // imm_session_events row full-scans imm_subtitle_lines looking for children,
  // which made session deletes take minutes on large databases.
  db.exec(`
    CREATE INDEX IF NOT EXISTS idx_subtitle_lines_event_id
    ON imm_subtitle_lines(event_id) WHERE event_id IS NOT NULL
  `);
}

export function getOrCreateAnimeRecord(db: DatabaseSync, input: AnimeRecordInput): number {
  const mediaKind = input.mediaKind ?? 'anime';
  const anilistId = mediaKind === 'anime' ? input.anilistId : null;
  const seasonScope = normalizeSeasonScope(input.seasonScope);
  const identityTitle = buildSeasonScopedAnimeTitle(input.parsedTitle, seasonScope);
  const canonicalTitle =
    buildSeasonScopedAnimeTitle(input.canonicalTitle || input.parsedTitle, seasonScope) ||
    identityTitle;
  const normalizedTitleKey = normalizeAnimeIdentityKey(identityTitle);
  if (!normalizedTitleKey) {
    throw new Error('parsedTitle is required to create or update an anime record');
  }

  const byAnilistId =
    anilistId !== null
      ? (db
          .prepare("SELECT anime_id FROM imm_anime WHERE anilist_id = ? AND media_kind = 'anime'")
          .get(anilistId) as {
          anime_id: number;
        } | null)
      : null;
  // Title lookups stay inside the kind's namespace: a parsed filename may land
  // on a TMDB-linked live-action row, but never on a YouTube channel.
  const byNormalizedTitle = db
    .prepare(
      `SELECT anime_id FROM imm_anime
      WHERE normalized_title_key = ? AND ${sameTitleNamespaceSql()}`,
    )
    .get(normalizedTitleKey, mediaKind) as { anime_id: number } | null;
  const byTitleAlias = db
    .prepare(
      `SELECT a.anime_id FROM imm_anime_title_aliases AS alias
      JOIN imm_anime AS a ON a.anime_id = alias.anime_id
      WHERE alias.normalized_title_key = ? AND ${sameTitleNamespaceSql('a.media_kind')}`,
    )
    .get(normalizedTitleKey, mediaKind) as { anime_id: number } | null;
  const existing = byAnilistId ?? byNormalizedTitle ?? byTitleAlias;
  if (existing?.anime_id) {
    // An alias remembers an intentionally merged-away spelling. Reusing it
    // must not rename the survivor back to that discarded display title.
    const canonicalTitleUpdate = byAnilistId || byNormalizedTitle ? canonicalTitle : null;
    db.prepare(
      `
        UPDATE imm_anime
        SET
          canonical_title = COALESCE(NULLIF(?, ''), canonical_title),
          anilist_id = CASE
            WHEN ? = 'youtube' THEN NULL
            WHEN tmdb_id IS NOT NULL THEN anilist_id
            ELSE COALESCE(?, anilist_id)
          END,
          title_romaji = COALESCE(?, title_romaji),
          title_english = COALESCE(?, title_english),
          title_native = COALESCE(?, title_native),
          metadata_json = COALESCE(?, metadata_json),
          LAST_UPDATE_DATE = ?
        WHERE anime_id = ?
      `,
    ).run(
      canonicalTitleUpdate,
      mediaKind,
      anilistId,
      input.titleRomaji,
      input.titleEnglish,
      input.titleNative,
      input.metadataJson,
      toDbTimestamp(nowMs()),
      existing.anime_id,
    );
    return existing.anime_id;
  }

  const nowMsValue = toDbTimestamp(nowMs());
  const result = db
    .prepare(
      `
        INSERT INTO imm_anime(
          media_kind,
          normalized_title_key,
          canonical_title,
          anilist_id,
          title_romaji,
          title_english,
          title_native,
          metadata_json,
          CREATED_DATE,
          LAST_UPDATE_DATE
        ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
      `,
    )
    .run(
      input.mediaKind ?? 'anime',
      normalizedTitleKey,
      canonicalTitle,
      anilistId,
      input.titleRomaji,
      input.titleEnglish,
      input.titleNative,
      input.metadataJson,
      nowMsValue,
      nowMsValue,
    );
  return Number(result.lastInsertRowid);
}

export function linkVideoToAnimeRecord(
  db: DatabaseSync,
  videoId: number,
  input: VideoAnimeLinkInput,
): void {
  const previous = db
    .prepare('SELECT anime_id, anime_assignment_locked FROM imm_videos WHERE video_id=?')
    .get(videoId) as { anime_id: number | null; anime_assignment_locked: number } | undefined;
  if (!previous) return;
  writeVideoAnimeLink(db, videoId, input);
  if (previous.anime_assignment_locked || previous.anime_id === input.animeId) return;

  // Metadata can arrive after subtitles or even the entire session. Keep
  // their series assignment and totals in the same transaction as the link.
  db.prepare(
    `UPDATE imm_subtitle_lines SET anime_id=?, LAST_UPDATE_DATE=?
    WHERE video_id=? AND anime_id IS NOT ?`,
  ).run(input.animeId, toDbTimestamp(nowMs()), videoId, input.animeId);
  if (db.prepare('SELECT 1 FROM imm_lifetime_media WHERE video_id=?').get(videoId)) {
    const affected = [previous.anime_id, input.animeId].filter((id) => id !== null);
    recomputeLifetimeAnimeFromMedia(db, affected);
    recomputeLifetimeAnimeCompleted(db);
  }
}

function writeVideoAnimeLink(db: DatabaseSync, videoId: number, input: VideoAnimeLinkInput): void {
  db.prepare(
    `
      UPDATE imm_videos
      SET
        anime_id = CASE
          WHEN anime_assignment_locked = 1 THEN anime_id
          ELSE ?
        END,
        parsed_basename = ?,
        parsed_title = ?,
        parsed_season = ?,
        parsed_episode = ?,
        parser_source = ?,
        parser_confidence = ?,
        parse_metadata_json = ?,
        LAST_UPDATE_DATE = ?
      WHERE video_id = ?
    `,
  ).run(
    input.animeId,
    input.parsedBasename,
    input.parsedTitle,
    input.parsedSeason,
    input.parsedEpisode,
    input.parserSource,
    input.parserConfidence,
    input.parseMetadataJson,
    toDbTimestamp(nowMs()),
    videoId,
  );
}

function getLockedAnimeAssignment(
  db: DatabaseSync,
  videoId: number,
): { animeId: number | null } | null {
  return db
    .prepare(
      `
        SELECT anime_id AS animeId
        FROM imm_videos
        WHERE video_id = ?
          AND anime_assignment_locked = 1
      `,
    )
    .get(videoId) as { animeId: number | null } | null;
}

export function getManualAnimeAssignment(db: DatabaseSync, videoId: number): number | null {
  return getLockedAnimeAssignment(db, videoId)?.animeId ?? null;
}

/**
 * A manual correction in the same folder is a useful grouping hint, but only
 * when every season-compatible correction agrees on the destination and the
 * new file's parsed title has no established identity of its own. Stray
 * per-episode titles (an episode name parsed as the series) have no library
 * entry, so they follow the correction; a clean parse of a show that already
 * owns an entry or alias keeps that identity instead of being captured by a
 * neighbor's correction in a mixed folder (a flat downloads directory).
 */
export function findManualDirectoryAnimeAssignment(
  db: DatabaseSync,
  videoId: number,
  mediaPath: string,
  parsedTitle: string | null,
  parsedSeason: number | null,
): number | null {
  // Mirrors the identity key getOrCreateAnimeRecord would file this video
  // under, so "established" means exactly "would have joined that entry".
  const identityKey = normalizeAnimeIdentityKey(
    buildSeasonScopedAnimeTitle(parsedTitle ?? '', normalizeSeasonScope(parsedSeason)),
  );
  if (!identityKey) {
    return null;
  }
  const directory = path.dirname(path.resolve(mediaPath));
  const rows = db
    .prepare(
      `
        SELECT
          anime_id AS animeId,
          source_path AS sourcePath,
          parsed_season AS parsedSeason
        FROM imm_videos
        WHERE video_id != ?
          AND anime_assignment_locked = 1
          AND anime_id IS NOT NULL
          AND source_path IS NOT NULL
      `,
    )
    .all(videoId) as Array<{
    animeId: number;
    sourcePath: string;
    parsedSeason: number | null;
  }>;

  const candidates = new Set<number>();
  for (const row of rows) {
    if (path.dirname(path.resolve(row.sourcePath)) !== directory) {
      continue;
    }
    if (parsedSeason !== null && row.parsedSeason !== null && parsedSeason !== row.parsedSeason) {
      continue;
    }
    candidates.add(row.animeId);
    if (candidates.size > 1) {
      return null;
    }
  }
  const candidate = candidates.values().next().value ?? null;
  if (candidate === null) {
    return null;
  }
  const established = (db
    .prepare(
      `
        SELECT anime_id AS animeId FROM imm_anime WHERE normalized_title_key = ?
        UNION ALL
        SELECT anime_id AS animeId FROM imm_anime_title_aliases WHERE normalized_title_key = ?
      `,
    )
    .get(identityKey, identityKey) ?? null) as { animeId: number } | null;
  if (established && established.animeId !== candidate) {
    return null;
  }
  return candidate;
}

export function linkYoutubeVideoToAnimeRecord(
  db: DatabaseSync,
  videoId: number,
  metadata: YoutubeVideoMetadata,
): number | null {
  const lockedAssignment = getLockedAnimeAssignment(db, videoId);
  if (lockedAssignment) {
    return lockedAssignment.animeId;
  }

  const identity = buildYoutubeChannelAnimeIdentity(metadata);
  if (!identity) {
    return null;
  }

  const animeId = getOrCreateAnimeRecord(db, {
    mediaKind: 'youtube',
    parsedTitle: identity.parsedTitle,
    canonicalTitle: identity.canonicalTitle,
    anilistId: null,
    titleRomaji: null,
    titleEnglish: null,
    titleNative: null,
    metadataJson: identity.metadataJson,
  });
  linkVideoToAnimeRecord(db, videoId, {
    animeId,
    parsedBasename: null,
    parsedTitle: identity.canonicalTitle,
    parsedSeason: null,
    parsedEpisode: null,
    parserSource: 'youtube',
    parserConfidence: 1,
    parseMetadataJson: identity.metadataJson,
  });
  return animeId;
}

function migrateLegacyAnimeMetadata(db: DatabaseSync): void {
  addColumnIfMissing(db, 'imm_videos', 'anime_id', 'INTEGER REFERENCES imm_anime(anime_id)');
  addColumnIfMissing(db, 'imm_videos', 'parsed_basename', 'TEXT');
  addColumnIfMissing(db, 'imm_videos', 'parsed_title', 'TEXT');
  addColumnIfMissing(db, 'imm_videos', 'parsed_season', 'INTEGER');
  addColumnIfMissing(db, 'imm_videos', 'parsed_episode', 'INTEGER');
  addColumnIfMissing(db, 'imm_videos', 'parser_source', 'TEXT');
  addColumnIfMissing(db, 'imm_videos', 'parser_confidence', 'REAL');
  addColumnIfMissing(db, 'imm_videos', 'parse_metadata_json', 'TEXT');

  const legacyRows = db
    .prepare(
      `
        SELECT video_id, source_path, canonical_title
        FROM imm_videos
        WHERE anime_id IS NULL
      `,
    )
    .all() as Array<{
    video_id: number;
    source_path: string | null;
    canonical_title: string;
  }>;

  for (const row of legacyRows) {
    const parsed = parseLegacyAnimeBackfillCandidate(row.source_path, row.canonical_title);
    if (!parsed) continue;

    const animeId = getOrCreateAnimeRecord(db, {
      parsedTitle: parsed.title,
      canonicalTitle: parsed.title,
      seasonScope: parsed.season,
      anilistId: null,
      titleRomaji: null,
      titleEnglish: null,
      titleNative: null,
      metadataJson: parsed.metadataJson,
    });
    // Legacy migration runs before the lifetime tables exist.
    writeVideoAnimeLink(db, row.video_id, {
      animeId,
      parsedBasename: parsed.basename,
      parsedTitle: parsed.title,
      parsedSeason: parsed.season,
      parsedEpisode: parsed.episode,
      parserSource: parsed.source,
      parserConfidence: parsed.confidenceScore,
      parseMetadataJson: parsed.metadataJson,
    });
  }
}

// SQLite cannot drop a table-level UNIQUE constraint or a column CHECK.
// Rebuild with IDs intact and foreign keys disabled so dependent history and
// manual assignments survive. Two shapes need it: the original
// `normalized_title_key UNIQUE`, and the v0.19.6 `media_kind` column whose
// CHECK only allowed 'anime' and 'youtube'.
const LEGACY_TITLE_UNIQUE_RE = /normalized_title_key TEXT NOT NULL UNIQUE/i;
const LEGACY_MEDIA_KIND_CHECK_RE = /\s*CHECK\s*\(\s*media_kind IN \('anime',\s*'youtube'\)\s*\)/i;

function migrateAnimeTableConstraints(db: DatabaseSync): void {
  const schema = db.prepare("SELECT sql FROM sqlite_master WHERE name = 'imm_anime'").get() as {
    sql: string;
  };
  if (LEGACY_TITLE_UNIQUE_RE.test(schema.sql) || LEGACY_MEDIA_KIND_CHECK_RE.test(schema.sql)) {
    const sequence = db
      .prepare("SELECT seq FROM sqlite_sequence WHERE name = 'imm_anime'")
      .get() as { seq: number } | null;
    db.exec(
      schema.sql
        .replace(
          /CREATE TABLE (?:IF NOT EXISTS )?["`]?imm_anime["`]?/i,
          'CREATE TABLE imm_anime_new',
        )
        .replace(LEGACY_TITLE_UNIQUE_RE, 'normalized_title_key TEXT NOT NULL')
        .replace(LEGACY_MEDIA_KIND_CHECK_RE, ''),
    );
    db.exec(`INSERT INTO imm_anime_new SELECT * FROM imm_anime;
        DROP TABLE imm_anime;
        ALTER TABLE imm_anime_new RENAME TO imm_anime;`);
    if (sequence) {
      db.prepare("UPDATE sqlite_sequence SET seq = MAX(seq, ?) WHERE name = 'imm_anime'").run(
        sequence.seq,
      );
    }
  }
  // v0.19.6 scoped titles per kind; anime and live-action now share one
  // namespace (an entry moves between them when relinked), YouTube is separate.
  db.exec(`DROP INDEX IF EXISTS idx_anime_kind_title;
    CREATE UNIQUE INDEX IF NOT EXISTS idx_anime_namespace_title
    ON imm_anime((media_kind = 'youtube'), normalized_title_key)`);
}

// `is_name` is part of a word's identity: 唯 is a name in one show and an ordinary
// word in another, and each keeps its own counts through deletes, retention and sync.
const WORDS_TABLE_COLUMNS_SQL = `
      id INTEGER PRIMARY KEY AUTOINCREMENT,
      headword TEXT,
      word TEXT,
      reading TEXT,
      part_of_speech TEXT,
      pos1 TEXT,
      pos2 TEXT,
      pos3 TEXT,
      first_seen REAL,
      last_seen REAL,
      frequency INTEGER,
      frequency_rank INTEGER,
      headword_reading TEXT NOT NULL DEFAULT '',
      is_name INTEGER NOT NULL DEFAULT 0 CHECK(is_name IN (0, 1)),
      vocabulary_visible INTEGER NOT NULL DEFAULT 1 CHECK(vocabulary_visible IN (0, 1)),
      UNIQUE(headword, word, reading, is_name)
`;

// Rebuilt because SQLite cannot alter a UNIQUE constraint. Dropping the table also
// drops its rollup triggers, which ensureLexicalDailyRollupTables then recreates.
function migrateWordIdentity(db: DatabaseSync): void {
  const columns = `id, headword, word, reading, part_of_speech, pos1, pos2, pos3,
    first_seen, last_seen, frequency, frequency_rank, vocabulary_visible`;
  const sequence = db.prepare("SELECT seq FROM sqlite_sequence WHERE name = 'imm_words'").get() as {
    seq: number;
  } | null;
  db.exec(`CREATE TABLE imm_words_new(${WORDS_TABLE_COLUMNS_SQL});
    INSERT INTO imm_words_new(${columns}, is_name)
      SELECT ${columns}, COALESCE(pos2, '') LIKE '%固有名詞%' FROM imm_words;
    DROP TABLE imm_words;
    ALTER TABLE imm_words_new RENAME TO imm_words;`);
  if (sequence) {
    db.prepare("UPDATE sqlite_sequence SET seq = MAX(seq, ?) WHERE name = 'imm_words'").run(
      sequence.seq,
    );
  }

  // Old rows take their dictionary-form reading from a sighting of the dictionary form
  // itself. Left blank when that is missing, partial (よ for この世) or ambiguous.
  const readings = new Map<string, string | null>();
  const dictionaryForms = db
    .prepare("SELECT headword, reading FROM imm_words WHERE word = headword AND reading <> ''")
    .all() as Array<{ headword: string; reading: string }>;
  for (const { headword, reading } of dictionaryForms) {
    if (!isCompleteReadingForSurface(headword, reading)) continue;
    readings.set(headword, readings.has(headword) ? null : reading);
  }
  const setReading = db.prepare('UPDATE imm_words SET headword_reading = ? WHERE headword = ?');
  for (const [headword, reading] of readings) {
    if (reading !== null) setReading.run(reading, headword);
  }
}

// Older builds can create channel rows with the default anime kind even after
// the schema upgrade. Repair classification on every startup without moving videos.
function classifyYoutubeChannels(db: DatabaseSync): void {
  db.exec(`
    UPDATE imm_anime
    SET media_kind = 'youtube', anilist_id = NULL
    WHERE media_kind = 'anime'
      AND NOT EXISTS (SELECT 1 FROM imm_anime AS channel
        WHERE channel.media_kind = 'youtube'
          AND channel.normalized_title_key = imm_anime.normalized_title_key)
      AND (
        normalized_title_key LIKE 'youtube channel %'
        OR CASE WHEN json_valid(metadata_json)
           THEN json_extract(metadata_json, '$.source') = 'youtube-channel'
           ELSE 0 END
      )
  `);
}

export function ensureSchema(db: DatabaseSync, legacyHomePath?: string): void {
  // SQLite ignores foreign_keys changes inside a transaction. Disable cascades
  // before taking the writer lock, then read the version only under that lock.
  const { foreign_keys } = db.prepare('PRAGMA foreign_keys').get() as { foreign_keys: number };
  db.exec('PRAGMA foreign_keys = OFF');
  try {
    withLegacyHome(db, legacyHomePath, (source) => {
      db.exec('BEGIN IMMEDIATE');
      try {
        const imported = applySchema(db, source);
        db.exec('COMMIT');
        return imported;
      } catch (error) {
        try {
          db.exec('ROLLBACK');
        } catch {
          // SQLite may already have rolled back the transaction.
        }
        throw error;
      }
    });
  } finally {
    db.exec(`PRAGMA foreign_keys = ${foreign_keys}`);
  }
}

function applySchema(db: DatabaseSync, source: DatabaseSync | null): boolean {
  db.exec(`
    CREATE TABLE IF NOT EXISTS imm_schema_version (
      schema_version INTEGER PRIMARY KEY,
      applied_at_ms TEXT NOT NULL
    );
  `);
  const currentVersion = db
    .prepare('SELECT schema_version FROM imm_schema_version ORDER BY schema_version DESC LIMIT 1')
    .get() as { schema_version: number } | undefined;
  if (currentVersion && currentVersion.schema_version > SCHEMA_VERSION) {
    throw new Error(
      `Database schema ${currentVersion.schema_version} requires a newer version of SubMiner.`,
    );
  }
  const recoveredEvents = recoverSessionEvents(db);
  db.exec(`
    CREATE TABLE IF NOT EXISTS imm_rollup_state(
      state_key TEXT PRIMARY KEY,
      state_value TEXT NOT NULL
    );
  `);
  db.exec(`
    INSERT INTO imm_rollup_state(state_key, state_value)
    VALUES ('last_rollup_sample_ms', 0)
    ON CONFLICT(state_key) DO NOTHING
  `);
  if (!recoveredEvents && currentVersion?.schema_version === SCHEMA_VERSION) {
    classifyYoutubeChannels(db);
    ensureLexicalDailyRollupTables(db);
    ensureLifetimeSummaryTables(db);
    ensureStatsExcludedWordsTable(db);
    ensureAnimeMergeTables(db);
    ensureAnimeGroupingSchema(db);
    ensureSubtitleLineEventIndex(db);
    // Restored sync snapshots omit the local catalog. Home can also be imported
    // after a different process has already upgraded the tracker.
    return migrateLibrary(db, source, false);
  }

  db.exec(`
    CREATE TABLE IF NOT EXISTS imm_anime(
      anime_id INTEGER PRIMARY KEY AUTOINCREMENT,
      normalized_title_key TEXT NOT NULL,
      canonical_title TEXT NOT NULL,
      anilist_id INTEGER UNIQUE,
      title_romaji TEXT,
      title_english TEXT,
      title_native TEXT,
      episodes_total INTEGER,
      description TEXT,
      media_kind TEXT NOT NULL DEFAULT 'anime',
      tmdb_id INTEGER,
      tmdb_type TEXT,
      metadata_json TEXT,
      CREATED_DATE TEXT,
      LAST_UPDATE_DATE TEXT
    );
  `);
  // Schema 26: media_kind separates anime, live-action (TMDB link) and YouTube
  // channel entries. Kinds are validated in code, not by a CHECK constraint,
  // so adding one later does not need a table rebuild.
  addColumnIfMissing(db, 'imm_anime', 'media_kind', "TEXT NOT NULL DEFAULT 'anime'");
  addColumnIfMissing(db, 'imm_anime', 'tmdb_id', 'INTEGER');
  addColumnIfMissing(db, 'imm_anime', 'tmdb_type', 'TEXT');
  db.exec(`
    CREATE TABLE IF NOT EXISTS imm_videos(
      video_id INTEGER PRIMARY KEY AUTOINCREMENT,
      video_key TEXT NOT NULL UNIQUE,
      anime_id INTEGER,
      canonical_title TEXT NOT NULL,
      source_type INTEGER NOT NULL,
      source_path TEXT,
      source_url TEXT,
      parsed_basename TEXT,
      parsed_title TEXT,
      parsed_season INTEGER,
      parsed_episode INTEGER,
      parser_source TEXT,
      parser_confidence REAL,
      parse_metadata_json TEXT,
      anime_assignment_locked INTEGER NOT NULL DEFAULT 0 CHECK(anime_assignment_locked IN (0, 1)),
      watched INTEGER NOT NULL DEFAULT 0,
      watched_updated_at_ms INTEGER,
      legacy_first_watched_ms INTEGER,
      duration_ms INTEGER NOT NULL CHECK(duration_ms>=0),
      file_size_bytes INTEGER CHECK(file_size_bytes>=0),
      codec_id INTEGER, container_id INTEGER,
      width_px INTEGER, height_px INTEGER, fps_x100 INTEGER,
      bitrate_kbps INTEGER, audio_codec_id INTEGER,
      hash_sha256 TEXT, screenshot_path TEXT,
      metadata_json TEXT,
      CREATED_DATE TEXT,
      LAST_UPDATE_DATE TEXT,
      FOREIGN KEY(anime_id) REFERENCES imm_anime(anime_id) ON DELETE SET NULL
    );
  `);
  addColumnIfMissing(
    db,
    'imm_videos',
    'anime_assignment_locked',
    'INTEGER NOT NULL DEFAULT 0 CHECK(anime_assignment_locked IN (0, 1))',
  );
  addColumnIfMissing(db, 'imm_videos', 'watched_updated_at_ms', 'INTEGER');
  addColumnIfMissing(db, 'imm_videos', 'legacy_first_watched_ms', 'INTEGER');
  ensureAnimeMergeTables(db);
  // Schema 27: franchise grouping (AniList relation cache + per-entry override).
  ensureAnimeGroupingSchema(db);
  db.exec(`
    CREATE TABLE IF NOT EXISTS imm_sessions(
      session_id INTEGER PRIMARY KEY AUTOINCREMENT,
      session_uuid TEXT NOT NULL UNIQUE,
      video_id INTEGER NOT NULL,
      started_at_ms TEXT NOT NULL, ended_at_ms TEXT,
      status INTEGER NOT NULL,
      locale_id INTEGER, target_lang_id INTEGER,
      difficulty_tier INTEGER, subtitle_mode INTEGER,
      ended_media_ms INTEGER,
      total_watched_ms INTEGER NOT NULL DEFAULT 0,
      active_watched_ms INTEGER NOT NULL DEFAULT 0,
      lines_seen INTEGER NOT NULL DEFAULT 0,
      tokens_seen INTEGER NOT NULL DEFAULT 0,
      cards_mined INTEGER NOT NULL DEFAULT 0,
      lookup_count INTEGER NOT NULL DEFAULT 0,
      lookup_hits INTEGER NOT NULL DEFAULT 0,
      yomitan_lookup_count INTEGER NOT NULL DEFAULT 0,
      pause_count INTEGER NOT NULL DEFAULT 0,
      pause_ms INTEGER NOT NULL DEFAULT 0,
      seek_forward_count INTEGER NOT NULL DEFAULT 0,
      seek_backward_count INTEGER NOT NULL DEFAULT 0,
      media_buffer_events INTEGER NOT NULL DEFAULT 0,
      CREATED_DATE TEXT,
      LAST_UPDATE_DATE TEXT,
      FOREIGN KEY(video_id) REFERENCES imm_videos(video_id)
    );
  `);
  db.exec(`
    CREATE TABLE IF NOT EXISTS imm_session_telemetry(
      telemetry_id INTEGER PRIMARY KEY AUTOINCREMENT,
      session_id INTEGER NOT NULL,
      sample_ms TEXT NOT NULL,
      total_watched_ms INTEGER NOT NULL DEFAULT 0,
      active_watched_ms INTEGER NOT NULL DEFAULT 0,
      lines_seen INTEGER NOT NULL DEFAULT 0,
      tokens_seen INTEGER NOT NULL DEFAULT 0,
      cards_mined INTEGER NOT NULL DEFAULT 0,
      lookup_count INTEGER NOT NULL DEFAULT 0,
      lookup_hits INTEGER NOT NULL DEFAULT 0,
      yomitan_lookup_count INTEGER NOT NULL DEFAULT 0,
      pause_count INTEGER NOT NULL DEFAULT 0,
      pause_ms INTEGER NOT NULL DEFAULT 0,
      seek_forward_count INTEGER NOT NULL DEFAULT 0,
      seek_backward_count INTEGER NOT NULL DEFAULT 0,
      media_buffer_events INTEGER NOT NULL DEFAULT 0,
      CREATED_DATE TEXT,
      LAST_UPDATE_DATE TEXT,
      FOREIGN KEY(session_id) REFERENCES imm_sessions(session_id) ON DELETE CASCADE
    );
  `);
  db.exec(`
    CREATE TABLE IF NOT EXISTS imm_session_events(
      event_id INTEGER PRIMARY KEY AUTOINCREMENT,
      session_id INTEGER NOT NULL,
      ts_ms TEXT NOT NULL,
      event_type INTEGER NOT NULL,
      line_index INTEGER,
      segment_start_ms INTEGER,
      segment_end_ms INTEGER,
      tokens_delta INTEGER NOT NULL DEFAULT 0,
      cards_delta INTEGER NOT NULL DEFAULT 0,
      payload_json TEXT,
      CREATED_DATE TEXT,
      LAST_UPDATE_DATE TEXT,
      FOREIGN KEY(session_id) REFERENCES imm_sessions(session_id) ON DELETE CASCADE
    );
  `);
  db.exec(`
    CREATE TABLE IF NOT EXISTS imm_daily_rollups(
      rollup_day INTEGER NOT NULL,
      video_id INTEGER,
      total_sessions INTEGER NOT NULL DEFAULT 0,
      total_active_min REAL NOT NULL DEFAULT 0,
      total_lines_seen INTEGER NOT NULL DEFAULT 0,
      total_tokens_seen INTEGER NOT NULL DEFAULT 0,
      total_cards INTEGER NOT NULL DEFAULT 0,
      cards_per_hour REAL,
      tokens_per_min REAL,
      lookup_hit_rate REAL,
      CREATED_DATE TEXT,
      LAST_UPDATE_DATE TEXT,
      PRIMARY KEY (rollup_day, video_id)
    );
  `);
  db.exec(`
    CREATE TABLE IF NOT EXISTS imm_monthly_rollups(
      rollup_month INTEGER NOT NULL,
      video_id INTEGER,
      total_sessions INTEGER NOT NULL DEFAULT 0,
      total_active_min REAL NOT NULL DEFAULT 0,
      total_lines_seen INTEGER NOT NULL DEFAULT 0,
      total_tokens_seen INTEGER NOT NULL DEFAULT 0,
      total_cards INTEGER NOT NULL DEFAULT 0,
      CREATED_DATE TEXT,
      LAST_UPDATE_DATE TEXT,
      PRIMARY KEY (rollup_month, video_id)
    );
  `);
  db.exec(`
    CREATE TABLE IF NOT EXISTS imm_words(${WORDS_TABLE_COLUMNS_SQL});
  `);
  db.exec(`
    CREATE TABLE IF NOT EXISTS imm_kanji(
      id INTEGER PRIMARY KEY AUTOINCREMENT,
      kanji TEXT,
      first_seen REAL,
      last_seen REAL,
      frequency INTEGER,
      UNIQUE(kanji)
    );
  `);
  db.exec(`
    CREATE TABLE IF NOT EXISTS imm_subtitle_lines(
      line_id INTEGER PRIMARY KEY AUTOINCREMENT,
      session_id INTEGER NOT NULL,
      event_id INTEGER,
      video_id INTEGER NOT NULL,
      anime_id INTEGER,
      line_index INTEGER NOT NULL,
      segment_start_ms INTEGER,
      segment_end_ms INTEGER,
      text TEXT NOT NULL,
      secondary_text TEXT,
      CREATED_DATE INTEGER,
      LAST_UPDATE_DATE INTEGER,
      FOREIGN KEY(session_id) REFERENCES imm_sessions(session_id) ON DELETE CASCADE,
      FOREIGN KEY(event_id) REFERENCES imm_session_events(event_id) ON DELETE SET NULL,
      FOREIGN KEY(video_id) REFERENCES imm_videos(video_id) ON DELETE CASCADE,
      FOREIGN KEY(anime_id) REFERENCES imm_anime(anime_id) ON DELETE SET NULL
    );
  `);
  db.exec(`
    CREATE TABLE IF NOT EXISTS imm_word_line_occurrences(
      line_id INTEGER NOT NULL,
      word_id INTEGER NOT NULL,
      occurrence_count INTEGER NOT NULL,
      seen_ms INTEGER,
      PRIMARY KEY(line_id, word_id),
      FOREIGN KEY(line_id) REFERENCES imm_subtitle_lines(line_id) ON DELETE CASCADE,
      FOREIGN KEY(word_id) REFERENCES imm_words(id) ON DELETE CASCADE
    );
  `);
  db.exec(`
    CREATE TABLE IF NOT EXISTS imm_kanji_line_occurrences(
      line_id INTEGER NOT NULL,
      kanji_id INTEGER NOT NULL,
      occurrence_count INTEGER NOT NULL,
      seen_ms INTEGER,
      PRIMARY KEY(line_id, kanji_id),
      FOREIGN KEY(line_id) REFERENCES imm_subtitle_lines(line_id) ON DELETE CASCADE,
      FOREIGN KEY(kanji_id) REFERENCES imm_kanji(id) ON DELETE CASCADE
    );
  `);
  db.exec(`
    CREATE TABLE IF NOT EXISTS imm_media_art(
      video_id INTEGER PRIMARY KEY,
      anilist_id INTEGER,
      cover_url TEXT,
      cover_blob BLOB,
      cover_blob_hash TEXT,
      title_romaji TEXT,
      title_english TEXT,
      episodes_total INTEGER,
      fetched_at_ms TEXT NOT NULL,
      CREATED_DATE TEXT,
      LAST_UPDATE_DATE TEXT,
      FOREIGN KEY(video_id) REFERENCES imm_videos(video_id) ON DELETE CASCADE
    );
  `);
  db.exec(`
    CREATE TABLE IF NOT EXISTS imm_youtube_videos(
      video_id INTEGER PRIMARY KEY,
      youtube_video_id TEXT NOT NULL,
      video_url TEXT NOT NULL,
      video_title TEXT,
      video_thumbnail_url TEXT,
      channel_id TEXT,
      channel_name TEXT,
      channel_url TEXT,
      channel_thumbnail_url TEXT,
      uploader_id TEXT,
      uploader_url TEXT,
      description TEXT,
      metadata_json TEXT,
      fetched_at_ms TEXT NOT NULL,
      CREATED_DATE TEXT,
      LAST_UPDATE_DATE TEXT,
      FOREIGN KEY(video_id) REFERENCES imm_videos(video_id) ON DELETE CASCADE
    );
  `);

  db.exec(`
    CREATE TABLE IF NOT EXISTS imm_cover_art_blobs(
      blob_hash TEXT PRIMARY KEY,
      cover_blob BLOB NOT NULL,
      CREATED_DATE TEXT,
      LAST_UPDATE_DATE TEXT
    );
  `);

  if (currentVersion?.schema_version === 1) {
    addColumnIfMissing(db, 'imm_videos', 'CREATED_DATE', 'TEXT');
    addColumnIfMissing(db, 'imm_videos', 'LAST_UPDATE_DATE', 'TEXT');
    addColumnIfMissing(db, 'imm_sessions', 'CREATED_DATE', 'TEXT');
    addColumnIfMissing(db, 'imm_sessions', 'LAST_UPDATE_DATE', 'TEXT');
    addColumnIfMissing(db, 'imm_session_telemetry', 'CREATED_DATE', 'TEXT');
    addColumnIfMissing(db, 'imm_session_telemetry', 'LAST_UPDATE_DATE', 'TEXT');
    addColumnIfMissing(db, 'imm_session_events', 'CREATED_DATE', 'TEXT');
    addColumnIfMissing(db, 'imm_session_events', 'LAST_UPDATE_DATE', 'TEXT');
    addColumnIfMissing(db, 'imm_daily_rollups', 'CREATED_DATE', 'TEXT');
    addColumnIfMissing(db, 'imm_daily_rollups', 'LAST_UPDATE_DATE', 'TEXT');
    addColumnIfMissing(db, 'imm_monthly_rollups', 'CREATED_DATE', 'TEXT');
    addColumnIfMissing(db, 'imm_monthly_rollups', 'LAST_UPDATE_DATE', 'TEXT');

    const migratedAtMs = toDbTimestamp(nowMs());
    if (hasColumn(db, 'imm_videos', 'created_at_ms'))
      db.prepare(
        `
        UPDATE imm_videos
        SET
          CREATED_DATE = COALESCE(CREATED_DATE, created_at_ms),
          LAST_UPDATE_DATE = COALESCE(LAST_UPDATE_DATE, created_at_ms)
      `,
      ).run();
    if (hasColumn(db, 'imm_sessions', 'created_at_ms'))
      db.prepare(
        `
        UPDATE imm_sessions
        SET
          CREATED_DATE = COALESCE(CREATED_DATE, started_at_ms),
          LAST_UPDATE_DATE = COALESCE(LAST_UPDATE_DATE, created_at_ms)
      `,
      ).run();
    db.prepare(
      `
        UPDATE imm_session_telemetry
        SET
          CREATED_DATE = COALESCE(CREATED_DATE, sample_ms),
          LAST_UPDATE_DATE = COALESCE(LAST_UPDATE_DATE, sample_ms)
      `,
    ).run();
    db.prepare(
      `
        UPDATE imm_session_events
        SET
          CREATED_DATE = COALESCE(CREATED_DATE, ts_ms),
          LAST_UPDATE_DATE = COALESCE(LAST_UPDATE_DATE, ts_ms)
      `,
    ).run();
    db.prepare(
      `
        UPDATE imm_daily_rollups
        SET
          CREATED_DATE = COALESCE(CREATED_DATE, ?),
          LAST_UPDATE_DATE = COALESCE(LAST_UPDATE_DATE, ?)
      `,
    ).run(migratedAtMs, migratedAtMs);
    db.prepare(
      `
        UPDATE imm_monthly_rollups
        SET
          CREATED_DATE = COALESCE(CREATED_DATE, ?),
          LAST_UPDATE_DATE = COALESCE(LAST_UPDATE_DATE, ?)
      `,
    ).run(migratedAtMs, migratedAtMs);
  }

  if (currentVersion?.schema_version === 1 || currentVersion?.schema_version === 2) {
    dropColumnIfExists(db, 'imm_videos', 'created_at_ms');
    dropColumnIfExists(db, 'imm_videos', 'updated_at_ms');
    dropColumnIfExists(db, 'imm_sessions', 'created_at_ms');
    dropColumnIfExists(db, 'imm_sessions', 'updated_at_ms');
  }

  if (currentVersion?.schema_version && currentVersion.schema_version < 5) {
    migrateLegacyAnimeMetadata(db);
  }

  if (currentVersion?.schema_version && currentVersion.schema_version < 6) {
    addColumnIfMissing(db, 'imm_words', 'part_of_speech', 'TEXT');
    addColumnIfMissing(db, 'imm_words', 'pos1', 'TEXT');
    addColumnIfMissing(db, 'imm_words', 'pos2', 'TEXT');
    addColumnIfMissing(db, 'imm_words', 'pos3', 'TEXT');
  }

  if (currentVersion?.schema_version && currentVersion.schema_version < 7) {
    db.exec(`
      CREATE TABLE IF NOT EXISTS imm_subtitle_lines(
        line_id INTEGER PRIMARY KEY AUTOINCREMENT,
        session_id INTEGER NOT NULL,
        event_id INTEGER,
        video_id INTEGER NOT NULL,
        anime_id INTEGER,
        line_index INTEGER NOT NULL,
        segment_start_ms INTEGER,
        segment_end_ms INTEGER,
        text TEXT NOT NULL,
        secondary_text TEXT,
        CREATED_DATE INTEGER,
        LAST_UPDATE_DATE INTEGER,
        FOREIGN KEY(session_id) REFERENCES imm_sessions(session_id) ON DELETE CASCADE,
        FOREIGN KEY(event_id) REFERENCES imm_session_events(event_id) ON DELETE SET NULL,
        FOREIGN KEY(video_id) REFERENCES imm_videos(video_id) ON DELETE CASCADE,
        FOREIGN KEY(anime_id) REFERENCES imm_anime(anime_id) ON DELETE SET NULL
      )
    `);
    db.exec(`
      CREATE TABLE IF NOT EXISTS imm_word_line_occurrences(
        line_id INTEGER NOT NULL,
        word_id INTEGER NOT NULL,
        occurrence_count INTEGER NOT NULL,
        seen_ms INTEGER,
        PRIMARY KEY(line_id, word_id),
        FOREIGN KEY(line_id) REFERENCES imm_subtitle_lines(line_id) ON DELETE CASCADE,
        FOREIGN KEY(word_id) REFERENCES imm_words(id) ON DELETE CASCADE
      )
    `);
    db.exec(`
      CREATE TABLE IF NOT EXISTS imm_kanji_line_occurrences(
        line_id INTEGER NOT NULL,
        kanji_id INTEGER NOT NULL,
        occurrence_count INTEGER NOT NULL,
        seen_ms INTEGER,
        PRIMARY KEY(line_id, kanji_id),
        FOREIGN KEY(line_id) REFERENCES imm_subtitle_lines(line_id) ON DELETE CASCADE,
        FOREIGN KEY(kanji_id) REFERENCES imm_kanji(id) ON DELETE CASCADE
      )
    `);
  }

  if (currentVersion?.schema_version && currentVersion.schema_version < 9) {
    addColumnIfMissing(db, 'imm_anime', 'description', 'TEXT');
    addColumnIfMissing(db, 'imm_words', 'frequency_rank', 'INTEGER');
  }

  if (currentVersion?.schema_version && currentVersion.schema_version < 10) {
    addColumnIfMissing(db, 'imm_subtitle_lines', 'secondary_text', 'TEXT');
  }

  if (currentVersion?.schema_version && currentVersion.schema_version < 11) {
    addColumnIfMissing(db, 'imm_sessions', 'total_watched_ms', 'INTEGER NOT NULL DEFAULT 0');
    addColumnIfMissing(db, 'imm_sessions', 'active_watched_ms', 'INTEGER NOT NULL DEFAULT 0');
    addColumnIfMissing(db, 'imm_sessions', 'lines_seen', 'INTEGER NOT NULL DEFAULT 0');
    addColumnIfMissing(db, 'imm_sessions', 'tokens_seen', 'INTEGER NOT NULL DEFAULT 0');
    addColumnIfMissing(db, 'imm_sessions', 'cards_mined', 'INTEGER NOT NULL DEFAULT 0');
    addColumnIfMissing(db, 'imm_sessions', 'lookup_count', 'INTEGER NOT NULL DEFAULT 0');
    addColumnIfMissing(db, 'imm_sessions', 'lookup_hits', 'INTEGER NOT NULL DEFAULT 0');
    addColumnIfMissing(db, 'imm_sessions', 'pause_count', 'INTEGER NOT NULL DEFAULT 0');
    addColumnIfMissing(db, 'imm_sessions', 'pause_ms', 'INTEGER NOT NULL DEFAULT 0');
    addColumnIfMissing(db, 'imm_sessions', 'seek_forward_count', 'INTEGER NOT NULL DEFAULT 0');
    addColumnIfMissing(db, 'imm_sessions', 'seek_backward_count', 'INTEGER NOT NULL DEFAULT 0');
    addColumnIfMissing(db, 'imm_sessions', 'media_buffer_events', 'INTEGER NOT NULL DEFAULT 0');

    db.exec(`
      UPDATE imm_sessions
      SET
        total_watched_ms = COALESCE((
          SELECT t.total_watched_ms
          FROM imm_session_telemetry t
          WHERE t.session_id = imm_sessions.session_id
          ORDER BY t.sample_ms DESC, t.telemetry_id DESC
          LIMIT 1
        ), total_watched_ms),
        active_watched_ms = COALESCE((
          SELECT t.active_watched_ms
          FROM imm_session_telemetry t
          WHERE t.session_id = imm_sessions.session_id
          ORDER BY t.sample_ms DESC, t.telemetry_id DESC
          LIMIT 1
        ), active_watched_ms),
        lines_seen = COALESCE((
          SELECT t.lines_seen
          FROM imm_session_telemetry t
          WHERE t.session_id = imm_sessions.session_id
          ORDER BY t.sample_ms DESC, t.telemetry_id DESC
          LIMIT 1
        ), lines_seen),
        tokens_seen = COALESCE((
          SELECT t.tokens_seen
          FROM imm_session_telemetry t
          WHERE t.session_id = imm_sessions.session_id
          ORDER BY t.sample_ms DESC, t.telemetry_id DESC
          LIMIT 1
        ), tokens_seen),
        cards_mined = COALESCE((
          SELECT t.cards_mined
          FROM imm_session_telemetry t
          WHERE t.session_id = imm_sessions.session_id
          ORDER BY t.sample_ms DESC, t.telemetry_id DESC
          LIMIT 1
        ), cards_mined),
        lookup_count = COALESCE((
          SELECT t.lookup_count
          FROM imm_session_telemetry t
          WHERE t.session_id = imm_sessions.session_id
          ORDER BY t.sample_ms DESC, t.telemetry_id DESC
          LIMIT 1
        ), lookup_count),
        lookup_hits = COALESCE((
          SELECT t.lookup_hits
          FROM imm_session_telemetry t
          WHERE t.session_id = imm_sessions.session_id
          ORDER BY t.sample_ms DESC, t.telemetry_id DESC
          LIMIT 1
        ), lookup_hits),
        pause_count = COALESCE((
          SELECT t.pause_count
          FROM imm_session_telemetry t
          WHERE t.session_id = imm_sessions.session_id
          ORDER BY t.sample_ms DESC, t.telemetry_id DESC
          LIMIT 1
        ), pause_count),
        pause_ms = COALESCE((
          SELECT t.pause_ms
          FROM imm_session_telemetry t
          WHERE t.session_id = imm_sessions.session_id
          ORDER BY t.sample_ms DESC, t.telemetry_id DESC
          LIMIT 1
        ), pause_ms),
        seek_forward_count = COALESCE((
          SELECT t.seek_forward_count
          FROM imm_session_telemetry t
          WHERE t.session_id = imm_sessions.session_id
          ORDER BY t.sample_ms DESC, t.telemetry_id DESC
          LIMIT 1
        ), seek_forward_count),
        seek_backward_count = COALESCE((
          SELECT t.seek_backward_count
          FROM imm_session_telemetry t
          WHERE t.session_id = imm_sessions.session_id
          ORDER BY t.sample_ms DESC, t.telemetry_id DESC
          LIMIT 1
        ), seek_backward_count),
        media_buffer_events = COALESCE((
          SELECT t.media_buffer_events
          FROM imm_session_telemetry t
          WHERE t.session_id = imm_sessions.session_id
          ORDER BY t.sample_ms DESC, t.telemetry_id DESC
          LIMIT 1
        ), media_buffer_events)
      WHERE ended_at_ms IS NOT NULL
    `);
  }

  if (currentVersion?.schema_version && currentVersion.schema_version < 13) {
    addColumnIfMissing(db, 'imm_media_art', 'cover_blob_hash', 'TEXT');
    deduplicateExistingCoverArtRows(db);
  }

  if (currentVersion?.schema_version && currentVersion.schema_version < 14) {
    addColumnIfMissing(db, 'imm_sessions', 'yomitan_lookup_count', 'INTEGER NOT NULL DEFAULT 0');
    addColumnIfMissing(
      db,
      'imm_session_telemetry',
      'yomitan_lookup_count',
      'INTEGER NOT NULL DEFAULT 0',
    );

    db.exec(`
      UPDATE imm_sessions
      SET
        yomitan_lookup_count = COALESCE((
          SELECT t.yomitan_lookup_count
          FROM imm_session_telemetry t
          WHERE t.session_id = imm_sessions.session_id
          ORDER BY t.sample_ms DESC, t.telemetry_id DESC
          LIMIT 1
        ), yomitan_lookup_count)
      WHERE ended_at_ms IS NOT NULL
    `);
  }

  if (currentVersion?.schema_version && currentVersion.schema_version < 15) {
    addColumnIfMissing(db, 'imm_sessions', 'ended_media_ms', 'INTEGER');
  }

  if (currentVersion?.schema_version && currentVersion.schema_version < 23) {
    addColumnIfMissing(
      db,
      'imm_words',
      'vocabulary_visible',
      'INTEGER NOT NULL DEFAULT 1 CHECK(vocabulary_visible IN (0, 1))',
    );
  }

  if (!hasColumn(db, 'imm_words', 'is_name')) migrateWordIdentity(db);

  migrateAnimeTableConstraints(db);
  classifyYoutubeChannels(db);
  migrateSessionEventTimestampsToText(db);
  if (
    recoveredEvents &&
    (db.prepare('PRAGMA foreign_key_check(imm_session_events)').get() ||
      db
        .prepare(
          `SELECT 1 FROM imm_subtitle_lines AS line
      LEFT JOIN imm_session_events AS event USING(event_id, session_id)
      WHERE line.event_id IS NOT NULL AND event.event_id IS NULL LIMIT 1`,
        )
        .get())
  ) {
    throw new Error('Recovered session events have broken session or subtitle links.');
  }

  ensureLexicalDailyRollupTables(db);
  ensureLifetimeSummaryTables(db);
  ensureStatsExcludedWordsTable(db);

  db.exec(`
    CREATE INDEX IF NOT EXISTS idx_anime_normalized_title
    ON imm_anime(normalized_title_key)
  `);
  db.exec(`
    CREATE INDEX IF NOT EXISTS idx_anime_anilist_id
    ON imm_anime(anilist_id)
  `);
  db.exec(`
    CREATE INDEX IF NOT EXISTS idx_anime_tmdb_id
    ON imm_anime(tmdb_id, tmdb_type)
  `);
  db.exec(`
    CREATE INDEX IF NOT EXISTS idx_videos_anime_id
    ON imm_videos(anime_id)
  `);
  db.exec(`
    CREATE INDEX IF NOT EXISTS idx_sessions_video_started
    ON imm_sessions(video_id, started_at_ms DESC)
  `);
  db.exec(`
    CREATE INDEX IF NOT EXISTS idx_sessions_status_started
    ON imm_sessions(status, started_at_ms DESC)
  `);
  db.exec(`
    CREATE INDEX IF NOT EXISTS idx_sessions_started_at
    ON imm_sessions(started_at_ms DESC)
  `);
  db.exec(`
    CREATE INDEX IF NOT EXISTS idx_sessions_ended_at
    ON imm_sessions(ended_at_ms DESC)
  `);
  db.exec(`
    CREATE INDEX IF NOT EXISTS idx_telemetry_session_sample
    ON imm_session_telemetry(session_id, sample_ms DESC)
  `);
  db.exec(`
    CREATE INDEX IF NOT EXISTS idx_telemetry_sample_ms
    ON imm_session_telemetry(sample_ms DESC)
  `);
  db.exec(`
    CREATE INDEX IF NOT EXISTS idx_events_session_ts
    ON imm_session_events(session_id, ts_ms DESC)
  `);
  db.exec(`
    CREATE INDEX IF NOT EXISTS idx_events_type_ts
    ON imm_session_events(event_type, ts_ms DESC)
  `);
  db.exec(`
    CREATE INDEX IF NOT EXISTS idx_rollups_day_video
    ON imm_daily_rollups(rollup_day, video_id)
  `);
  db.exec(`
    CREATE INDEX IF NOT EXISTS idx_rollups_month_video
    ON imm_monthly_rollups(rollup_month, video_id)
  `);
  db.exec(`
    CREATE INDEX IF NOT EXISTS idx_words_headword_word_reading
    ON imm_words(headword, word, reading)
  `);
  db.exec(`
    CREATE INDEX IF NOT EXISTS idx_words_frequency
    ON imm_words(frequency DESC)
  `);
  db.exec(`
    CREATE INDEX IF NOT EXISTS idx_kanji_kanji
    ON imm_kanji(kanji)
  `);
  db.exec(`
    CREATE INDEX IF NOT EXISTS idx_kanji_frequency
    ON imm_kanji(frequency DESC)
  `);
  db.exec(`
    CREATE INDEX IF NOT EXISTS idx_subtitle_lines_session_line
    ON imm_subtitle_lines(session_id, line_index)
  `);
  db.exec(`
    CREATE INDEX IF NOT EXISTS idx_subtitle_lines_video_line
    ON imm_subtitle_lines(video_id, line_index)
  `);
  db.exec(`
    CREATE INDEX IF NOT EXISTS idx_subtitle_lines_anime_line
    ON imm_subtitle_lines(anime_id, line_index)
  `);
  ensureSubtitleLineEventIndex(db);
  if (currentVersion?.schema_version && currentVersion.schema_version < 19) {
    backfillLexicalOccurrenceSeenMs(db);
  }

  // Covering indexes: vocabulary aggregates (frequency, first/last seen) are
  // answered from the index alone, without reading the wide subtitle-line rows.
  db.exec(`
    CREATE INDEX IF NOT EXISTS idx_word_line_occurrences_word_seen
    ON imm_word_line_occurrences(word_id, seen_ms, occurrence_count, line_id)
  `);
  db.exec(`
    CREATE INDEX IF NOT EXISTS idx_kanji_line_occurrences_kanji_seen
    ON imm_kanji_line_occurrences(kanji_id, seen_ms, occurrence_count, line_id)
  `);
  db.exec(`
    CREATE INDEX IF NOT EXISTS idx_media_art_cover_blob_hash
    ON imm_media_art(cover_blob_hash)
  `);
  db.exec(`
    CREATE INDEX IF NOT EXISTS idx_media_art_anilist_id
    ON imm_media_art(anilist_id)
  `);
  db.exec(`
    CREATE INDEX IF NOT EXISTS idx_media_art_cover_url
    ON imm_media_art(cover_url)
  `);
  db.exec(`
    CREATE INDEX IF NOT EXISTS idx_youtube_videos_channel_id
    ON imm_youtube_videos(channel_id)
  `);
  db.exec(`
    CREATE INDEX IF NOT EXISTS idx_youtube_videos_youtube_video_id
    ON imm_youtube_videos(youtube_video_id)
  `);

  // Session rollups intentionally outlive raw session and telemetry retention.
  // Preserve them across unrelated schema upgrades because deleted historical
  // buckets cannot be rebuilt after their source rows have been pruned.

  // A new database has no history to materialize. Upgrades are populated by the
  // background worker so startup never scans the existing vocabulary table.
  if (!currentVersion) {
    markLexicalDailyRollupsReady(db);
  }

  const imported = migrateLibrary(db, source, (currentVersion?.schema_version ?? 0) < 28);
  db.prepare(
    'INSERT OR IGNORE INTO imm_schema_version(schema_version,applied_at_ms) VALUES(?,?)',
  ).run(SCHEMA_VERSION, toDbTimestamp(nowMs()));
  return imported;
}

const ADOPT_INCOMING_POS_SQL =
  '(imm_words.vocabulary_visible = 0 AND excluded.vocabulary_visible = 1)';

export function createTrackerPreparedStatements(db: DatabaseSync): TrackerPreparedStatements {
  return {
    telemetryInsertStmt: db.prepare(`
      INSERT INTO imm_session_telemetry (
        session_id, sample_ms, total_watched_ms, active_watched_ms,
        lines_seen, tokens_seen, cards_mined, lookup_count,
        lookup_hits, yomitan_lookup_count, pause_count, pause_ms, seek_forward_count,
        seek_backward_count, media_buffer_events, CREATED_DATE, LAST_UPDATE_DATE
      ) VALUES (
        ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?
      )
    `),
    sessionCheckpointStmt: db.prepare(`
      UPDATE imm_sessions
      SET
        ended_media_ms = ?,
        LAST_UPDATE_DATE = ?
      WHERE session_id = ?
        AND ended_at_ms IS NULL
    `),
    eventInsertStmt: db.prepare(`
      INSERT INTO imm_session_events (
        session_id, ts_ms, event_type, line_index, segment_start_ms, segment_end_ms,
        tokens_delta, cards_delta, payload_json, CREATED_DATE, LAST_UPDATE_DATE
      ) VALUES (
        ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?
      )
    `),
    // The first sighting's POS sticks, except that a sighting that counts as vocabulary
    // replaces one that didn't: 声 seen first as a suffix must not stay hidden as grammar.
    wordUpsertStmt: db.prepare(`
      INSERT INTO imm_words (
        headword, word, reading, headword_reading, is_name, part_of_speech, pos1, pos2, pos3,
        first_seen, last_seen, frequency, frequency_rank, vocabulary_visible
      ) VALUES (
        ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, 1, ?, ?
      )
      ON CONFLICT(headword, word, reading, is_name) DO UPDATE SET
        frequency = COALESCE(frequency, 0) + 1,
        headword_reading = CASE
          WHEN imm_words.headword_reading = '' OR ${ADOPT_INCOMING_POS_SQL}
          THEN COALESCE(NULLIF(excluded.headword_reading, ''), imm_words.headword_reading)
          ELSE imm_words.headword_reading
        END,
        part_of_speech = CASE
          WHEN ${ADOPT_INCOMING_POS_SQL} OR (
            COALESCE(NULLIF(imm_words.part_of_speech, ''), 'other') = 'other'
            AND COALESCE(NULLIF(excluded.part_of_speech, ''), '') <> ''
          )
          THEN excluded.part_of_speech
          ELSE imm_words.part_of_speech
        END,
        ${(['pos1', 'pos2', 'pos3'] as const)
          .map(
            (column) => `${column} = CASE
          WHEN ${ADOPT_INCOMING_POS_SQL} THEN excluded.${column}
          ELSE COALESCE(NULLIF(imm_words.${column}, ''), excluded.${column})
        END,`,
          )
          .join('\n        ')}
        first_seen = MIN(COALESCE(first_seen, excluded.first_seen), excluded.first_seen),
        last_seen = MAX(COALESCE(last_seen, excluded.last_seen), excluded.last_seen),
        frequency_rank = CASE
          WHEN excluded.frequency_rank IS NOT NULL AND (imm_words.frequency_rank IS NULL OR excluded.frequency_rank < imm_words.frequency_rank)
          THEN excluded.frequency_rank
          ELSE imm_words.frequency_rank
        END
    `),
    kanjiUpsertStmt: db.prepare(`
      INSERT INTO imm_kanji (
        kanji, first_seen, last_seen, frequency
      ) VALUES (
        ?, ?, ?, 1
      )
      ON CONFLICT(kanji) DO UPDATE SET
        frequency = COALESCE(frequency, 0) + 1,
        first_seen = MIN(COALESCE(first_seen, excluded.first_seen), excluded.first_seen),
        last_seen = MAX(COALESCE(last_seen, excluded.last_seen), excluded.last_seen)
    `),
    subtitleLineInsertStmt: db.prepare(`
      INSERT INTO imm_subtitle_lines (
        session_id, event_id, video_id, anime_id, line_index, segment_start_ms,
        segment_end_ms, text, secondary_text, CREATED_DATE, LAST_UPDATE_DATE
      ) VALUES (
        ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?
      )
    `),
    wordSelectStmt: db.prepare(`
      SELECT id, word, headword, reading, headword_reading AS headwordReading,
        is_name AS isName, part_of_speech AS partOfSpeech,
        pos1, pos2, pos3, frequency_rank AS frequencyRank,
        vocabulary_visible AS vocabularyVisible
      FROM imm_words
      WHERE headword = ? AND word = ? AND reading = ? AND is_name = ?
    `),
    wordVisibilityUpdateStmt: db.prepare(`
      UPDATE imm_words SET vocabulary_visible = ? WHERE id = ?
    `),
    kanjiIdSelectStmt: db.prepare(`
      SELECT id FROM imm_kanji
      WHERE kanji = ?
    `),
    wordLineOccurrenceUpsertStmt: db.prepare(`
      INSERT INTO imm_word_line_occurrences (
        line_id, word_id, occurrence_count, seen_ms
      ) VALUES (
        ?, ?, ?, ?
      )
      ON CONFLICT(line_id, word_id) DO UPDATE SET
        occurrence_count = imm_word_line_occurrences.occurrence_count + excluded.occurrence_count,
        seen_ms = COALESCE(imm_word_line_occurrences.seen_ms, excluded.seen_ms)
    `),
    kanjiLineOccurrenceUpsertStmt: db.prepare(`
      INSERT INTO imm_kanji_line_occurrences (
        line_id, kanji_id, occurrence_count, seen_ms
      ) VALUES (
        ?, ?, ?, ?
      )
      ON CONFLICT(line_id, kanji_id) DO UPDATE SET
        occurrence_count = imm_kanji_line_occurrences.occurrence_count + excluded.occurrence_count,
        seen_ms = COALESCE(imm_kanji_line_occurrences.seen_ms, excluded.seen_ms)
    `),
    videoAnimeIdSelectStmt: db.prepare(`
      SELECT anime_id FROM imm_videos
      WHERE video_id = ?
    `),
  };
}

type StoredWordWrite = Omit<Extract<QueuedWrite, { kind: 'word' }>, 'kind'>;

/** Upserts one sighting of a word and returns the word's id. */
function upsertWord(stmts: TrackerPreparedStatements, word: StoredWordWrite): number {
  stmts.wordUpsertStmt.run(
    word.headword,
    word.word,
    word.reading,
    word.headwordReading,
    word.isName ? 1 : 0,
    word.partOfSpeech,
    word.pos1,
    word.pos2,
    word.pos3,
    word.firstSeen,
    word.lastSeen,
    word.frequencyRank ?? null,
    isVocabularyStatsRowVisible(word) ? 1 : 0,
  );
  return syncStoredWordVisibility(stmts, word);
}

/**
 * Persists visibility for a word that was just upserted and returns its id. The
 * upsert usually keeps the first-seen POS metadata, so visibility comes from the
 * stored row (as the vocabulary summary expects) rather than the incoming token.
 */
function syncStoredWordVisibility(
  stmts: TrackerPreparedStatements,
  key: Pick<StoredWordWrite, 'headword' | 'word' | 'reading' | 'isName'>,
): number {
  const row = stmts.wordSelectStmt.get(key.headword, key.word, key.reading, key.isName ? 1 : 0) as
    | (VocabularyVisibilityRow & { id: number; vocabularyVisible: number })
    | null;
  if (!row?.id) {
    throw new Error(`Failed to resolve imm_words id for ${key.headword}`);
  }
  const visible = isVocabularyStatsRowVisible(row) ? 1 : 0;
  if (row.vocabularyVisible !== visible) {
    stmts.wordVisibilityUpdateStmt.run(visible, row.id);
  }
  return row.id;
}

function incrementWordAggregate(
  stmts: TrackerPreparedStatements,
  occurrence: Extract<QueuedWrite, { kind: 'subtitleLine' }>['wordOccurrences'][number],
  firstSeen: number,
  lastSeen: number,
): number {
  let wordId = 0;
  for (let i = 0; i < occurrence.occurrenceCount; i += 1) {
    wordId = upsertWord(stmts, { ...occurrence, firstSeen, lastSeen });
  }
  return wordId;
}

function incrementKanjiAggregate(
  stmts: TrackerPreparedStatements,
  occurrence: Extract<QueuedWrite, { kind: 'subtitleLine' }>['kanjiOccurrences'][number],
  firstSeen: number,
  lastSeen: number,
): number {
  for (let i = 0; i < occurrence.occurrenceCount; i += 1) {
    stmts.kanjiUpsertStmt.run(occurrence.kanji, firstSeen, lastSeen);
  }
  const row = stmts.kanjiIdSelectStmt.get(occurrence.kanji) as { id: number } | null;
  if (!row?.id) {
    throw new Error(`Failed to resolve imm_kanji id for ${occurrence.kanji}`);
  }
  return row.id;
}

export function executeQueuedWrite(write: QueuedWrite, stmts: TrackerPreparedStatements): void {
  const currentMs = toDbTimestamp(nowMs());
  if (write.kind === 'telemetry') {
    if (
      write.totalWatchedMs === undefined ||
      write.activeWatchedMs === undefined ||
      write.linesSeen === undefined ||
      write.tokensSeen === undefined ||
      write.cardsMined === undefined ||
      write.lookupCount === undefined ||
      write.lookupHits === undefined ||
      write.yomitanLookupCount === undefined ||
      write.pauseCount === undefined ||
      write.pauseMs === undefined ||
      write.seekForwardCount === undefined ||
      write.seekBackwardCount === undefined ||
      write.mediaBufferEvents === undefined
    ) {
      throw new Error('Incomplete telemetry write');
    }
    const telemetrySampleMs =
      write.sampleMs === undefined ? currentMs : toDbTimestamp(write.sampleMs);
    stmts.telemetryInsertStmt.run(
      write.sessionId,
      telemetrySampleMs,
      write.totalWatchedMs,
      write.activeWatchedMs,
      write.linesSeen,
      write.tokensSeen,
      write.cardsMined,
      write.lookupCount,
      write.lookupHits,
      write.yomitanLookupCount,
      write.pauseCount,
      write.pauseMs,
      write.seekForwardCount,
      write.seekBackwardCount,
      write.mediaBufferEvents,
      currentMs,
      currentMs,
    );
    if (write.lastMediaMs !== undefined) {
      stmts.sessionCheckpointStmt.run(write.lastMediaMs ?? null, currentMs, write.sessionId);
    }
    return;
  }
  if (write.kind === 'word') {
    upsertWord(stmts, write);
    return;
  }
  if (write.kind === 'kanji') {
    stmts.kanjiUpsertStmt.run(write.kanji, write.firstSeen, write.lastSeen);
    return;
  }
  if (write.kind === 'subtitleLine') {
    const animeRow = stmts.videoAnimeIdSelectStmt.get(write.videoId) as {
      anime_id: number | null;
    } | null;
    const lineResult = stmts.subtitleLineInsertStmt.run(
      write.sessionId,
      null,
      write.videoId,
      animeRow?.anime_id ?? null,
      write.lineIndex,
      write.segmentStartMs ?? null,
      write.segmentEndMs ?? null,
      write.text,
      write.secondaryText ?? null,
      currentMs,
      currentMs,
    );
    const lineId = Number(lineResult.lastInsertRowid);
    // Match aggregate bounds to the observation, even if this write was queued
    // for a while. Flush time cannot identify which occurrence set first_seen.
    const seenMs = toDbTimestamp(Math.round(write.firstSeen * 1000));
    for (const occurrence of write.wordOccurrences) {
      const wordId = incrementWordAggregate(stmts, occurrence, write.firstSeen, write.lastSeen);
      stmts.wordLineOccurrenceUpsertStmt.run(lineId, wordId, occurrence.occurrenceCount, seenMs);
    }
    for (const occurrence of write.kanjiOccurrences) {
      const kanjiId = incrementKanjiAggregate(stmts, occurrence, write.firstSeen, write.lastSeen);
      stmts.kanjiLineOccurrenceUpsertStmt.run(lineId, kanjiId, occurrence.occurrenceCount, seenMs);
    }
    return;
  }

  if (write.kind !== 'event') throw new Error('Unknown playback write kind');
  stmts.eventInsertStmt.run(
    write.sessionId,
    write.sampleMs === undefined ? currentMs : toDbTimestamp(write.sampleMs),
    write.eventType ?? 0,
    write.lineIndex ?? null,
    write.segmentStartMs ?? null,
    write.segmentEndMs ?? null,
    write.tokensDelta ?? 0,
    write.cardsDelta ?? 0,
    write.payloadJson ?? null,
    currentMs,
    currentMs,
  );
}

export function getOrCreateVideoRecord(
  db: DatabaseSync,
  videoKey: string,
  details: {
    canonicalTitle: string;
    sourcePath: string | null;
    sourceUrl: string | null;
    sourceType: number;
  },
): number {
  const existing = db
    .prepare('SELECT video_id FROM imm_videos WHERE video_key = ?')
    .get(videoKey) as { video_id: number } | null;
  if (existing?.video_id) {
    db.prepare(
      `
        UPDATE imm_videos
        SET
          canonical_title = ?,
          LAST_UPDATE_DATE = ?
        WHERE video_id = ?
      `,
    ).run(details.canonicalTitle || 'unknown', toDbTimestamp(nowMs()), existing.video_id);
    return existing.video_id;
  }

  const currentMs = toDbTimestamp(nowMs());
  const insert = db.prepare(`
    INSERT INTO imm_videos (
      video_key, canonical_title, source_type, source_path, source_url,
      duration_ms, file_size_bytes, codec_id, container_id, width_px, height_px,
      fps_x100, bitrate_kbps, audio_codec_id, hash_sha256, screenshot_path,
      metadata_json, CREATED_DATE, LAST_UPDATE_DATE
    ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
  `);
  const result = insert.run(
    videoKey,
    details.canonicalTitle || 'unknown',
    details.sourceType,
    details.sourcePath,
    details.sourceUrl,
    0,
    null,
    null,
    null,
    null,
    null,
    null,
    null,
    null,
    null,
    null,
    null,
    currentMs,
    currentMs,
  );
  return Number(result.lastInsertRowid);
}

export function updateVideoMetadataRecord(
  db: DatabaseSync,
  videoId: number,
  metadata: VideoMetadata,
): void {
  db.prepare(
    `
      UPDATE imm_videos
      SET
        duration_ms = ?,
        file_size_bytes = ?,
        codec_id = ?,
        container_id = ?,
        width_px = ?,
        height_px = ?,
        fps_x100 = ?,
        bitrate_kbps = ?,
        audio_codec_id = ?,
        hash_sha256 = ?,
        screenshot_path = ?,
        metadata_json = ?,
        LAST_UPDATE_DATE = ?
      WHERE video_id = ?
    `,
  ).run(
    metadata.durationMs,
    metadata.fileSizeBytes,
    metadata.codecId,
    metadata.containerId,
    metadata.widthPx,
    metadata.heightPx,
    metadata.fpsX100,
    metadata.bitrateKbps,
    metadata.audioCodecId,
    metadata.hashSha256,
    metadata.screenshotPath,
    metadata.metadataJson,
    toDbTimestamp(nowMs()),
    videoId,
  );
}

export function updateVideoTitleRecord(
  db: DatabaseSync,
  videoId: number,
  canonicalTitle: string,
): void {
  db.prepare(
    `
      UPDATE imm_videos
      SET
        canonical_title = ?,
        LAST_UPDATE_DATE = ?
      WHERE video_id = ?
    `,
  ).run(canonicalTitle, toDbTimestamp(nowMs()), videoId);
}

export function upsertYoutubeVideoMetadata(
  db: DatabaseSync,
  videoId: number,
  metadata: YoutubeVideoMetadata,
): void {
  const currentMs = toDbTimestamp(nowMs());
  db.prepare(
    `
      INSERT INTO imm_youtube_videos (
        video_id,
        youtube_video_id,
        video_url,
        video_title,
        video_thumbnail_url,
        channel_id,
        channel_name,
        channel_url,
        channel_thumbnail_url,
        uploader_id,
        uploader_url,
        description,
        metadata_json,
        fetched_at_ms,
        CREATED_DATE,
        LAST_UPDATE_DATE
      ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
      ON CONFLICT(video_id) DO UPDATE SET
        youtube_video_id = excluded.youtube_video_id,
        video_url = excluded.video_url,
        video_title = excluded.video_title,
        video_thumbnail_url = excluded.video_thumbnail_url,
        channel_id = excluded.channel_id,
        channel_name = excluded.channel_name,
        channel_url = excluded.channel_url,
        channel_thumbnail_url = excluded.channel_thumbnail_url,
        uploader_id = excluded.uploader_id,
        uploader_url = excluded.uploader_url,
        description = excluded.description,
        metadata_json = excluded.metadata_json,
        fetched_at_ms = excluded.fetched_at_ms,
        LAST_UPDATE_DATE = excluded.LAST_UPDATE_DATE
    `,
  ).run(
    videoId,
    metadata.youtubeVideoId,
    metadata.videoUrl,
    metadata.videoTitle ?? null,
    metadata.videoThumbnailUrl ?? null,
    metadata.channelId ?? null,
    metadata.channelName ?? null,
    metadata.channelUrl ?? null,
    metadata.channelThumbnailUrl ?? null,
    metadata.uploaderId ?? null,
    metadata.uploaderUrl ?? null,
    metadata.description ?? null,
    null,
    currentMs,
    currentMs,
    currentMs,
  );
}
