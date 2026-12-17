import { sanitizeMediaTitle } from '../../../shared/media-identity';
import { recomputeLifetimeAnimeFromMedia, recomputeLifetimeGlobalFromSummaries } from './lifetime';
import { buildVideoKey, deriveCanonicalTitle, normalizeText } from './reducer';
import type { DatabaseSync } from './sqlite';
import {
  getManualAnimeAssignment,
  getOrCreateAnimeRecord,
  getOrCreateVideoRecord,
  linkVideoToAnimeRecord,
} from './storage';
import { SOURCE_TYPE_REMOTE } from './types';

export interface JellyfinMetadata {
  displayTitle: string;
  itemTitle: string;
  seriesTitle: string | null;
  seasonNumber: number | null;
  episodeNumber: number | null;
  itemId: string;
}

function normalizeMetadataInt(value: number | null | undefined): number | null {
  return typeof value === 'number' && Number.isSafeInteger(value) ? value : null;
}

export function storeJellyfinMetadata(
  db: DatabaseSync,
  metadata: JellyfinMetadata,
  normalizedPath: string,
): void {
  const displayTitle =
    normalizeText(sanitizeMediaTitle(metadata.displayTitle)) ||
    normalizeText(sanitizeMediaTitle(metadata.itemTitle)) ||
    deriveCanonicalTitle(normalizedPath);
  const itemTitle = normalizeText(sanitizeMediaTitle(metadata.itemTitle)) || displayTitle;
  const seriesTitle = normalizeText(sanitizeMediaTitle(metadata.seriesTitle));
  const libraryTitle = seriesTitle || itemTitle;
  const seasonNumber = normalizeMetadataInt(metadata.seasonNumber);
  const episodeNumber = normalizeMetadataInt(metadata.episodeNumber);
  if (!libraryTitle) {
    return;
  }

  const videoId = getOrCreateVideoRecord(db, buildVideoKey(normalizedPath, SOURCE_TYPE_REMOTE), {
    canonicalTitle: displayTitle,
    sourcePath: null,
    sourceUrl: normalizedPath,
    sourceType: SOURCE_TYPE_REMOTE,
  });
  const previousLink = db
    .prepare('SELECT anime_id AS animeId FROM imm_videos WHERE video_id = ?')
    .get(videoId) as { animeId: number | null } | null;
  const metadataJson = JSON.stringify({
    source: 'jellyfin',
    itemId: normalizeText(metadata.itemId) || null,
    itemTitle,
    seriesTitle: seriesTitle || null,
    displayTitle,
    seasonNumber,
    episodeNumber,
  });
  const animeId =
    getManualAnimeAssignment(db, videoId) ??
    getOrCreateAnimeRecord(db, {
      parsedTitle: libraryTitle,
      canonicalTitle: libraryTitle,
      seasonScope: seasonNumber,
      anilistId: null,
      titleRomaji: null,
      titleEnglish: null,
      titleNative: null,
      metadataJson,
    });
  linkVideoToAnimeRecord(db, videoId, {
    animeId,
    parsedBasename: null,
    parsedTitle: libraryTitle,
    parsedSeason: seasonNumber,
    parsedEpisode: episodeNumber,
    parserSource: 'jellyfin',
    parserConfidence: 1,
    parseMetadataJson: metadataJson,
  });

  const hasLifetimeMedia = Boolean(
    db.prepare('SELECT 1 FROM imm_lifetime_media WHERE video_id = ?').get(videoId),
  );
  if (hasLifetimeMedia || (previousLink && previousLink.animeId !== animeId)) {
    // Playback-time relink: only the old and new anime are affected, so
    // recompute just those from the media ledger instead of a full repair.
    const affectedAnimeIds = new Set<number>([animeId]);
    if (previousLink?.animeId) affectedAnimeIds.add(previousLink.animeId);
    recomputeLifetimeAnimeFromMedia(db, [...affectedAnimeIds]);
    recomputeLifetimeGlobalFromSummaries(db);
  }
}
