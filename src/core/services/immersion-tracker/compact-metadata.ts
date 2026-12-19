import { createHash } from 'node:crypto';
import { setTimeout as delay } from 'node:timers/promises';
import { compactCover, COVER_THRESHOLD } from '../cover-thumbnail';
import { buildCoverBlobReference } from './storage';
import type { DatabaseSync } from './sqlite';

// Keep named video/channel fields. Earlier builds also retained the entire
// yt-dlp response, including all stream formats and subtitle variants.
export function discardYoutubeProbeCache(db: DatabaseSync) {
  db.exec('UPDATE imm_youtube_videos SET metadata_json=NULL WHERE metadata_json IS NOT NULL');
}

// Read one image at a time. Never hold a transaction across a decode or
// change a hash in place: stats sync and the launcher rely on content hashes.
export async function compactStoredCovers(
  db: DatabaseSync,
  stopped: () => boolean,
  locked: () => boolean = () => false,
) {
  const next = db.prepare(`SELECT rowid AS id,blob_hash AS hash,cover_blob AS image
    FROM imm_cover_art_blobs WHERE rowid>? AND rowid<=? AND length(cover_blob)>?
    ORDER BY rowid LIMIT 1`);
  const { last } = db
    .prepare('SELECT COALESCE(MAX(rowid),0) AS last FROM imm_cover_art_blobs')
    .get() as { last: number };
  let cursor = 0;
  while (cursor < last && !stopped()) {
    if (locked()) {
      await delay(1000, undefined, { ref: false });
      continue;
    }
    const row = next.get(cursor, last, COVER_THRESHOLD) as
      | { id: number; hash: string; image: Buffer }
      | undefined;
    if (!row) break;
    const original = Buffer.from(row.image);
    const data = await compactCover(original);
    if (stopped()) return;
    if (data.length < original.length) {
      const hash = createHash('sha256').update(data).digest('hex');
      // Keep the encoded bytes across retries. Never sleep with a transaction open.
      while (!stopped()) {
        if (!locked() && tryReplaceCover(db, row.hash, hash, data)) break;
        await delay(1000, undefined, { ref: false });
      }
    }
    cursor = row.id;
    await delay(100, undefined, { ref: false });
  }
}

function tryReplaceCover(db: DatabaseSync, oldHash: string, hash: string, data: Buffer) {
  try {
    db.exec('BEGIN IMMEDIATE');
    try {
      db.prepare(
        `INSERT OR IGNORE INTO imm_cover_art_blobs(blob_hash,cover_blob,CREATED_DATE,LAST_UPDATE_DATE)
        SELECT ?,?,CREATED_DATE,LAST_UPDATE_DATE FROM imm_cover_art_blobs WHERE blob_hash=?`,
      ).run(hash, data, oldHash);
      db.prepare(
        'UPDATE imm_media_art SET cover_blob_hash=?,cover_blob=? WHERE cover_blob_hash=?',
      ).run(hash, buildCoverBlobReference(hash), oldHash);
      db.prepare('UPDATE library_posters SET hash=? WHERE hash=?').run(hash, oldHash);
      db.prepare('DELETE FROM imm_cover_art_blobs WHERE blob_hash=?').run(oldHash);
      db.exec('COMMIT');
    } catch (error) {
      db.exec('ROLLBACK');
      throw error;
    }
    return true;
  } catch (error) {
    if (
      error instanceof Error &&
      (('code' in error && String(error.code).startsWith('SQLITE_BUSY')) ||
        error.message.includes('database is locked'))
    )
      return false;
    throw error;
  }
}
