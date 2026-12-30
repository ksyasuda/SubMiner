import fs from 'node:fs';
import { randomUUID } from 'node:crypto';
import path from 'node:path';
import { createLogger } from '../../../logger';
import { isProperNoun } from './countable-words';
import { applySessionLifetimeSummary, reconcileStaleActiveSessions } from './lifetime';
import {
  buildVideoKey,
  createInitialSessionState,
  deriveCanonicalTitle,
  isRemoteSource,
} from './reducer';
import { finalizeSessionRecord, startSessionRecord } from './session';
import { storeJellyfinMetadata, type JellyfinMetadata } from './jellyfin-metadata';
import { holdPlaybackOwner } from './session-owner';
import { ensureRollupArchive } from './rollup-archive';
import { refreshSessionRollups } from './maintenance';
import { nowMs } from './time';
import {
  Database,
  immediateTransaction,
  isDatabaseBusy,
  tryImmediateWrite,
  type DatabaseSync,
} from './sqlite';
import {
  applyPragmas,
  createTrackerPreparedStatements,
  executeQueuedWrite,
  getOrCreateVideoRecord,
  updateVideoTitleRecord,
} from './storage';
import { markVideoWatched } from './query-maintenance';
import {
  SOURCE_TYPE_LOCAL,
  SOURCE_TYPE_REMOTE,
  type CountedWordOccurrence,
  type QueuedWrite,
  type SessionState,
} from './types';

const logger = createLogger('main:immersion-tracker:playback');

export interface Playback {
  uuid: string;
  path: string;
  title: string;
  state: SessionState;
  jellyfin?: JellyfinMetadata;
  durationMs?: number;
  rename?: boolean;
  watchedAtMs?: number;
}

export interface FinishedPlayback extends Playback {
  endedAt: number;
  writes: QueuedWrite[];
}

// A quit while another process holds the writer cannot wait for SQLite.
// Only these exceptional sessions need a recovery file. Publish atomically,
// then deduplicate by session UUID if the process dies after COMMIT.
export function savePendingPlayback(dbPath: string, sessions: FinishedPlayback[]): void {
  if (!sessions.length || dbPath === ':memory:') return;
  const dir = fs.realpathSync(dbPath) + '.pending';
  fs.mkdirSync(dir, { recursive: true, mode: 0o700 });
  const name = path.join(dir, randomUUID());
  fs.writeFileSync(name + '.tmp', JSON.stringify(sessions), { mode: 0o600, flag: 'wx' });
  fs.renameSync(name + '.tmp', name + '.json');
}

export function recoverPlayback(dbPath: string, db: DatabaseSync): number {
  const processed = new Set<string>();
  let reconciled = 0;
  const hasNewFiles = () => pendingFiles(dbPath).some((file) => !processed.has(file));
  for (;;) {
    recoverPendingPlayback(dbPath, db, false, processed);
    // An owner publishes its file before releasing its lock. Check again
    // after observing dead owners, while holding the database writer.
    reconciled += reconcileStaleActiveSessions(db, () => !hasNewFiles());
    if (!hasNewFiles()) return reconciled;
  }
}

// A snapshot must include a locked shutdown even before the next desktop
// launch. Replay onto the copy without modifying a read-only source profile.
export function recoverForSync(source: string, destination = source): void {
  if (!fs.existsSync(source + '.pending')) return;
  const db = new Database(destination);
  try {
    db.exec('PRAGMA foreign_keys=ON; PRAGMA busy_timeout=5000');
    ensureRollupArchive(db);
    recoverPendingPlayback(source, db, source !== destination);
  } finally {
    db.close();
  }
}

function normalizePendingWord(word: Omit<CountedWordOccurrence, 'occurrenceCount'>): void {
  if (
    ![
      word.headword,
      word.word,
      word.reading,
      word.partOfSpeech,
      word.pos1,
      word.pos2,
      word.pos3,
    ].every((value) => typeof value === 'string') ||
    (word.frequencyRank != null && !Number.isFinite(word.frequencyRank))
  ) {
    throw new Error('Invalid pending word');
  }
  // Files saved by versions before schema 31 lack these.
  if (typeof word.headwordReading !== 'string') word.headwordReading = '';
  word.isName = word.isName === true || isProperNoun(word.pos2);
}

// SQLite's column affinity doesn't reject text in integer columns. Check
// the persisted counters before allowing a recovery record into a transaction.
function validatePendingPlayback(session: FinishedPlayback): void {
  const { state, durationMs, writes, jellyfin } = session;
  if (
    jellyfin !== undefined &&
    (!jellyfin ||
      typeof jellyfin !== 'object' ||
      Array.isArray(jellyfin) ||
      typeof jellyfin.itemId !== 'string' ||
      typeof jellyfin.itemTitle !== 'string' ||
      typeof jellyfin.displayTitle !== 'string' ||
      (jellyfin.seriesTitle != null && typeof jellyfin.seriesTitle !== 'string') ||
      (jellyfin.seasonNumber != null && !Number.isSafeInteger(jellyfin.seasonNumber)) ||
      (jellyfin.episodeNumber != null && !Number.isSafeInteger(jellyfin.episodeNumber)))
  )
    throw new Error('Invalid Jellyfin metadata');
  if (
    typeof session.title !== 'string' ||
    (session.watchedAtMs !== undefined && !Number.isSafeInteger(session.watchedAtMs)) ||
    (durationMs !== undefined && (!Number.isFinite(durationMs) || durationMs < 0))
  ) {
    throw new Error('Invalid pending video');
  }
  for (const [key, initial] of Object.entries(createInitialSessionState(0, 0, 0))) {
    const value = state[key as keyof SessionState];
    if (
      typeof initial === 'boolean'
        ? typeof value !== 'boolean'
        : !(initial === null && value === null) && !Number.isFinite(value)
    ) {
      throw new Error('Invalid session field ' + key);
    }
  }
  for (const write of writes) {
    if (write.kind === 'event' || write.kind === 'telemetry') {
      // Binding a boolean to a text parameter can abort native libsql.
      if (write.payloadJson != null && typeof write.payloadJson !== 'string')
        throw new Error('Invalid event payload');
      for (const [key, value] of Object.entries(write)) {
        if (key === 'kind' || key === 'payloadJson' || value === null) continue;
        if (!Number.isFinite(value)) throw new Error('Invalid write field ' + key);
      }
    } else if (write.kind === 'word' || write.kind === 'kanji' || write.kind === 'subtitleLine') {
      if (!Number.isFinite(write.firstSeen) || !Number.isFinite(write.lastSeen))
        throw new Error('Invalid occurrence time');
      if (write.kind === 'word') normalizePendingWord(write);
      if (write.kind === 'kanji' && typeof write.kanji !== 'string')
        throw new Error('Invalid pending kanji');
      if (write.kind === 'subtitleLine') {
        if (
          !Number.isSafeInteger(write.lineIndex) ||
          write.lineIndex < 0 ||
          (write.segmentStartMs != null && !Number.isFinite(write.segmentStartMs)) ||
          (write.segmentEndMs != null && !Number.isFinite(write.segmentEndMs)) ||
          typeof write.text !== 'string' ||
          (write.secondaryText != null && typeof write.secondaryText !== 'string') ||
          !Array.isArray(write.wordOccurrences) ||
          !Array.isArray(write.kanjiOccurrences)
        )
          throw new Error('Invalid subtitle line');
        for (const word of write.wordOccurrences) normalizePendingWord(word);
        for (const entry of write.kanjiOccurrences) {
          if (typeof entry.kanji !== 'string') throw new Error('Invalid pending kanji');
        }
        for (const occurrence of [...write.wordOccurrences, ...write.kanjiOccurrences]) {
          if (!Number.isSafeInteger(occurrence.occurrenceCount) || occurrence.occurrenceCount <= 0)
            throw new Error('Invalid occurrence count');
        }
      }
    } else {
      throw new Error('Unknown playback write kind');
    }
  }
}

function pendingFiles(dbPath: string): string[] {
  if (dbPath === ':memory:') return [];
  const dir = fs.realpathSync(dbPath) + '.pending';
  if (!fs.existsSync(dir)) return [];
  return fs
    .readdirSync(dir)
    .filter((name) => /^[a-f0-9-]{36}\.json$/.test(name))
    .sort()
    .map((name) => path.join(dir, name));
}

function recoverPendingPlayback(
  dbPath: string,
  db: DatabaseSync,
  copyOnly = false,
  processed = new Set<string>(),
): void {
  for (const file of pendingFiles(dbPath)) {
    if (processed.has(file)) continue;
    processed.add(file);
    let contents: string;
    try {
      contents = fs.readFileSync(file, 'utf8');
    } catch (error) {
      if ((error as NodeJS.ErrnoException).code === 'ENOENT') continue;
      throw error;
    }
    let invalid = false;
    let sessions: FinishedPlayback[] = [];
    try {
      const parsed: unknown = JSON.parse(contents);
      if (!Array.isArray(parsed)) throw new Error('Expected a session list');
      sessions = parsed;
    } catch {
      invalid = true;
    }
    // Isolate each episode. A crash between commits is safe because the
    // session UUID and completion state are checked under the writer lock.
    for (const session of sessions) {
      try {
        if (
          !session?.state ||
          typeof session.uuid !== 'string' ||
          !session.uuid ||
          typeof session.path !== 'string' ||
          !session.path ||
          !Number.isFinite(session.endedAt) ||
          !Array.isArray(session.writes)
        )
          throw new Error('Invalid pending session');
        // Pre-30 recovery files only recorded a boolean. Use the end of
        // that session as the latest possible completion time.
        if ('watched' in session && session.watched === true)
          session.watchedAtMs ??= session.endedAt;
        validatePendingPlayback(session);
        immediateTransaction(db, () => {
          if (
            db.prepare('SELECT 1 FROM imm_archived_sessions WHERE session_uuid=?').get(session.uuid)
          )
            return;
          const existing = db
            .prepare(
              'SELECT session_id,video_id,ended_at_ms FROM imm_sessions WHERE session_uuid=?',
            )
            .get(session.uuid) as
            | { session_id: number; video_id: number; ended_at_ms: string | null }
            | undefined;
          if (existing?.ended_at_ms != null || (session.state.sessionId && !existing)) return;
          session.state.sessionId = existing?.session_id ?? 0;
          session.state.videoId = existing?.video_id ?? 0;
          const result = writePlayback(
            db,
            createTrackerPreparedStatements(db),
            session,
            session.writes,
            session.endedAt,
          );
          // A headless migration may replay before the app can parse titles.
          db.prepare(
            `INSERT OR REPLACE INTO imm_rollup_state(state_key,state_value)
            SELECT 'recovered_video:'||video_id,video_key FROM imm_videos WHERE video_id=? AND anime_id IS NULL`,
          ).run(result.videoId);
        });
      } catch (error) {
        // Leave recoverable I/O failures in place for a later retry.
        const code = String((error as { code?: string })?.code ?? '');
        if (
          isDatabaseBusy(error) ||
          /SQLITE_(FULL|IOERR|READONLY|CANTOPEN|NOMEM|CORRUPT)/.test(code) ||
          /disk (?:I\/O|is full)|readonly database|statements in progress/i.test(String(error))
        )
          throw error;
        invalid = true;
        logger.warn('Skipped invalid pending playback entry', file, error);
      }
    }
    if (invalid) logger.warn('Pending playback contains invalid data', file);
    if (copyOnly) continue;
    try {
      if (invalid) fs.renameSync(file, file + '.bad');
      else fs.rmSync(file, { force: true });
    } catch (error) {
      if ((error as NodeJS.ErrnoException).code !== 'ENOENT')
        logger.warn('Could not retire pending playback file', file);
    }
  }
}

function writePlayback(
  db: DatabaseSync,
  statements: ReturnType<typeof createTrackerPreparedStatements>,
  playback: Playback,
  writes: readonly QueuedWrite[],
  endedAt?: number,
  owner?: string,
): SessionState {
  const { path: mediaPath, title, state } = playback;
  let { sessionId, videoId } = state;
  if (playback.jellyfin) storeJellyfinMetadata(db, playback.jellyfin, mediaPath);
  if (!sessionId) {
    const remote = isRemoteSource(mediaPath);
    const sourceType = remote ? SOURCE_TYPE_REMOTE : SOURCE_TYPE_LOCAL;
    const key = buildVideoKey(mediaPath, sourceType);
    // A Jellyfin title wins over mpv's potentially stale playlist title.
    const jellyfin = db
      .prepare(
        "SELECT canonical_title AS title FROM imm_videos WHERE video_key=? AND parser_source='jellyfin'",
      )
      .get(key) as { title: string } | undefined;
    videoId = getOrCreateVideoRecord(db, key, {
      canonicalTitle: jellyfin?.title || title || deriveCanonicalTitle(mediaPath),
      sourceType,
      sourcePath: remote ? null : mediaPath,
      sourceUrl: remote ? mediaPath : null,
    });
    sessionId = startSessionRecord(db, videoId, state.startedAtMs, playback.uuid).sessionId;
    if (endedAt === undefined) {
      db.prepare('INSERT OR REPLACE INTO imm_rollup_state(state_key,state_value) VALUES(?,?)').run(
        'active_owner:' + sessionId,
        owner,
      );
    }
  } else if (playback.rename && !playback.jellyfin) {
    updateVideoTitleRecord(db, videoId, title);
  }
  if (playback.durationMs !== undefined) {
    db.prepare('UPDATE imm_videos SET duration_ms=?, LAST_UPDATE_DATE=? WHERE video_id=?').run(
      playback.durationMs,
      nowMs(),
      videoId,
    );
  }
  if (playback.watchedAtMs !== undefined) markVideoWatched(db, videoId, true, playback.watchedAtMs);
  for (const write of writes) {
    if (
      'sessionId' in write &&
      (write.sessionId !== sessionId ||
        (write.kind === 'subtitleLine' && write.videoId !== videoId))
    ) {
      executeQueuedWrite(
        write.kind === 'subtitleLine' ? { ...write, sessionId, videoId } : { ...write, sessionId },
        statements,
      );
    } else executeQueuedWrite(write, statements);
  }
  const result = { ...state, sessionId, videoId };
  if (endedAt !== undefined) {
    finalizeSessionRecord(db, result, endedAt);
    applySessionLifetimeSummary(db, result, endedAt);
    // Both a delayed live flush and disk replay can arrive behind the
    // incremental maintenance watermark. Refresh only this video's groups.
    refreshSessionRollups(db, [sessionId]);
    db.prepare('DELETE FROM imm_rollup_state WHERE state_key=?').run('active_owner:' + sessionId);
  }
  return result;
}

// Keep dashboard/metadata statements off the session connection. libsql can
// retain a failed statement and reject a later COMMIT on the same connection.
export class PlaybackWriter {
  private readonly db: DatabaseSync;
  private owner?: ReturnType<typeof holdPlaybackOwner>;
  private readonly statements: ReturnType<typeof createTrackerPreparedStatements>;

  constructor(
    private readonly dbPath: string,
    private readonly main: DatabaseSync,
  ) {
    this.db = dbPath === ':memory:' ? main : new Database(dbPath);
    try {
      if (this.db !== main) applyPragmas(this.db, 0);
      this.statements = createTrackerPreparedStatements(this.db);
    } catch (error) {
      this.close();
      throw error;
    }
  }

  close(): void {
    this.owner?.close();
    if (this.db !== this.main) this.db.close();
  }

  // Never publish provisional IDs or remove buffered events before COMMIT.
  tryWrite(
    playback: Playback | undefined,
    writes: readonly QueuedWrite[],
    endedAt?: number,
  ): boolean {
    let result: SessionState | undefined;
    try {
      const committed = tryImmediateWrite(this.db, () => {
        if (playback) {
          // An older peer may have deleted this row. Never attach buffered
          // events to a reused ID or stop the next episode behind it.
          if (
            playback.state.sessionId &&
            !this.db
              .prepare(
                'SELECT 1 FROM imm_sessions WHERE session_id=? AND session_uuid=? AND status=1',
              )
              .get(playback.state.sessionId, playback.uuid)
          )
            return;
          if (!playback.state.sessionId && endedAt === undefined)
            this.owner ??= holdPlaybackOwner(this.dbPath);
          result = writePlayback(
            this.db,
            this.statements,
            playback,
            writes,
            endedAt,
            this.owner?.id,
          );
        } else for (const write of writes) executeQueuedWrite(write, this.statements);
      });
      if (committed && playback) {
        // A deleted session also consumes its queued flags. Otherwise the
        // flush timer keeps probing the missing row every 100 ms.
        if (result) Object.assign(playback.state, result);
        playback.jellyfin = undefined;
        playback.rename = false;
        playback.watchedAtMs = undefined;
        playback.durationMs = undefined;
      }
      return committed;
    } catch (error) {
      if (error instanceof Error && /statements in progress/i.test(error.message)) return false;
      throw error;
    }
  }
}
