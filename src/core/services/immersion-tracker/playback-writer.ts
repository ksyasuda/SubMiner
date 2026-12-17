import fs from 'node:fs';
import { randomUUID } from 'node:crypto';
import path from 'node:path';
import { createLogger } from '../../../logger';
import { applySessionLifetimeSummary, reconcileStaleActiveSessions } from './lifetime';
import { buildVideoKey, deriveCanonicalTitle, isRemoteSource } from './reducer';
import { finalizeSessionRecord, startSessionRecord } from './session';
import { holdPlaybackOwner } from './session-owner';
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
  type QueuedWrite,
  type SessionState,
} from './types';

const logger = createLogger('main:immersion-tracker:playback');

export interface Playback {
  uuid: string;
  path: string;
  title: string;
  state: SessionState;
  durationMs?: number;
  rename?: boolean;
  watched?: boolean;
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
  recoverPendingPlayback(dbPath, db);
  return reconcileStaleActiveSessions(db);
}

// A snapshot must include a locked shutdown even before the next desktop
// launch. Replay onto the copy without modifying a read-only source profile.
export function recoverForSync(source: string, destination = source): void {
  if (!fs.existsSync(source + '.pending')) return;
  const db = new Database(destination);
  try {
    db.exec('PRAGMA foreign_keys=ON; PRAGMA busy_timeout=5000');
    recoverPendingPlayback(source, db, source !== destination);
  } finally {
    db.close();
  }
}

function recoverPendingPlayback(dbPath: string, db: DatabaseSync, copyOnly = false): void {
  if (dbPath === ':memory:') return;
  const dir = fs.realpathSync(dbPath) + '.pending';
  if (!fs.existsSync(dir)) return;
  for (const name of fs.readdirSync(dir).sort()) {
    if (!/^[a-f0-9-]{36}\.json$/.test(name)) continue;
    const file = path.join(dir, name);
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
        immediateTransaction(db, () => {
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
  } else if (playback.rename) {
    updateVideoTitleRecord(db, videoId, title);
  }
  if (playback.durationMs !== undefined) {
    db.prepare('UPDATE imm_videos SET duration_ms=?, LAST_UPDATE_DATE=? WHERE video_id=?').run(
      playback.durationMs,
      nowMs(),
      videoId,
    );
  }
  if (playback.watched) markVideoWatched(db, videoId, true);
  for (const write of writes) {
    if ('sessionId' in write && write.sessionId !== sessionId) {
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
      if (committed && playback && result) {
        Object.assign(playback.state, result);
        playback.rename = false;
        playback.watched = false;
        playback.durationMs = undefined;
      }
      return committed;
    } catch (error) {
      if (error instanceof Error && /statements in progress/i.test(error.message)) return false;
      throw error;
    }
  }
}
