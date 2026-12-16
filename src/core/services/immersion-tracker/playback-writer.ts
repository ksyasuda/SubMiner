import fs from 'node:fs';
import { randomUUID } from 'node:crypto';
import path from 'node:path';
import { createLogger } from '../../../logger';
import { applySessionLifetimeSummary, reconcileStaleActiveSessions } from './lifetime';
import { buildVideoKey, deriveCanonicalTitle, isRemoteSource } from './reducer';
import { finalizeSessionRecord, startSessionRecord } from './session';
import { nowMs } from './time';
import { Database, tryImmediateWrite, type DatabaseSync } from './sqlite';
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

function recoverPendingPlayback(dbPath: string, db: DatabaseSync): void {
  if (dbPath === ':memory:') return;
  const dir = fs.realpathSync(dbPath) + '.pending';
  if (!fs.existsSync(dir)) return;
  const statements = createTrackerPreparedStatements(db);
  for (const name of fs.readdirSync(dir).sort()) {
    if (!/^[a-f0-9-]{36}\.json$/.test(name)) continue;
    const file = path.join(dir, name);
    // A concurrent recovery may have committed and removed the file since
    // readdir. Read first, then check UUIDs under the writer lock.
    let sessions: FinishedPlayback[];
    try {
      sessions = JSON.parse(fs.readFileSync(file, 'utf8'));
      if (
        !Array.isArray(sessions) ||
        !sessions.every(
          (s) =>
            s?.uuid && s.state && s.path && Number.isFinite(s.endedAt) && Array.isArray(s.writes),
        )
      ) {
        throw new Error('Invalid pending session data');
      }
    } catch (error) {
      if ((error as NodeJS.ErrnoException).code !== 'ENOENT')
        logger.warn('Skipping unreadable pending playback file', file);
      continue;
    }
    const recovered = tryImmediateWrite(db, () => {
      for (const session of sessions) {
        const existing = db
          .prepare('SELECT session_id,video_id,ended_at_ms FROM imm_sessions WHERE session_uuid=?')
          .get(session.uuid) as
          | { session_id: number; video_id: number; ended_at_ms: string | null }
          | undefined;
        if (existing?.ended_at_ms != null) continue;
        if (session.state.sessionId && !existing) continue;
        session.state.sessionId = existing?.session_id ?? 0;
        session.state.videoId = existing?.video_id ?? 0;
        writePlayback(db, statements, session, session.writes, session.endedAt);
      }
    });
    if (!recovered) throw new Error('Stats database is locked');
    try {
      fs.rmSync(file, { force: true });
    } catch {
      logger.warn('Could not remove imported playback file', file);
    }
  }
}

function writePlayback(
  db: DatabaseSync,
  statements: ReturnType<typeof createTrackerPreparedStatements>,
  playback: Playback,
  writes: readonly QueuedWrite[],
  endedAt?: number,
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
        String(process.pid),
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
  private readonly statements: ReturnType<typeof createTrackerPreparedStatements>;

  constructor(
    dbPath: string,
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
        if (playback) result = writePlayback(this.db, this.statements, playback, writes, endedAt);
        else for (const write of writes) executeQueuedWrite(write, this.statements);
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
