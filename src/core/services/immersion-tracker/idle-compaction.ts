import path from 'node:path';
import { spawn } from 'node:child_process';
import { rollupZoneChanged, type RollupRetention } from './maintenance';
import { cleanupPending, vacuumDue } from './compaction';
import { isDatabaseBusy, type DatabaseSync } from './sqlite';

const IDLE_MS = 5 * 60_000;

// A synchronous SQLite VACUUM cannot observe a worker message or an abort flag.
// Use a separate process so cancellation releases its writer lock even mid-call.
export function runCompactionWorker(
  dbPath: string,
  intervalMs: number,
  signal: AbortSignal,
  rollupRetention?: RollupRetention,
): Promise<boolean> {
  return new Promise((resolve, reject) => {
    const script = path.join(__dirname, 'compaction-child' + path.extname(__filename));
    const args = [script, dbPath, String(intervalMs)];
    if (rollupRetention)
      args.push(
        String(rollupRetention.dailyRollupRetentionMs),
        String(rollupRetention.monthlyRollupRetentionMs),
      );
    const child = spawn(process.execPath, args, {
      env: { ...process.env, ELECTRON_RUN_AS_NODE: '1' },
      stdio: ['ignore', 'ignore', 'pipe'],
      windowsHide: true,
    });
    let errorText = '';
    child.stderr.on('data', (chunk) => {
      errorText += chunk;
    });
    const stop = () => {
      child.kill('SIGKILL');
    };
    process.once('exit', stop);
    signal.addEventListener('abort', stop, { once: true });
    if (signal.aborted) stop();
    const cleanup = () => {
      process.off('exit', stop);
      signal.removeEventListener('abort', stop);
    };
    child.once('error', (error) => {
      cleanup();
      reject(error);
    });
    child.once('close', (code) => {
      cleanup();
      if (signal.aborted || code === 75) resolve(false);
      else if (code === 0) resolve(true);
      else reject(new Error(errorText.trim() || `Stats compaction exited with code ${code}`));
    });
  });
}

export class IdleCompaction {
  private timer?: ReturnType<typeof setTimeout>;
  private controller?: AbortController;
  private stopped = false;
  private syncs = 0;
  private retryMs: number;

  constructor(
    private readonly options: {
      db: DatabaseSync;
      dbPath: string;
      intervalMs: number;
      idleMs?: number;
      rollupRetention?: RollupRetention;
      idle: () => boolean;
      warn: (error: unknown) => void;
    },
  ) {
    this.retryMs = options.idleMs ?? IDLE_MS;
  }

  pause(): void {
    clearTimeout(this.timer);
    this.timer = undefined;
    this.controller?.abort();
  }

  pauseForSync(): () => void {
    this.pause();
    this.syncs++;
    let resumed = false;
    return () => {
      if (resumed) return;
      resumed = true;
      this.syncs--;
      this.schedule();
    };
  }

  destroy(): void {
    this.stopped = true;
    this.pause();
  }

  schedule(delayMs = this.options.idleMs ?? IDLE_MS): void {
    if (
      this.stopped ||
      this.syncs ||
      this.timer ||
      this.controller ||
      this.options.dbPath === ':memory:'
    )
      return;
    this.timer = setTimeout(() => {
      this.timer = undefined;
      void this.run();
    }, delayMs);
    this.timer.unref();
  }

  private async run(): Promise<void> {
    const { db, dbPath, intervalMs, idle, warn } = this.options;
    if (!idle()) {
      this.schedule();
      return;
    }
    const controller = new AbortController();
    this.controller = controller;
    let retry = false;
    let rebuilt = false;
    try {
      // A timezone change should start promptly without bringing VACUUM
      // forward. A cancelled rebuild leaves the old zone for the next idle run.
      if (this.options.rollupRetention && rollupZoneChanged(db)) {
        rebuilt = await runCompactionWorker(
          dbPath,
          intervalMs,
          controller.signal,
          this.options.rollupRetention,
        );
        retry = !rebuilt;
        return;
      }
      if (!cleanupPending(db) && !vacuumDue(db, intervalMs, Date.now())) return;
      retry = !(await runCompactionWorker(dbPath, intervalMs, controller.signal));
    } catch (error) {
      retry = isDatabaseBusy(error);
      warn(error);
    } finally {
      this.controller = undefined;
      if (rebuilt) this.schedule();
      if (controller.signal.aborted || !retry) this.retryMs = this.options.idleMs ?? IDLE_MS;
      if (retry && !this.stopped && idle()) {
        this.schedule(this.retryMs);
        if (!controller.signal.aborted) this.retryMs = Math.min(this.retryMs * 2, 60 * 60_000);
      }
    }
  }
}
