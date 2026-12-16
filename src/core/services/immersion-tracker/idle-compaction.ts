import path from 'node:path';
import { Worker } from 'node:worker_threads';
import { cleanupPending, vacuumDue } from './compaction';
import type { DatabaseSync } from './sqlite';

const IDLE_MS = 5 * 60_000;

export function runCompactionWorker(
  dbPath: string,
  intervalMs: number,
  interrupt: Int32Array,
): Promise<boolean> {
  return new Promise((resolve, reject) => {
    const extension = path.extname(__filename);
    const worker = new Worker(path.join(__dirname, 'compaction-worker-thread' + extension), {
      workerData: { dbPath, intervalMs, interrupt },
    });
    worker.once('message', resolve);
    worker.once('error', reject);
    worker.once('exit', (code) =>
      reject(new Error(`Compaction worker exited without a result (${code})`)),
    );
  });
}

export class IdleCompaction {
  private timer?: ReturnType<typeof setTimeout>;
  private interrupt?: Int32Array;
  private stopped = false;
  private syncs = 0;

  constructor(
    private readonly options: {
      db: DatabaseSync;
      dbPath: string;
      intervalMs: number;
      idle: () => boolean;
      warn: (error: unknown) => void;
    },
  ) {}

  pause(): void {
    clearTimeout(this.timer);
    this.timer = undefined;
    if (this.interrupt) Atomics.store(this.interrupt, 0, 1);
  }

  deferUntil(done: Promise<unknown>): void {
    this.pause();
    this.syncs++;
    const resume = () => {
      this.syncs--;
      this.schedule();
    };
    void done.then(resume, resume);
  }

  destroy(): void {
    this.stopped = true;
    this.pause();
  }

  schedule(): void {
    if (
      this.stopped ||
      this.syncs ||
      this.timer ||
      this.interrupt ||
      this.options.dbPath === ':memory:'
    )
      return;
    this.timer = setTimeout(() => {
      this.timer = undefined;
      void this.run();
    }, IDLE_MS);
    this.timer.unref();
  }

  private async run(): Promise<void> {
    const { db, dbPath, intervalMs, idle, warn } = this.options;
    let retry = false;
    try {
      if (!idle()) {
        this.schedule();
        return;
      }
      if (!cleanupPending(db) && !vacuumDue(db, intervalMs, Date.now())) return;
      this.interrupt = new Int32Array(new SharedArrayBuffer(4));
      retry = !(await runCompactionWorker(dbPath, intervalMs, this.interrupt));
    } catch (error) {
      warn(error);
    } finally {
      this.interrupt = undefined;
      if (retry) this.schedule();
    }
  }
}
