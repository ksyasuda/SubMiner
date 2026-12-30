import { parentPort, workerData } from 'node:worker_threads';
import type { KnownWordSource } from './known-word-matcher';
import { executeVocabularySummaryTask } from './vocabulary-summary-worker';

interface VocabularySummaryWorkerData {
  dbPath: string;
  knownWords: KnownWordSource | null;
}

if (!parentPort) throw new Error('vocabulary summary worker missing parent port');

const request = workerData as VocabularySummaryWorkerData;

try {
  parentPort.postMessage({
    summary: executeVocabularySummaryTask(request.dbPath, request.knownWords),
  });
} catch (error) {
  parentPort.postMessage({ error: error instanceof Error ? error.message : String(error) });
}
