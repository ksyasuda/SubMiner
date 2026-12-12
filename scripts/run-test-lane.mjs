import { fileURLToPath } from 'node:url';
import { resolve } from 'node:path';
import { availableParallelism } from 'node:os';
import { spawn, spawnSync } from 'node:child_process';
import { collectLaneFiles } from './test-lanes.ts';

// Runs a test lane in parallel worker batches (with automatic per-file fallback
// on any batch failure so attribution stays exact while avoiding hundreds of
// Bun startup costs). Use --per-file for strict 1-file-per-process mode or
// --single-process for all-in-one-process debugging.
//
// Usage: bun scripts/run-test-lane.mjs <lane> [--jobs N] [--batch-size N] [--timeout-secs N] [--per-file] [--single-process]

const repoRoot = resolve(fileURLToPath(new URL('..', import.meta.url)));

// Cap per-process buffered output so a long or noisy test cannot grow the string
// without bound and exhaust memory.
const MAX_OUTPUT_BYTES = 1024 * 1024;
const MAX_DEFAULT_BATCH_SIZE = 24;

// Track spawned `bun test` children so we can kill them if the runner is
// interrupted, avoiding orphaned in-flight test processes.
const activeChildren = new Set();

function terminateChildren() {
  for (const child of activeChildren) {
    child.kill('SIGKILL');
  }
  activeChildren.clear();
}

for (const signal of ['SIGINT', 'SIGTERM']) {
  process.on(signal, () => {
    terminateChildren();
    process.exit(130);
  });
}

function parseArgs(argv) {
  const options = {
    lane: undefined,
    jobs: availableParallelism(),
    batchSize: undefined,
    timeoutSecs: 300,
    perFile: false,
    singleProcess: false,
  };
  for (let index = 0; index < argv.length; index += 1) {
    const arg = argv[index];
    if (arg === '--jobs') {
      options.jobs = Math.max(1, Number(argv[(index += 1)]) || 1);
    } else if (arg === '--batch-size') {
      options.batchSize = Math.max(1, Number(argv[(index += 1)]) || 1);
    } else if (arg === '--timeout-secs') {
      options.timeoutSecs = Math.max(1, Number(argv[(index += 1)]) || 300);
    } else if (arg === '--per-file') {
      options.perFile = true;
    } else if (arg === '--single-process') {
      options.singleProcess = true;
    } else if (!arg.startsWith('--') && options.lane === undefined) {
      options.lane = arg;
    } else {
      process.stderr.write(`Unknown argument: ${arg}\n`);
      process.exit(1);
    }
  }
  return options;
}

function createBatches(files, batchSize) {
  const batches = [];
  for (let i = 0; i < files.length; i += batchSize) {
    batches.push(files.slice(i, i + batchSize));
  }
  return batches;
}

function runBatch(batchFiles, timeoutSecs) {
  return new Promise((resolvePromise) => {
    const child = spawn('bun', ['test', ...batchFiles.map((file) => `./${file}`)], {
      cwd: repoRoot,
    });
    activeChildren.add(child);
    let output = '';
    let truncated = false;
    let timedOut = false;
    const append = (chunk) => {
      if (truncated) return;
      output += chunk;
      if (output.length > MAX_OUTPUT_BYTES) {
        output = `${output.slice(0, MAX_OUTPUT_BYTES)}\n[output truncated at ${MAX_OUTPUT_BYTES} bytes]\n`;
        truncated = true;
      }
    };
    child.stdout.on('data', append);
    child.stderr.on('data', append);
    const timer = setTimeout(() => {
      timedOut = true;
      child.kill('SIGKILL');
    }, timeoutSecs * 1000);
    child.on('close', (code) => {
      clearTimeout(timer);
      activeChildren.delete(child);
      resolvePromise({ files: batchFiles, code: timedOut ? 124 : (code ?? 1), output, timedOut });
    });
    child.on('error', (error) => {
      clearTimeout(timer);
      activeChildren.delete(child);
      resolvePromise({ files: batchFiles, code: 1, output: String(error), timedOut: false });
    });
  });
}

async function runParallel(files, options) {
  const defaultBatchSize =
    options.lane === 'e2e' || options.jobs === 1
      ? 1
      : Math.min(MAX_DEFAULT_BATCH_SIZE, Math.max(1, Math.ceil(files.length / (options.jobs * 2))));
  const batchSize = options.perFile ? 1 : (options.batchSize ?? defaultBatchSize);
  const batches = createBatches(files, batchSize);
  const failures = [];
  let nextIndex = 0;
  let completedFiles = 0;

  async function worker() {
    while (nextIndex < batches.length) {
      const batch = batches[nextIndex];
      nextIndex += 1;
      const result = await runBatch(batch, options.timeoutSecs * batch.length);
      if (result.code === 0) {
        completedFiles += batch.length;
        continue;
      }
      if (batch.length === 1) {
        completedFiles += 1;
        const file = batch[0];
        failures.push({ file, ...result });
        const reason = result.timedOut ? `timed out after ${options.timeoutSecs}s` : 'failed';
        process.stderr.write(`\n[${completedFiles}/${files.length}] ${file} ${reason}\n`);
        process.stderr.write(result.output);
        continue;
      }
      // Isolate the exact failing file(s) inside the failed batch.
      let isolatedFailureCount = 0;
      for (const file of batch) {
        const single = await runBatch([file], options.timeoutSecs);
        completedFiles += 1;
        if (single.code !== 0) {
          isolatedFailureCount += 1;
          failures.push({ file, ...single });
          const reason = single.timedOut ? `timed out after ${options.timeoutSecs}s` : 'failed';
          process.stderr.write(`\n[${completedFiles}/${files.length}] ${file} ${reason}\n`);
          process.stderr.write(single.output);
        }
      }
      if (isolatedFailureCount === 0) {
        const reason = result.timedOut
          ? `timed out after ${options.timeoutSecs * batch.length}s`
          : 'failed (possible cross-file state leak)';
        failures.push({ file: batch.join(', '), ...result });
        process.stderr.write(`\nBatch ${reason} but passed individually: ${batch.join(', ')}\n`);
        process.stderr.write(result.output);
      }
    }
  }

  await Promise.all(Array.from({ length: Math.min(options.jobs, batches.length) }, worker));

  if (failures.length > 0) {
    process.stderr.write(`\n${failures.length} of ${files.length} test files failed:\n`);
    for (const failure of failures) {
      process.stderr.write(`  ${failure.file}${failure.timedOut ? ' (timeout)' : ''}\n`);
    }
    return 1;
  }
  process.stdout.write(
    `All ${files.length} test files passed (${batches.length} ${batches.length === 1 ? 'batch' : 'batches'}).\n`,
  );
  return 0;
}

function runSingleProcess(files) {
  const result = spawnSync('bun', ['test', ...files.map((file) => `./${file}`)], {
    cwd: repoRoot,
    stdio: 'inherit',
  });
  if (result.error) {
    throw result.error;
  }
  return result.status ?? 1;
}

const options = parseArgs(process.argv.slice(2));

if (!options.lane) {
  process.stderr.write('Missing test lane name\n');
  process.exit(1);
}

let files;
try {
  files = collectLaneFiles(repoRoot, options.lane);
} catch (error) {
  process.stderr.write(`${error instanceof Error ? error.message : error}\n`);
  process.exit(1);
}

if (options.singleProcess) {
  process.exit(runSingleProcess(files));
}

process.exit(await runParallel(files, options));
