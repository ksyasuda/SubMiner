import test from 'node:test';
import assert from 'node:assert/strict';
import { alignSubtitleFileToReferenceSpans } from './alass-align';
import { alignSubtitleOffThread } from './align-worker';
import {
  formatSrtTimestamp,
  parseSubtitleFileContent,
  type SubtitleTimeSpan,
} from './subtitle-lines';

// Deterministic dialogue-like spans (same LCG as alass-align.test.ts).
function rhythm(untilSec: number): SubtitleTimeSpan[] {
  const out: SubtitleTimeSpan[] = [];
  let seed = 7n;
  const mask = (1n << 64n) - 1n;
  let t = 5;
  while (t < untilSec) {
    seed = (seed * 6364136223846793005n + 1442695040888963407n) & mask;
    const len = 0.8 + (Number(seed >> 33n) / Number(1n << 31n)) * 3;
    const gap = 0.4 + (Number((seed >> 13n) & 0xffffn) / 65536) * 4;
    out.push({ start: t, end: t + len });
    t += len + gap;
  }
  return out;
}

function srtShiftedBy(spans: readonly SubtitleTimeSpan[], shiftSec: number): string {
  return spans
    .map(
      (s, i) =>
        `${i + 1}\n${formatSrtTimestamp(s.start + shiftSec)} --> ${formatSrtTimestamp(s.end + shiftSec)}\nline ${i + 1}\n`,
    )
    .join('\n');
}

test('alignSubtitleOffThread returns the same alignment as the in-thread aligner', async () => {
  const reference = rhythm(300);
  const target = parseSubtitleFileContent(srtShiftedBy(reference, 2.5), 'target.srt');

  const offThread = await alignSubtitleOffThread(undefined, target, reference, {});
  assert.deepEqual(offThread, alignSubtitleFileToReferenceSpans(target, reference, {}));
  assert.equal(offThread.offsetMs, -2500);
});

test('aborting alignSubtitleOffThread cancels the in-flight worker and starts a fresh one next', async () => {
  const longReference = rhythm(4500);
  const longTarget = parseSubtitleFileContent(srtShiftedBy(longReference, 4), 'movie.srt');

  const controller = new AbortController();
  const pending = alignSubtitleOffThread(controller.signal, longTarget, longReference, {});
  controller.abort(new Error('media changed'));
  await assert.rejects(pending, /media changed/);

  // The next call starts a fresh worker and aligns normally.
  const shortReference = rhythm(120);
  const shortTarget = parseSubtitleFileContent(srtShiftedBy(shortReference, 4), 'short.srt');
  const after = await alignSubtitleOffThread(undefined, shortTarget, shortReference, {});
  assert.equal(after.offsetMs, -4000);
});
