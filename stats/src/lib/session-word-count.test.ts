import assert from 'node:assert/strict';
import test from 'node:test';
import { formatKnownWordRate } from './session-word-count';

test('the known rate shows a dash unless every session with words has Anki data', () => {
  const unknown = { wordsSeen: 20, knownWordsSeen: 0, knownWordRate: null };
  const empty = { wordsSeen: 0, knownWordsSeen: 0, knownWordRate: null };
  const none = { wordsSeen: 20, knownWordsSeen: 0, knownWordRate: 0 };
  const some = { wordsSeen: 30, knownWordsSeen: 12, knownWordRate: 40 };
  assert.equal(formatKnownWordRate(unknown), '—');
  assert.equal(formatKnownWordRate(empty), '—');
  assert.equal(formatKnownWordRate(none), '0%');
  // Weighted by words seen: 12 of 50.
  assert.equal(formatKnownWordRate(empty, none, some), '24%');
  assert.equal(formatKnownWordRate(unknown, some), '—');
});
