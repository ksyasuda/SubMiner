import assert from 'node:assert/strict';
import test from 'node:test';
import { formatKnownWordsSeen } from './session-word-count';

test('known words show a dash unless every session with words has Anki data', () => {
  const unknown = { wordsSeen: 20, knownWordsSeen: 0, knownWordRate: null };
  const empty = { wordsSeen: 0, knownWordsSeen: 0, knownWordRate: null };
  const none = { wordsSeen: 20, knownWordsSeen: 0, knownWordRate: 0 };
  const some = { wordsSeen: 30, knownWordsSeen: 12, knownWordRate: 40 };
  assert.equal(formatKnownWordsSeen(unknown), '—');
  assert.equal(formatKnownWordsSeen(empty), '—');
  assert.equal(formatKnownWordsSeen(none), '0');
  assert.equal(formatKnownWordsSeen(empty, some, some), '24');
  assert.equal(formatKnownWordsSeen(unknown, some), '—');
});
