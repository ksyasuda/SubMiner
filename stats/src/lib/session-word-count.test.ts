import assert from 'node:assert/strict';
import test from 'node:test';
import { formatKnownWordsSeen } from './session-word-count';

test('known words show a dash only when there is no Anki data', () => {
  const unknown = { knownWordsSeen: 0, knownWordRate: null };
  const none = { knownWordsSeen: 0, knownWordRate: 0 };
  const some = { knownWordsSeen: 12, knownWordRate: 40 };
  assert.equal(formatKnownWordsSeen(unknown), '—');
  assert.equal(formatKnownWordsSeen(none), '0');
  assert.equal(formatKnownWordsSeen(unknown, some, some), '24');
});
