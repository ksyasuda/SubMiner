import assert from 'node:assert/strict';
import test from 'node:test';
import { createYomitanProfilePolicy } from './yomitan-profile-policy';
import { formatSkippedYomitanWriteAction } from './yomitan-read-only-log';

test('yomitan profile policy trims external profile path and marks read-only mode', () => {
  const calls: string[] = [];
  const policy = createYomitanProfilePolicy({
    externalProfilePath: '  /tmp/gsm-profile  ',
    logInfo: (message) => calls.push(message),
  });

  assert.equal(policy.externalProfilePath, '/tmp/gsm-profile');
  assert.equal(policy.isExternalReadOnlyMode(), true);
  assert.equal(policy.isCharacterDictionaryEnabled(), false);
  assert.equal(
    policy.getCharacterDictionaryDisabledReason(),
    'Character dictionary is disabled while yomitan.externalProfilePath is configured.',
  );

  policy.logSkippedWrite('importYomitanDictionary(sample.zip)');
  assert.deepEqual(calls, [
    '[yomitan] skipping importYomitanDictionary(sample.zip): yomitan.externalProfilePath is configured; external profile mode is read-only',
  ]);
});

test('yomitan profile policy keeps character dictionary enabled without external profile path', () => {
  const policy = createYomitanProfilePolicy({
    externalProfilePath: '   ',
    logInfo: () => undefined,
  });

  assert.equal(policy.externalProfilePath, '');
  assert.equal(policy.isExternalReadOnlyMode(), false);
  assert.equal(policy.isCharacterDictionaryEnabled(), true);
  assert.equal(policy.getCharacterDictionaryDisabledReason(), null);
});

test('formatSkippedYomitanWriteAction redacts paths, titles, and blank values', () => {
  assert.equal(
    formatSkippedYomitanWriteAction('importYomitanDictionary', '/tmp/private/merged.zip'),
    'importYomitanDictionary(merged.zip)',
  );
  assert.equal(
    formatSkippedYomitanWriteAction('deleteYomitanDictionary', 'SubMiner Character Dictionary'),
    'deleteYomitanDictionary(<redacted>)',
  );
  assert.equal(
    formatSkippedYomitanWriteAction('upsertYomitanDictionarySettings', '   '),
    'upsertYomitanDictionarySettings(<redacted>)',
  );
});
