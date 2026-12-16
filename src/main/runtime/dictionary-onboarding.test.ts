import assert from 'node:assert/strict';
import test from 'node:test';
import {
  checkDictionaryLookup,
  type LibraryItem,
  verifyDictionaryLibrary,
} from '../../core/services/tokenizer/dictionary-library';
import { createBackendDeps } from '../../core/services/tokenizer/yomitan-scan-test-harness';
import { createDictionaryOnboarding } from './dictionary-onboarding';
import { renderDictionaryOptions } from './dictionary-onboarding-html';
import type { HachidoriHostStatus } from '../../shared/hachidori-sharing';

const jitendex = { title: 'Jitendex.org [2025-03-10]', enabled: false, terms: 10 };
const jiten = { title: 'Jiten', enabled: true, terms: 0, frequencies: 10 };

test('lookup requires a definition, continues past empty samples, and distinguishes supplementary libraries', async () => {
  const miss = async () => ({ dictionaryEntries: [{ definitions: [{ entries: [] }] }] });
  assert.equal((await checkDictionaryLookup([], miss)).status, 'missing');
  assert.equal((await checkDictionaryLookup([jiten], miss)).status, 'frequency');
  assert.equal(
    (await checkDictionaryLookup([{ title: 'Kanji', enabled: true, terms: 0 }], miss)).status,
    'supplemental',
  );
  assert.equal(
    (await checkDictionaryLookup([{ ...jitendex, enabled: true, importSuccess: false }], miss))
      .status,
    'unavailable',
  );
  assert.equal((await checkDictionaryLookup([jiten, jitendex], miss)).status, 'disabled');
  const custom = [{ title: 'Names', enabled: true, terms: 25 }];
  assert.equal((await checkDictionaryLookup(custom, miss)).status, 'unverified');
  assert.equal((await checkDictionaryLookup(custom, async () => null)).status, 'unavailable');
  const found = await checkDictionaryLookup(custom, async (text) =>
    text === '日本' ? { dictionaryEntries: [{ definitions: [{ entries: ['Japan'] }] }] } : miss(),
  );
  assert.equal(found.status, 'verified');
  assert.match(found.message, /日本/);
});

type Dependencies = Parameters<typeof createDictionaryOnboarding>[0];
function setup(items: LibraryItem[], overrides: Partial<Dependencies>) {
  return createDictionaryOnboarding({
    backend: 'yomitan',
    isReadOnly: () => false,
    getHost: async () => ({ kind: 'local' }),
    readItems: async () => [...items],
    inspect: async () => ({ items, lookup: { status: 'unverified', message: '' } }),
    pickZip: async () => undefined,
    confirmHost: async () => false,
    progress: () => {},
    apply: async () => assert.fail('unexpected write'),
    ...overrides,
  });
}

test('setup discards a successful lookup when the active Yomitan profile changes', async () => {
  let profileCurrent = 0;
  const deps = createBackendDeps({
    dictionaryInfo: [jitendex],
    actions: {
      optionsGetFull: () => ({
        profileCurrent,
        profiles: [true, false].map((enabled) => ({
          options: { dictionaries: [{ name: jitendex.title, enabled }] },
        })),
      }),
      termsFind: () => {
        profileCurrent = 1;
        return { dictionaryEntries: [{ definitions: [{ entries: ['to eat'] }] }] };
      },
    },
  });
  const inspect = () => verifyDictionaryLibrary(deps, { error: assert.fail });
  const onboarding = setup([], { inspect });
  const stale = await onboarding.view();
  assert.equal(stale?.lookup.status, 'unavailable');
  assert.match(stale?.lookup.message ?? '', /Refresh status/);
  assert.equal((await onboarding.view())?.lookup.status, 'disabled');
});

test('incomplete recommendations explain removal and allow retry after removal', async () => {
  const items: LibraryItem[] = [{ ...jitendex, importSuccess: false }];
  let writes = 0;
  const onboarding = setup(items, {
    apply: async () => {
      writes++;
      items.push({ ...jitendex, enabled: true });
    },
  });
  const install = () => onboarding.run({ action: 'install-dictionaries', ids: ['jitendex'] });
  assert.match((await install()) ?? '', /Remove the incomplete entry/);
  assert.equal(writes, 0);
  const view = await onboarding.view();
  assert.ok(view);
  const html = renderDictionaryOptions('yomitan', view, false, true);
  assert.match(html, /Remove the incomplete entry/);
  assert.doesNotMatch(html, /Enable dictionary/);
  items.pop();
  assert.match(renderDictionaryOptions('yomitan', view, false), /Retry Jitendex/);
  assert.equal(await install(), jitendex.title + ' installed.');
  assert.equal(writes, 1);
});

test('JMdict works alone and does not preselect Jitendex on the next visit', async () => {
  const items: LibraryItem[] = [jiten, { title: 'JMnedict [2026-01-01]', enabled: true }];
  const onboarding = setup(items, {
    apply: async (operation) => {
      assert.equal(operation.kind, 'install');
      assert.equal(operation.source.id, 'jmdict');
      items.push({ title: 'JMdict [2026-01-01]', enabled: true, terms: 10 });
    },
  });
  assert.equal(
    await onboarding.run({ action: 'install-dictionaries', ids: ['jmdict'] }),
    'JMdict [2026-01-01] installed.',
  );
  const view = await onboarding.view();
  assert.ok(view);
  const html = renderDictionaryOptions('yomitan', view, false);
  assert.match(html, /value="jmdict" disabled/);
  assert.doesNotMatch(html, /value="jitendex" (checked|disabled)/);
  assert.match(html, /type="submit" disabled/);
});

test('only missing catalogue sources run, each result is verified independently and retry leaves successes alone', async () => {
  const items: LibraryItem[] = [jitendex, { title: 'JMnedict [2024-01-01]', enabled: true }];
  const imports: string[] = [];
  const onboarding = setup(items, {
    apply: async (operation) => {
      assert.equal(operation.kind, 'install');
      imports.push(operation.source.id);
      if (operation.source.id === 'kanjidic')
        items.push({ title: 'KANJIDIC [2025-01-01]', enabled: true });
      if (imports.length === 3) items.push(jiten);
    },
  });
  await onboarding.run({
    action: 'install-dictionaries',
    ids: ['jitendex', 'jmnedict', 'https://example.org/zip', 'jiten', 'jiten', 'kanjidic'],
  });
  assert.deepEqual(imports, ['jiten', 'kanjidic']);
  const view = await onboarding.view();
  assert.ok(view);
  assert.match(renderDictionaryOptions('yomitan', view, false), /Retry Jiten/);
  assert.equal(jitendex.enabled, false);
  await onboarding.run({ action: 'install-dictionaries', ids: ['jiten'] });
  assert.deepEqual(imports, ['jiten', 'kanjidic', 'jiten']);
  assert.equal((await onboarding.view())?.failures.size, 0);
});

test('a fresh Yomitan import is enabled without activating older disabled titles', async () => {
  const items: LibraryItem[] = [{ ...jitendex }];
  const onboarding = setup(items, {
    pickZip: async () => 'names.zip',
    apply: async (operation) => {
      if (operation.kind === 'import') {
        items.push({ title: 'Names', enabled: false, terms: 20 });
        return;
      }
      assert.equal(operation.kind, 'enable');
      assert.equal(operation.title, 'Names');
      items[1]!.enabled = true;
    },
  });
  assert.equal(await onboarding.run({ action: 'import-dictionary' }), 'Names installed.');
  assert.deepEqual(
    items.map((item) => item.enabled),
    [false, true],
  );
});

test('read-only profiles and unavailable or incompatible hosts disallow all mutations', async () => {
  let writes = 0;
  const hosts: HachidoriHostStatus[] = [
    { kind: 'unavailable', message: 'loading' },
    { kind: 'disconnected', address: 'host', message: 'offline' },
    { kind: 'connected', name: 'old', address: 'host', dictionaryCount: 1, capabilities: [] },
  ];
  for (const host of [...hosts, undefined]) {
    const onboarding = setup([jitendex], {
      backend: host ? 'hachidori' : 'yomitan',
      isReadOnly: () => !host,
      getHost: async () => host!,
      pickZip: async () => '/tmp/example.zip',
      confirmHost: async () => true,
      apply: async () => {
        writes++;
      },
    });
    await onboarding.run({ action: 'install-dictionaries', ids: ['jiten'] });
    await onboarding.run({ action: 'import-dictionary' });
    await onboarding.run({ action: 'enable-dictionary', title: jitendex.title });
  }
  assert.equal(writes, 0);
});

test('linked changes require consent to a named destination and are bound to the same host', async () => {
  const items = [{ ...jitendex }];
  const host = { name: 'Library', address: 'host:8771' };
  let consent = false;
  const prompts: string[] = [];
  const onboarding = setup(items, {
    backend: 'hachidori',
    getHost: async () => ({
      kind: 'connected',
      ...host,
      dictionaryCount: 1,
      capabilities: ['linked-import-v1'],
    }),
    confirmHost: async (destination, action) => {
      assert.deepEqual(destination, host);
      prompts.push(action);
      return consent;
    },
    apply: async (operation, destination) => {
      assert.deepEqual(destination, host);
      assert.equal(operation.kind, 'enable');
      items[0]!.enabled = true;
    },
  });
  await onboarding.run({ action: 'enable-dictionary', title: jitendex.title });
  assert.equal(items[0]?.enabled, false);
  consent = true;
  await onboarding.run({ action: 'enable-dictionary', title: jitendex.title });
  assert.equal(items[0]?.enabled, true);
  assert.deepEqual(prompts, ['Enable ' + jitendex.title, 'Enable ' + jitendex.title]);
});
