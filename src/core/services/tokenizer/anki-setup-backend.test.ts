import assert from 'node:assert/strict';
import path from 'node:path';
import test from 'node:test';
import vm from 'node:vm';
import { inspectAnkiBackend, type SetupWrite } from './anki-setup-backend';
import { createDeps } from './yomitan-scan-test-harness';

const plan: SetupWrite = {
  deck: 'Mining',
  model: 'Lapis',
  server: 'http://fake',
  proxy: true,
  preserve: false,
  templates: { Expression: { value: '{expression}', overwriteMode: 'coalesce' } },
};

async function harness(response?: Response) {
  const options = {
    profileCurrent: 1,
    profiles: [
      {
        name: 'Other',
        options: {
          general: { language: 'ja' },
          dictionaries: [],
          anki: { server: 'http://other' },
        },
      },
      {
        name: 'Active',
        options: {
          general: { language: 'ja' },
          dictionaries: [
            { name: 'Fixture Terms', enabled: true },
            { name: 'Fixture Frequency', enabled: true },
            { name: 'Disabled Terms', enabled: false },
          ],
          anki: {
            server: '',
            enable: false,
            cardFormats: [
              { type: 'kanji', deck: 'My Kanji' },
              { type: 'term', deck: '', model: '', name: 'Expression', fields: {} },
              { type: 'term', deck: 'My Reading' },
            ],
          },
        },
      },
    ],
  };
  let rejectEnable = false;
  type Target = { path: string; value: unknown; optionsContext: { index: number } };
  const context = vm.createContext({
    AbortSignal,
    fetch: async () => response?.clone(),
    chrome: {
      storage: { local: { get: async () => ({}), set: async () => {} } },
      runtime: {
        sendMessage: async (message: { action: string; params: { targets: Target[] } }) => {
          if (message.action === 'optionsGetFull') return { result: structuredClone(options) };
          if (message.action === 'getDictionaryInfo') {
            return {
              result: [
                { title: 'Fixture Terms', counts: { terms: { total: 1 } } },
                { title: 'Fixture Frequency', counts: { termMeta: { freq: 1 } } },
                { title: 'Disabled Terms', counts: { terms: { total: 1 } } },
              ],
            };
          }
          assert.equal(message.action, 'modifySettings');
          return {
            result: message.params.targets.map(({ path, value, optionsContext }) => {
              if (rejectEnable && path === 'anki.enable')
                return { error: { message: 'enable failed' } };
              const profile = options.profiles[optionsContext.index]!;
              Object.assign(profile.options.anki, { [path.slice(5)]: structuredClone(value) });
              return { result: true };
            }),
          };
        },
      },
    },
  });
  const deps = createDeps(async (script) =>
    structuredClone(
      await vm.runInContext(script, context, {
        importModuleDynamically: async (specifier) => {
          assert.equal(specifier, './js/data/anki-template-util.js');
          return import(
            path.resolve(
              __dirname,
              '../../../../vendor/subminer-yomitan/ext/js/data/anki-template-util.js',
            )
          );
        },
      }),
    ),
  );
  const backend = await inspectAnkiBackend(deps.getYomitanParserWindow(), false);
  return {
    backend,
    options,
    rejectEnable: () => {
      rejectEnable = true;
    },
  };
}

test('Yomitan applies to the first active term format only and rejects a stale profile', async () => {
  const { backend, options } = await harness();
  const { yomitanMarkers } = backend.target;
  assert.ok(yomitanMarkers);
  assert.ok(yomitanMarkers.includes('{glossary-brief}'));
  assert.ok(yomitanMarkers.includes('{pitch-accent-graphs}'));
  assert.ok(yomitanMarkers.includes('{single-glossary-fixture-terms}'));
  assert.ok(yomitanMarkers.includes('{single-frequency-number-fixture-frequency}'));
  assert.ok(!yomitanMarkers.includes('{single-glossary-disabled-terms}'));
  assert.equal(new Set(yomitanMarkers).size, yomitanMarkers.length);
  const before = structuredClone(options);
  const restore = await backend.apply(plan);
  const expected = structuredClone(before);
  const anki = expected.profiles[1]!.options.anki;
  assert.ok(anki.cardFormats);
  Object.assign(anki, { enable: true, server: plan.server });
  Object.assign(anki.cardFormats[1]!, {
    model: plan.model,
    deck: plan.deck,
    fields: plan.templates,
  });
  assert.deepEqual(options, expected);
  await restore();
  assert.deepEqual(options, before);
  options.profileCurrent = 0;
  await assert.rejects(backend.apply(plan), /changed/);
  assert.deepEqual(options.profiles, before.profiles);
});

test('Yomitan reports the HTTP status before parsing a non-JSON error page', async () => {
  const gateway = await harness(new Response('Bad Gateway', { status: 502 }));
  await assert.rejects(gateway.backend.test(plan, ['Expression']), /HTTP 502/);
  const invalid = await harness(new Response('<html>Wrong service</html>'));
  await assert.rejects(invalid.backend.test(plan, ['Expression']), /Check the server URL and port/);
});

test('a per-target Yomitan error rolls back the successful targets', async () => {
  const h = await harness();
  const before = structuredClone(h.options);
  h.rejectEnable();
  await assert.rejects(h.backend.apply(plan), /enable failed/);
  assert.deepEqual(h.options, before);
});
