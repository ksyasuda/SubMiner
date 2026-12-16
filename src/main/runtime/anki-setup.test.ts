import assert from 'node:assert/strict';
import test from 'node:test';
import { DEFAULT_CONFIG, deepCloneConfig } from '../../config';
import { applyConfigSettingsPatchToContent } from '../../config/settings/jsonc-edit';
import { buildSetupPlan, familyFor, suggestRoles, type SetupChoice } from '../../shared/anki-setup';
import type { ConfigSettingsPatch } from '../../types/settings';
import { createAnkiSetupHandler } from './anki-setup';

async function fixture(running = true) {
  const config = deepCloneConfig(DEFAULT_CONFIG);
  const fields = [
    'Expression',
    'ExpressionAudio',
    'Sentence',
    'SentenceAudio',
    'Glossary',
    'Picture',
    'IsClickCard',
    'Extra',
  ];
  let file = '{"unrelated":true}';
  const writes: string[] = [];
  const endpoints: string[] = [];
  let failSave: 'before' | 'after' | undefined;
  let changeDuringApply = false;
  let failure = '';
  const setup = createAnkiSetupHandler({
    getConfig: () => config,
    integrationRunning: () => running,
    getSnapshot: () => ({ values: {}, configPath: '', fields: [], warnings: [] }),
    readConfigFile: () => file,
    openExternal: async () => assert.fail('unexpected link'),
    client: () => ({
      invoke: async (action) => {
        if (action === 'modelNames') return ['Kiku 2'];
        if (action === 'deckNames') return ['Mining'];
        if (action === 'modelFieldNames') return fields;
        assert.fail('unexpected action ' + action);
      },
    }),
    inspect: async () => ({
      target: {
        backend: 'Yomitan',
        name: 'Expression',
        server: '',
        deck: '',
        model: 'Kiku 2',
        enabled: false,
        readOnly: false,
        yomitanMarkers: ['{glossary-brief}', '{glossary}', '{screenshot}'],
        fields: { Extra: { value: 'custom {reading}', overwriteMode: 'append' } },
      },
      test: async (plan) => {
        endpoints.push(plan.server);
        if (failure) throw new Error(failure);
      },
      apply: async (plan) => {
        endpoints.push(plan.server);
        writes.push('backend');
        if (changeDuringApply) file = '{"external":true}';
        return async () => {
          writes.push('restore');
        };
      },
    }),
    savePatch: (patch: ConfigSettingsPatch) => {
      writes.push('config');
      const result = applyConfigSettingsPatchToContent({
        content: file,
        operations: patch.operations,
        previousWarnings: [],
      });
      if (result.ok && failSave !== 'before') file = result.content;
      if (failSave === 'after') throw new Error('Runtime update failed.');
      return { ok: result.ok && !failSave, hotReloadFields: [], restartRequiredFields: [] };
    },
  });
  const result = await setup({ action: 'discover' });
  assert.ok(result.ok && result.discovery);
  const data = result.discovery;
  const choice: SetupChoice = {
    token: data.token,
    fields: [...fields],
    model: 'Kiku 2',
    deck: 'Mining',
    family: 'Kiku',
    kind: 'click',
    grouping: 'auto',
    deleteDuplicate: false,
    mapping: suggestRoles(fields, 'Kiku 2', data),
  };
  return {
    setup,
    choice,
    data,
    writes,
    fields,
    endpoints,
    file: () => JSON.parse(file),
    failSave: (stage: 'before' | 'after') => {
      failSave = stage;
    },
    failTest: () => {
      failure = 'unreachable';
    },
    changeFileDuringApply: () => {
      changeDuringApply = true;
    },
    changeFile: () => {
      file = '{}';
    },
  };
}

test('test is read only and apply assigns distinct audio fields and opts out of automatic deletion', async () => {
  const h = await fixture();
  const plan = buildSetupPlan(h.choice, h.data.target);
  assert.equal(plan.templates.ExpressionAudio?.value, '{audio}');
  assert.equal(plan.templates.SentenceAudio?.value, '');
  assert.equal(plan.templates.IsClickCard?.value, 'x');
  assert.deepEqual(plan.templates.Extra, h.data.target.fields.Extra);
  assert.equal(plan.preserve, false);
  assert.deepEqual(await h.setup({ action: 'test', choice: h.choice }), { ok: true });
  assert.deepEqual(h.writes, []);
  assert.equal((await h.setup({ action: 'apply', choice: h.choice })).ok, true);
  const { ankiConnect, unrelated } = h.file();
  assert.equal(unrelated, true);
  assert.equal(ankiConnect.fields.audio, 'SentenceAudio');
  assert.equal(ankiConnect.fields.wordAudio, 'ExpressionAudio');
  assert.equal(ankiConnect.isKiku.enabled, true);
  assert.equal(ankiConnect.isKiku.deleteDuplicateInAuto, false);
  assert.equal(ankiConnect.lapisKiku.wordCardKind, 'click');
  assert.equal(ankiConnect.isSenren.enabled, false);
});

test('word card mode overrides only the managed flags and restores manual mappings when disabled', async () => {
  const { choice, data } = await fixture();
  const target = data.target;
  target.backend = 'Hachidori';
  choice.fields.push('IsWordAndSentenceCard', 'IsSentenceCard', 'IsAudioCard');
  target.fields.IsWordAndSentenceCard = { value: 'x', overwriteMode: 'coalesce' };
  choice.mapping = suggestRoles(choice.fields, choice.model, data);
  const plan = buildSetupPlan(choice, target);
  assert.equal(plan.preserve, false);
  assert.equal(plan.templates.IsWordAndSentenceCard?.value, '');
  assert.equal(plan.templates.IsClickCard?.value, 'x');
  assert.equal(plan.templates.IsSentenceCard?.value, '');
  assert.equal(plan.templates.IsAudioCard?.value, '');

  target.fields.IsAudioCard = { value: 'custom flag', overwriteMode: 'append' };
  choice.mapping = suggestRoles(choice.fields, choice.model, data);
  const managed = buildSetupPlan({ ...choice, kind: 'sentence' }, target);
  assert.equal(managed.preserve, true);
  assert.equal(managed.templates.IsAudioCard?.value, '');
  assert.equal(managed.templates.IsSentenceCard?.value, 'x');
  const manual = buildSetupPlan({ ...choice, kind: 'none' }, target);
  assert.equal(manual.preserve, false);
  assert.deepEqual(manual.templates.IsAudioCard, target.fields.IsAudioCard);
  assert.equal(manual.templates.IsWordAndSentenceCard?.value, 'x');
  assert.equal(manual.templates.IsClickCard?.value, '');
});

test('Yomitan marker choices save exactly and use the list from discovery', async () => {
  const h = await fixture();
  const glossary = h.fields.indexOf('Glossary');
  h.choice.mapping[glossary] = '{unknown-marker}';
  assert.equal((await h.setup({ action: 'test', choice: h.choice })).ok, false);
  h.choice.mapping[glossary] = '{glossary-brief}';
  const target = h.data.target;
  const plan = buildSetupPlan(h.choice, target);
  assert.equal(plan.templates.Glossary?.value, '{glossary-brief}');
  assert.throws(
    () => buildSetupPlan(h.choice, { ...target, backend: 'Hachidori' }),
    /Invalid Anki setup choices/,
  );
  target.fields = plan.templates;
  assert.equal(suggestRoles(h.fields, h.choice.model, h.data)[glossary], '{glossary-brief}');
  assert.deepEqual(await h.setup({ action: 'test', choice: h.choice }), { ok: true });
  assert.deepEqual(h.writes, []);
});

test('a configured sentence recording takes precedence over the generic Audio alias', async () => {
  const { data } = await fixture();
  data.values['ankiConnect.fields.audio'] = 'Audio';
  assert.deepEqual(suggestRoles(['Front', 'Audio', 'Back'], 'Custom', data), [
    'word',
    'audio',
    'glossary',
  ]);
});

test('Senren maps its definition and glossary separately, including on a fresh template', async () => {
  const { data } = await fixture();
  assert.deepEqual(suggestRoles(['word', 'definition', 'glossary'], 'Senren 5.1.0', data), [
    'word',
    'mainDefinition',
    'glossary',
  ]);
  assert.deepEqual(suggestRoles(['word', 'definition'], 'Custom', data), ['word', 'glossary']);
});

test('bundled presets update in place and clear stale readings without overwriting custom formats', async () => {
  const { data, choice } = await fixture();
  const fields = ['Expression', 'Picture', 'MiscInfo', 'Sentence', 'SentenceFurigana'];
  const target = data.target;
  target.fields = {
    Expression: { value: '{expression}', overwriteMode: 'coalesce' },
    Picture: { value: '{screenshot}', overwriteMode: 'coalesce' },
    MiscInfo: { value: '{document-title}', overwriteMode: 'coalesce' },
    Sentence: {
      value: '{cloze-prefix}<b>{cloze-body}</b>{cloze-suffix}',
      overwriteMode: 'coalesce',
    },
    SentenceFurigana: { value: '{sentence-furigana-plain}', overwriteMode: 'coalesce' },
  };
  const mapping = suggestRoles(fields, choice.model, data);
  assert.deepEqual(mapping, ['word', 'image', 'miscInfo', 'sentence', 'blank']);
  const plan = buildSetupPlan({ ...choice, fields, mapping, kind: 'none' }, target);
  assert.equal(plan.preserve, false);
  assert.equal(plan.templates.SentenceFurigana?.value, '');
  target.fields.Picture = { value: '<section>{screenshot}</section>', overwriteMode: 'append' };
  assert.equal(suggestRoles(fields, choice.model, data)[1], 'keep');
  assert.equal(buildSetupPlan({ ...choice, fields, mapping, kind: 'none' }, target).preserve, true);
});

test('the word field can keep a custom expression template', async () => {
  const { choice, data } = await fixture();
  const custom = { value: '<b>{expression}</b>', overwriteMode: 'append' };
  data.target.fields.Expression = custom;
  choice.mapping = suggestRoles(choice.fields, choice.model, data);
  const plan = buildSetupPlan(choice, data.target);
  assert.deepEqual(plan.templates.Expression, custom);
  assert.deepEqual(
    plan.patch.operations.find((op) => op.path === 'ankiConnect.fields.word'),
    {
      op: 'set',
      path: 'ankiConnect.fields.word',
      value: 'Expression',
    },
  );
  assert.equal(plan.preserve, false);
});

test('unavailable proxy, changed config, read-only profile and stale non-first field all block writes', async () => {
  for (const change of ['proxy', 'config', 'profile', 'fields', 'deck', 'mapping']) {
    const h = await fixture();
    if (change === 'proxy') h.failTest();
    if (change === 'config') h.changeFile();
    if (change === 'profile') h.data.target.readOnly = true;
    if (change === 'fields') h.fields.pop();
    if (change === 'deck') h.choice.deck = 'Missing';
    if (change === 'mapping') h.choice.mapping[3] = 'wordAudio';
    assert.equal((await h.setup({ action: 'apply', choice: h.choice })).ok, false, change);
    assert.deepEqual(h.writes, [], change);
  }
});

test('failed config save restores the dictionary and invalidates the preview', async () => {
  const h = await fixture();
  h.failSave('before');
  const request = { action: 'apply', choice: h.choice } as const;
  const failed = await h.setup(request);
  assert.ok(!failed.ok && failed.refreshRequired);
  const stale = await h.setup({ action: 'test', choice: h.choice });
  assert.ok(!stale.ok && stale.refreshRequired);
  assert.deepEqual(h.writes, ['backend', 'config', 'restore']);
});

test('a config edit during dictionary apply is preserved and rolls back the dictionary', async () => {
  const h = await fixture();
  h.changeFileDuringApply();
  const result = await h.setup({ action: 'apply', choice: h.choice });
  assert.ok(!result.ok);
  assert.match(result.error, /Config changed.*Restored dictionary settings/);
  assert.deepEqual(h.file(), { external: true });
  assert.deepEqual(h.writes, ['backend', 'restore']);
});

test('an error after the config write keeps the matching dictionary settings', async () => {
  const h = await fixture();
  h.failSave('after');
  const result = await h.setup({ action: 'apply', choice: h.choice });
  assert.ok(!result.ok);
  assert.match(result.error, /Runtime update failed.*Config was saved/);
  assert.equal(h.file().ankiConnect.deck, h.choice.deck);
  assert.deepEqual(h.writes, ['backend', 'config']);
});

test('Senren and custom models use actual installed field names and preserve the old format', async () => {
  const { data, choice } = await fixture();
  for (const [model, fields] of [
    [
      'Senren 5',
      ['word', 'reading', 'glossary', 'sentence', 'wordAudio', 'sentenceAudio', 'picture'],
    ],
    ['Kikuchi', ['Front', 'Kana', 'Back', 'Context', 'Pronunciation', 'ExampleAudio', 'Image']],
  ] as const) {
    const mapping = suggestRoles([...fields], model, data);
    assert.deepEqual(mapping, [
      'word',
      'reading',
      'glossary',
      'sentence',
      'wordAudio',
      'audio',
      'image',
    ]);
    const family = familyFor(model);
    const plan = buildSetupPlan(
      { ...choice, family, fields: [...fields], model, mapping, grouping: 'manual' },
      data.target,
    );
    assert.equal(plan.preserve, true);
    assert.equal(
      plan.patch.operations.some((op) => op.path.endsWith('deleteDuplicateInAuto')),
      false,
    );
    assert.equal(
      plan.patch.operations.some((op) => op.path === 'ankiConnect.isSenren.fieldGrouping'),
      model === 'Senren 5',
    );
  }
});

test('standalone Settings checks the upstream but saves the configured proxy', async () => {
  const h = await fixture(false);
  assert.equal(h.data.deferredProxy, true);
  assert.equal((await h.setup({ action: 'apply', choice: h.choice })).ok, true);
  assert.deepEqual(h.endpoints, [DEFAULT_CONFIG.ankiConnect.proxy.upstreamUrl, h.data.server]);
});
