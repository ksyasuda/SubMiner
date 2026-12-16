import type { BrowserWindow } from 'electron';
import type { SetupChoice, SetupTarget, Templates } from '../../../shared/anki-setup';

export interface SetupWrite {
  deck: string;
  model: string;
  templates: Templates;
  preserve: boolean;
  server: string;
  proxy: boolean;
}

export interface SetupBackend {
  target: SetupTarget;
  test(plan: SetupWrite, fields: SetupChoice['fields']): Promise<void>;
  apply(plan: SetupWrite): Promise<() => Promise<void>>;
}

// Keep revisions, credentials and rollback state inside the hidden extension page.
// A new discovery invalidates the previous session, including after a page reload.
const INSTALL = String.raw`
(async (token, readOnly) => {
  const hd = globalThis.__subminerAnkiOptions;
  const invoke = async (action, params) => {
    const reply = await chrome.runtime.sendMessage({action, params});
    if (!reply || reply.error) throw new Error(reply?.error?.message || 'No response from Yomitan.');
    return reply.result;
  };
  const read = async () => {
    if (hd) {
      const { revision, anki } = await hd.read();
      return { revision, anki };
    }
    const { profileCurrent: index, profiles } = await invoke('optionsGetFull');
    const profile = profiles[index];
    const { anki, dictionaries, general: { language } } = profile.options;
    const { server, enable, cardFormats, apiKey } = anki;
    return { index, name: profile.name, language, dictionaries, anki: { server, enable, cardFormats, apiKey } };
  };
  const before = await read();
  const { anki } = before;
  const index = hd ? 0 : anki.cardFormats.findIndex(f => f.type === 'term' && f.enabled !== false);
  const first = hd ? anki.templates[0] : anki.cardFormats[index];
  if (!first) throw new Error('Create a term card format in dictionary settings and refresh.');
  const previousProxy = (await chrome.storage.local.get('subminerAnkiProxyUrl')).subminerAnkiProxyUrl ?? null;
  const same = (a, b) => a === b || Boolean(a && b && typeof a === 'object' &&
    typeof b === 'object' && Array.isArray(a) === Array.isArray(b) &&
    Object.keys(a).length === Object.keys(b).length &&
    Object.keys(a).every(key => Object.hasOwn(b, key) && same(a[key], b[key])));
  const stale = () => { throw new Error('Dictionary settings changed. Refresh and check the preview again.'); };
  const verify = async expected => {
    if (!same(await read(), expected)) stale();
  };
  const propose = plan => {
    const { deck, model, templates, server, preserve } = plan;
    if (!hd) {
      const cardFormats = [...anki.cardFormats];
      const format = { ...first, deck, model, fields: templates };
      if (preserve) format.name = 'SubMiner ' + model;
      cardFormats.splice(index, preserve ? 0 : 1, format);
      return { ...anki, enable: true, server, cardFormats };
    }
    const fields = Object.fromEntries(globalThis.HDReaderOptions.ANKI_FIELDS.map(key => [
      key, Object.keys(templates).find(name => templates[name].value === '{' + key + '}') ?? '',
    ]));
    const template = { ...first, deck, model, fields, fieldTemplates: templates };
    if (preserve) {
      template.id = crypto.randomUUID();
      template.name = 'SubMiner ' + model;
    }
    const projection = Object.fromEntries(globalThis.HDReaderOptions.ANKI_TEMPLATE_CONFIG_KEYS
      .map(key => [key, template[key]]));
    return { ...anki, ...projection, url: server, templates: [template, ...anki.templates.slice(preserve ? 0 : 1)] };
  };
  const check = async (plan, fields) => {
    if (anki.apiKey && plan.server !== (hd ? anki.url : anki.server)) {
      throw new Error('Check the server and API key in dictionary settings before switching endpoints.');
    }
    if (hd) {
      const { createAnkiGateway, ankiAvailability } = await import('./anki.js');
      const candidate = propose(plan);
      const found = await createAnkiGateway({timeoutMs: 4000}).discover(candidate);
      const errors = ankiAvailability(candidate, found);
      if (errors.length) throw new Error(errors.join(' '));
      if (!same(found.fields, fields)) stale();
    } else {
      const call = async (action, params = {}) => {
        const response = await fetch(plan.server, {
          method: 'POST', credentials: 'omit', signal: AbortSignal.timeout(4000),
          headers: {'Content-Type':'application/json'},
          body: JSON.stringify({action, version: 2, params, ...(anki.apiKey ? {key: anki.apiKey} : {})}),
        });
        if (!response.ok) throw new Error('AnkiConnect returned HTTP ' + response.status + ' for ' + action + '.');
        const result = await response.json().catch(() => {
          throw new Error('Expected JSON from AnkiConnect. Check the server URL and port.');
        });
        if (!Array.isArray(result)) throw new Error(result?.error || 'Expected an AnkiConnect v2 list for ' + action);
        return result;
      };
      const [decks, models, names] = await Promise.all([call('deckNames'), call('modelNames'),
        call('modelFieldNames', { modelName: plan.model })]);
      if (!decks.includes(plan.deck) || !models.includes(plan.model) || !same(names, fields))
        throw new Error('The dictionary endpoint and AnkiConnect disagree about the deck, note type or fields.');
    }
    await verify(before);
  };
  const keys = ['cardFormats', 'server', 'enable'];
  const write = async (current, next) => {
    if (readOnly) throw new Error('The external Yomitan profile is read-only.');
    if (hd) {
      await hd.write(current.revision, next);
    } else {
      const targets = keys.filter(key => !same(current.anki[key], next[key])).map(key => ({
        action: 'set', scope: 'profile', optionsContext: {index: before.index},
        path: 'anki.' + key, value: next[key],
      }));
      if (targets.length) {
        const replies = await invoke('modifySettings', { targets, source: 'subminer' });
        if (replies?.length !== targets.length) throw new Error('Incomplete reply from Yomitan.');
        for (const reply of replies) {
          if (!reply || reply.error) throw new Error(reply?.error?.message || 'Yomitan rejected a setting.');
        }
      }
    }
    const after = await read();
    if (!same(after.anki, next) || after.index !== before.index) throw new Error('Dictionary settings did not match after saving.');
    return after;
  };
  let applied;
  const restore = async () => {
    await verify(applied);
    await write(applied, anki);
    await chrome.storage.local.set({ subminerAnkiProxyUrl: previousProxy });
  };
  globalThis.__subminerAnkiSetup = async (id, action, plan, fields) => {
    if (id !== token) stale();
    if (action === 'restore') return restore();
    if (action === 'test') return check(plan, fields);
    if (action !== 'apply' || readOnly) stale();
    await verify(before);
    const next = propose(plan);
    try {
      applied = await write(before, next);
      await chrome.storage.local.set({ subminerAnkiProxyUrl: plan.proxy ? plan.server : null });
    } catch (error) {
      const current = await read();
      if (!same(current, before)) {
        // Compensate only our own partial writes. Never undo concurrent profile edits.
        const partial = !hd && current.index === before.index && current.name === before.name &&
          keys.every(key => same(current.anki[key], anki[key]) || same(current.anki[key], next[key]));
        if (!partial && !(hd && same(current.anki, next))) stale();
        applied = current;
        await restore();
      }
      throw error;
    }
  };
  let fields = first.fields;
  let yomitanMarkers;
  if (hd) {
    const { resolveAnkiTemplates } = await import('./anki-templates.js');
    fields = first.fieldTemplates ?? resolveAnkiTemplates(first, Object.values(first.fields).filter(Boolean)).templates;
  } else {
    const { getStandardFieldMarkers, getDynamicFieldMarkers } = await import('./js/data/anki-template-util.js');
    const dictionaryInfo = await invoke('getDictionaryInfo');
    const markers = [
      ...getStandardFieldMarkers('term', before.language),
      ...getDynamicFieldMarkers(before.dictionaries, dictionaryInfo),
    ];
    yomitanMarkers = [...new Set(markers.sort())].map(marker => '{' + marker + '}');
  }
  return { backend: hd ? 'Hachidori' : 'Yomitan', readOnly, fields, yomitanMarkers,
    enabled: Boolean(hd) || anki.enable, server: hd ? anki.url : anki.server,
    preventsDuplicates: Boolean(hd) && first.duplicateBehavior === 'prevent',
    name: (hd ? '' : before.name + ' / ') + first.name, deck: first.deck, model: first.model };
})`;

export async function inspectAnkiBackend(
  window: BrowserWindow,
  readOnly: boolean,
): Promise<SetupBackend> {
  const token = crypto.randomUUID();
  const execute = (script: string) => window.webContents.executeJavaScript(script, true);
  const target: SetupTarget = await execute(`${INSTALL}(${JSON.stringify(token)},${readOnly})`);
  const run = async (action: string, plan?: SetupWrite, fields?: string[]) => {
    await execute(
      `globalThis.__subminerAnkiSetup(...${JSON.stringify([token, action, plan, fields])})`,
    );
  };
  return {
    target,
    test: (plan, fields) => run('test', plan, fields),
    async apply(plan) {
      await run('apply', plan);
      return () => run('restore');
    },
  };
}
