import {
  buildSetupPlan,
  families,
  familyFor,
  groupingModes,
  roleNames,
  roles,
  suggestRoles,
  wordFlags,
  type Family,
  type Role,
  type SetupChoice,
  type SetupDiscovery,
  type SetupRequest,
} from '../shared/anki-setup';
import { isWordCardKind, WORD_CARD_KINDS } from '../anki-integration/card-kinds';
import type { ConfigSettingsSaveResult } from '../types/settings';
import { addOption, createElement } from './settings-control-dom';

function text(tag: 'span' | 'p' | 'h2' | 'h3', content: string) {
  const el = createElement(tag);
  el.textContent = content;
  return el;
}

function button(label: string, onClick: () => void, style = 'secondary-button') {
  const el = createElement('button', style);
  el.textContent = label;
  el.onclick = onClick;
  return el;
}

function picker<T extends string>(
  title: string,
  items: readonly T[],
  value: T,
  change: (next: T) => void,
  label: (item: T) => string = (item) => item,
) {
  const row = createElement('label');
  const select = createElement('select', 'config-input');
  for (const item of items) addOption(select, item, label(item));
  select.value = value;
  select.onchange = () => change(items[select.selectedIndex]!);
  row.append(text('span', title), select);
  return row;
}

function group(...children: HTMLElement[]) {
  const row = createElement('div', 'setup-row');
  row.append(...children);
  return row;
}

function setFamily(choice: SetupChoice, family: Family, { values, target }: SetupDiscovery) {
  choice.family = family;
  const prefix = 'ankiConnect.is' + family;
  const active = values[prefix + '.enabled'] === true;
  choice.grouping =
    groupingModes.find((mode) => active && values[prefix + '.fieldGrouping'] === mode) ??
    'disabled';
  choice.deleteDuplicate =
    choice.model === target.model &&
    choice.grouping === 'auto' &&
    values[prefix + '.deleteDuplicateInAuto'] === true;
}

export function openAnkiSetup(
  onApplied: (saved: ConfigSettingsSaveResult, choice: SetupChoice) => void,
) {
  const api = window.configSettingsAPI;
  const dialog = createElement('dialog', 'anki-setup');
  dialog.setAttribute('aria-label', 'Anki Setup Assistant');
  const header = group(
    text('h2', 'Anki Setup Assistant'),
    button('Close', () => dialog.close()),
  );
  const body = createElement('div', 'setup-body');
  const status = text('p', '');
  status.setAttribute('role', 'status');
  const refresh = button('Refresh', () => void discover());
  const test = button('Test setup', () => void submit('test'));
  const apply = button('Apply', () => void submit('apply'), 'primary-button');
  const footer = group(status, refresh, test, apply);
  const connection = createElement('div');
  const options = createElement('div');
  const preview = createElement('div');
  const summary = text('p', '');
  const help = text(
    'p',
    'In Anki, use Tools → Add-ons → Get Add-ons with code 2055492159. Restart Anki and leave it open.',
  );
  const guides = group();
  for (const link of ['Anki', 'AnkiConnect', 'Lapis', 'Kiku', 'Senren'] as const) {
    guides.append(button(link + ' ↗', () => void request({ action: 'open', link }), 'setup-link'));
  }
  body.append(
    help,
    guides,
    text(
      'p',
      'New to mining? Start with Lapis. Kiku adds duplicate grouping. Import the example deck with File → Import in Anki, then Refresh.',
    ),
    connection,
    options,
    summary,
    preview,
  );
  dialog.append(header, body, footer);
  document.body.append(dialog);
  dialog.onclose = () => dialog.remove();
  dialog.showModal();

  let data: SetupDiscovery;
  let choice: SetupChoice;
  let busy = false;
  let valid = false;
  let applying = false;
  dialog.oncancel = (event) => {
    if (applying) event.preventDefault();
  };

  function report(message: string, error = false) {
    status.textContent = message;
    status.className = error ? 'error' : '';
  }

  function lock(value: boolean) {
    busy = value;
    body.inert = busy;
    header.inert = applying;
    refresh.disabled = busy;
    test.disabled = busy || !valid;
    apply.disabled = test.disabled || data?.target.readOnly;
  }

  async function request(input: SetupRequest) {
    try {
      const result = await api.ankiSetup(input);
      if (result.ok) return result;
      report(result.error, true);
    } catch (error) {
      report(String(error), true);
    }
  }

  async function discover() {
    valid = false;
    lock(true);
    connection.replaceChildren();
    options.replaceChildren();
    preview.replaceChildren();
    summary.textContent = '';
    report('Checking AnkiConnect and dictionary settings…');
    const result = await request({ action: 'discover' });
    if (!result?.discovery) {
      lock(false);
      return;
    }
    data = result.discovery;
    const { target, models, values, decks, server, proxy } = data;
    const deck =
      decks.find((d) => d === values['ankiConnect.deck']) ??
      decks.find((d) => d === target.deck) ??
      '';
    const active = families.find((f) => values['ankiConnect.is' + f + '.enabled'] === true);
    const model =
      models.find((m) => m === target.model) ??
      models.find(
        (m) => active === 'Lapis' && m === values['ankiConnect.isLapis.sentenceCardModel'],
      ) ??
      models.find((m) => familyFor(m) === (active ?? 'Lapis')) ??
      '';
    choice = {
      token: data.token,
      deck,
      model,
      family: 'Custom',
      kind: 'none',
      grouping: 'disabled',
      deleteDuplicate: false,
      mapping: [],
      fields: [],
    };
    connection.append(
      text('h3', 'AnkiConnect connected · ' + values['ankiConnect.url']),
      text(
        'p',
        target.backend +
          ' · ' +
          target.name +
          ' · ' +
          (target.model || 'No note type') +
          ' → ' +
          (proxy ? 'Proxy ' : 'Direct ') +
          server,
      ),
    );
    if (data.deferredProxy)
      connection.append(
        text(
          'p',
          'The proxy starts with playback. This check uses its upstream. Test again with a video open to verify the proxy.',
        ),
      );
    if (target.server !== server)
      connection.append(
        text(
          'p',
          'Apply changes the dictionary server from ' +
            (target.server || 'unset') +
            ' to ' +
            server +
            '.',
        ),
      );
    if (target.readOnly)
      connection.append(
        text(
          'p',
          'External Yomitan is read-only. Use this preview to configure it manually or switch to the bundled profile and restart.',
        ),
      );
    if (values['ankiConnect.behavior.autoUpdateNewCards'] === false)
      connection.append(
        text('p', 'Automatic filling is off. SubMiner fields require a manual update.'),
      );
    if (!models.some((m) => familyFor(m) === 'Lapis'))
      connection.append(
        text(
          'p',
          'Lapis is missing. Use the Lapis link above to import it, or choose an installed note type.',
        ),
      );
    await loadFields(model);
  }

  async function loadFields(model: string) {
    valid = false;
    lock(true);
    choice.model = model;
    choice.fields = [];
    choice.mapping = [];
    const family = familyFor(model);
    const current =
      model === data.target.model && family === 'Custom'
        ? families.find((f) => data.values['ankiConnect.is' + f + '.enabled'] === true)
        : undefined;
    setFamily(choice, current ?? family, data);
    report('Reading note fields…');
    try {
      if (!model) {
        report('Choose an installed note type or import one and Refresh.');
        return;
      }
      const result = await api.getAnkiModelFieldNames(model);
      if (!result.ok || !result.values.length) {
        report(result.error || 'No fields found. Check Anki and refresh.', true);
        return;
      }
      choice.fields = result.values;
      choice.mapping = suggestRoles(result.values, model, data);
      const kind = data.values['ankiConnect.lapisKiku.wordCardKind'];
      if (isWordCardKind(kind)) {
        const flag = wordFlags[kind];
        choice.kind = result.values.includes(flag) ? kind : 'none';
      }
      report('Test checks the connection and fields without saving or creating a note.');
    } catch (error) {
      report(String(error), true);
    } finally {
      renderOptions();
      renderPreview();
      lock(false);
    }
  }

  function renderOptions() {
    const { decks, models } = data;
    const { model, deck, family, kind, grouping } = choice;
    options.replaceChildren(
      group(
        picker(
          'Deck',
          ['', ...decks],
          deck,
          (next) => {
            choice.deck = next;
            renderPreview();
          },
          (name) => name || 'Choose a deck',
        ),
        picker(
          'Note type',
          ['', ...models],
          model,
          (next) => void loadFields(next),
          (name) => name || 'Choose a note type',
        ),
        picker('SubMiner features', families, family, (next) => {
          setFamily(choice, next, data);
          renderOptions();
          renderPreview();
        }),
      ),
    );
    if (!decks.length) options.append(text('p', 'Create a deck in Anki, then Refresh.'));
    if (!model) return;
    const modes = group();
    if (family === 'Lapis' || family === 'Kiku') {
      modes.append(
        picker('Word card mode', WORD_CARD_KINDS, kind, (next) => {
          choice.kind = next;
          renderPreview();
        }),
      );
    }
    if (family === 'Kiku' || family === 'Senren') {
      modes.append(
        picker('Duplicate field grouping', groupingModes, grouping, (next) => {
          choice.grouping = next;
          choice.deleteDuplicate = false;
          renderOptions();
          renderPreview();
        }),
      );
    }
    options.append(modes);
    if (family === 'Kiku' || family === 'Senren') {
      options.append(
        text(
          'p',
          'Disabled skips duplicate checks. Manual lets you review both cards. Auto merges new examples into the existing card.',
        ),
      );
      if (grouping === 'auto') {
        const checkbox = createElement('input');
        checkbox.type = 'checkbox';
        checkbox.checked = choice.deleteDuplicate;
        checkbox.onchange = () => {
          choice.deleteDuplicate = checkbox.checked;
          renderPreview();
        };
        const label = createElement('label', 'setup-delete');
        label.append(
          checkbox,
          ' Delete the new duplicate after automatic merging. Leave unchecked to keep both notes.',
        );
        options.append(label);
      }
    }
  }

  function renderPreview() {
    const { target } = data;
    const { fields, model, mapping } = choice;
    preview.replaceChildren();
    summary.textContent = '';
    valid = false;
    if (!fields.length) return;
    if (!busy) report('Review the preview, then test or apply.');
    preview.append(text('h3', 'Field preview'));
    for (const [i, name] of fields.entries()) {
      const old = model === target.model ? target.fields[name] : undefined;
      const role = mapping[i]!;
      const marker = role === 'keep' ? old?.value : roles[role][1];
      const flag =
        (choice.family === 'Lapis' || choice.family === 'Kiku') &&
        choice.kind !== 'none' &&
        Object.values(wordFlags).includes(name);
      const source = flag
        ? 'SubMiner · ' + (name === wordFlags[choice.kind] ? 'set' : 'clear')
        : role === 'sentence'
          ? target.backend + ' + SubMiner'
          : marker
            ? target.backend + ' ' + marker
            : role !== 'blank' && role !== 'keep'
              ? 'SubMiner'
              : name === 'SentenceFurigana' && mapping.includes('sentence')
                ? 'SubMiner when the subtitle changes'
                : 'Unused';
      const select = picker(
        name,
        roleNames.filter((r) => r !== 'keep' || old),
        role,
        (next: Role) => {
          choice.mapping[i] = next;
          renderPreview();
          preview.querySelectorAll('select')[i]?.focus({ preventScroll: true });
        },
        (item) => roles[item][0],
      );
      preview.append(group(select, text('span', source)));
    }
    try {
      if (!choice.deck) throw new Error('Choose a deck in Anki or create one and refresh.');
      const { preserve } = buildSetupPlan(choice, target);
      summary.textContent =
        (preserve
          ? 'Keeps the previous format and adds a new one first. '
          : 'Updates ' + target.name + '. ') +
        'Apply saves SubMiner settings and ' +
        (target.backend === 'Yomitan'
          ? 'enables Anki in Yomitan'
          : 'updates the local Hachidori template') +
        (choice.family === 'Lapis' ? '. Sentence cards will use ' + model : '') +
        '.';
      const missing = [];
      if (!mapping.includes('audio') && data.values['ankiConnect.media.generateAudio'] === true)
        missing.push('sentence audio');
      if (!mapping.includes('image') && data.values['ankiConnect.media.generateImage'] === true)
        missing.push('screenshots');
      if (missing.length) {
        summary.textContent +=
          ' To avoid missing media warnings, map ' +
          missing.join(' and ') +
          ' or turn off generation in Mining & Anki.';
      }
      valid = true;
    } catch (error) {
      report(error instanceof Error ? error.message : String(error), true);
    }
    lock(busy);
  }

  async function submit(action: 'test' | 'apply') {
    applying = action === 'apply';
    lock(true);
    report(applying ? 'Checking and applying…' : 'Testing without writing…');
    const result = await request({ action, choice });
    if (result?.saved) {
      dialog.close();
      onApplied(result.saved, choice);
    } else if (result?.ok) {
      report(
        data.deferredProxy
          ? 'Upstream passed. Test the proxy during playback. Nothing was saved.'
          : 'Passed. AnkiConnect and ' +
              data.target.backend +
              ' agree on the deck, note type and fields. Nothing was saved.',
      );
    }
    applying = false;
    lock(false);
  }

  void discover();
}
