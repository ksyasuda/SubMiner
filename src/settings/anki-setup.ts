import {
  additionalYomitanMarkers,
  buildSetupPlan,
  families,
  familyFor,
  groupingModes,
  isSetupRole,
  resolveSetupMappings,
  roleNames,
  roles,
  suggestRoles,
  wordFlags,
  type Family,
  type FieldMapping,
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
  items: readonly (T | { label: string; items: readonly T[] })[],
  value: T,
  change: (next: T) => void,
  label: (item: T) => string = (item) => item,
) {
  const row = createElement('label');
  const select = createElement('select', 'config-input');
  const choices: T[] = [];
  for (const item of items) {
    if (typeof item === 'string') {
      addOption(select, item, label(item));
      choices.push(item);
      continue;
    }
    const group = createElement('optgroup');
    group.label = item.label;
    for (const option of item.items) addOption(group, option, label(option));
    choices.push(...item.items);
    select.append(group);
  }
  select.value = value;
  select.onchange = () => change(choices[select.selectedIndex]!);
  row.append(text('span', title), select);
  return row;
}

// The dictionary stores {sentence}, but SubMiner supplies the subtitle from playback.
const dictionaryRoles = roleNames.filter((role) => role !== 'sentence' && roles[role][1]);
const subMinerRoles: Role[] = ['sentence', 'audio', 'image', 'miscInfo'];

function mappingOptionLabel(mapping: FieldMapping) {
  if (!isSetupRole(mapping)) return mapping;
  switch (mapping) {
    case 'sentence':
      return 'Sentence';
    case 'audio':
      return 'Sentence Audio';
    case 'image':
      return 'Picture';
    case 'keep':
      return 'Keep existing template';
    default:
      return roles[mapping][1] || roles[mapping][0];
  }
}

function group(...children: HTMLElement[]) {
  const row = createElement('div', 'setup-row');
  row.append(...children);
  return row;
}

function disclosure(label: string, style: string) {
  const section = createElement('details', style);
  const title = createElement('summary');
  title.textContent = label;
  section.append(title);
  return section;
}

const groupingLabels = {
  disabled: 'Off',
  manual: 'Review before merging',
  auto: 'Merge automatically',
};

const cardKindLabels = {
  'word-and-sentence': 'Word and sentence',
  click: 'Click to reveal',
  sentence: 'Sentence',
  audio: 'Audio',
  none: 'Leave card type unchanged',
};

function noteTypeLabel(model: string) {
  if (!model) return 'Choose a note type';
  const family = familyFor(model);
  if (family === 'Lapis') return model + ' (recommended)';
  if (family === 'Kiku') return model + ' (duplicate grouping)';
  return model;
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
  const summary = createElement('div');
  const mappings = disclosure('Customize field mappings', 'setup-mappings');
  mappings.append(preview);
  const advanced = disclosure('Advanced options', 'setup-advanced');
  const controls = createElement('div');
  advanced.append(controls);
  const instructions = disclosure('Install Anki or add a note type', 'setup-help');
  const help = text(
    'p',
    'In Anki, use Tools → Add-ons → Get Add-ons with code 2055492159. Restart Anki and leave it open.',
  );
  const guides = group();
  for (const link of ['Anki', 'AnkiConnect', 'Lapis', 'Kiku', 'Senren'] as const) {
    guides.append(button(link + ' ↗', () => void request({ action: 'open', link }), 'setup-link'));
  }
  instructions.append(
    help,
    guides,
    text(
      'p',
      'To add a new note type, download its example deck. In Anki, choose File → Import, then return here and click Refresh.',
    ),
  );
  body.append(connection, instructions, options, summary, mappings, advanced);
  dialog.append(header, body, footer);
  document.body.append(dialog);
  dialog.onclose = () => dialog.remove();
  dialog.showModal();

  let data: SetupDiscovery;
  let choice: SetupChoice;
  let busy = false;
  let valid = false;
  let applying = false;
  let refreshRequired = false;
  dialog.oncancel = (event) => {
    if (applying) event.preventDefault();
  };

  function report(message: string, error = false) {
    status.textContent = message;
    status.className = error ? 'error' : '';
  }

  function lock(value: boolean) {
    busy = value;
    body.inert = busy || refreshRequired;
    header.inert = applying;
    refresh.disabled = busy;
    test.disabled = busy || refreshRequired || !valid;
    apply.disabled = test.disabled || data?.target.readOnly;
  }

  async function request(input: SetupRequest) {
    try {
      const result = await api.ankiSetup(input);
      if (result.ok) return result;
      if (result.refreshRequired) refreshRequired = true;
      report(result.error, true);
    } catch (error) {
      if (input.action === 'apply') refreshRequired = true;
      report(String(error), true);
    }
  }

  async function discover() {
    valid = false;
    refreshRequired = false;
    lock(true);
    connection.replaceChildren();
    mappings.hidden = advanced.hidden = true;
    instructions.open = false;
    options.replaceChildren();
    preview.replaceChildren();
    summary.textContent = '';
    report('Checking AnkiConnect and dictionary settings…');
    const result = await request({ action: 'discover' });
    if (!result?.discovery) {
      instructions.open = true;
      lock(false);
      return;
    }
    data = result.discovery;
    const { target, models, values, decks, server } = data;
    const deck =
      decks.find((d) => d === values['ankiConnect.deck']) ??
      decks.find(
        (d) => d === target.deck && !(target.backend === 'Hachidori' && d === 'Default'),
      ) ??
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
    connection.append(text('h3', 'Anki connected · ' + target.backend));
    if (data.deferredProxy)
      connection.append(
        text(
          'p',
          'The proxy starts with playback. This check uses its upstream. Test again with a video open to verify the proxy.',
        ),
      );
    if (!target.readOnly && target.server !== server)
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
    if (!model) {
      instructions.open = true;
      connection.append(
        text(
          'p',
          'Choose your existing note type. If you’re starting from scratch, we recommend Lapis. Kiku can group duplicate cards.',
        ),
      );
    }
    await loadFields(model);
  }

  async function loadFields(model: string) {
    valid = false;
    lock(true);
    choice.model = model;
    choice.kind = 'none';
    choice.fields = [];
    choice.mapping = [];
    const family = familyFor(model);
    mappings.open = advanced.open = family === 'Custom';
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
      report('Test setup checks the connection and fields without creating a note.');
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
    const destination = group(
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
      picker('Note type', ['', ...models], model, (next) => void loadFields(next), noteTypeLabel),
    );
    destination.classList.add('setup-destination');
    options.replaceChildren(destination);
    if (!decks.length) options.append(text('p', 'Create a deck in Anki, then Refresh.'));
    advanced.hidden = mappings.hidden = !choice.fields.length;
    if (!choice.fields.length) return;

    const modes = group(
      picker('SubMiner features', families, family, (next) => {
        setFamily(choice, next, data);
        renderOptions();
        renderPreview();
      }),
    );
    if (family === 'Lapis' || family === 'Kiku') {
      modes.append(
        picker(
          'Word card mode',
          WORD_CARD_KINDS.filter(
            (mode) => mode === 'none' || choice.fields.includes(wordFlags[mode]),
          ),
          kind,
          (next) => {
            choice.kind = next;
            renderPreview();
          },
          (mode) => cardKindLabels[mode],
        ),
      );
    }
    controls.replaceChildren(
      modes,
      text('p', 'If you renamed a note type, choose its original features here.'),
      text(
        'p',
        'AnkiConnect · ' +
          data.values['ankiConnect.url'] +
          ' · ' +
          (data.proxy ? 'Proxy ' : 'Direct ') +
          data.server,
      ),
    );
    if (family === 'Kiku' || family === 'Senren') {
      options.append(
        picker(
          'Duplicate field grouping',
          groupingModes,
          grouping,
          (next) => {
            choice.grouping = next;
            choice.deleteDuplicate = false;
            renderOptions();
            renderPreview();
          },
          (mode) => groupingLabels[mode],
        ),
      );
      if (grouping !== 'disabled') {
        options.append(
          text('p', 'Grouping combines new examples with an existing card for the same word.'),
        );
        if (data.target.preventsDuplicates) {
          options.append(
            text(
              'p',
              'Hachidori blocks duplicates. Choose “Add anyway” when mining or change the duplicate setting in Hachidori.',
            ),
          );
        }
      }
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
    const { fields, model } = choice;
    const { flags, mapping } = resolveSetupMappings(choice);
    preview.replaceChildren();
    summary.textContent = '';
    valid = false;
    if (!fields.length) return;
    if (!busy) report('Review the mappings, then test or apply.');
    const assigned = createElement('dl', 'setup-sources');
    const mappingLabel = (fieldMapping: FieldMapping) =>
      isSetupRole(fieldMapping) ? roles[fieldMapping][0] : fieldMapping;
    const addSource = (source: string, items: FieldMapping[]) => {
      const labels = items.filter((role) => mapping.includes(role)).map(mappingLabel);
      if (!labels.length) return;
      const name = createElement('dt');
      name.textContent = source;
      const content = createElement('dd');
      content.textContent = labels.join(' · ');
      assigned.append(name, content);
    };
    addSource(target.backend, [
      'word',
      'reading',
      'furigana',
      'glossary',
      'mainDefinition',
      'wordAudio',
      ...new Set(mapping.filter((role) => !isSetupRole(role))),
    ]);
    addSource('SubMiner', subMinerRoles);
    if (assigned.childElementCount) summary.append(assigned);
    if (mapping.includes('keep'))
      summary.append(
        text('p', 'Existing templates are preserved. Expand the field mappings to review them.'),
      );

    const markers = [...dictionaryRoles, ...additionalYomitanMarkers(target)];
    for (const [i, name] of fields.entries()) {
      const flag = flags.get(name);
      if (flag !== undefined) {
        const label = createElement('label');
        const output = createElement('output');
        output.value = flag || 'Blank';
        output.toggleAttribute('data-active', Boolean(flag));
        label.append(text('span', name), output);
        label.title = 'Controlled by Advanced options → Word card mode';
        preview.append(group(label, text('span', 'SubMiner')));
        continue;
      }
      const old = model === target.model ? target.fields[name] : undefined;
      const role = mapping[i]!;
      const source = text('span', target.backend);
      if (role === 'keep' && old?.value) {
        source.title = old.value;
      } else if (role === 'blank' || role === 'keep') {
        const fillsReading = name === 'SentenceFurigana' && mapping.includes('sentence');
        source.textContent = fillsReading ? 'SubMiner' : 'Unused';
        if (fillsReading) source.title = 'Filled when the subtitle changes';
      } else if (isSetupRole(role) && subMinerRoles.includes(role)) {
        source.textContent = 'SubMiner';
      }
      const select = picker<FieldMapping>(
        name,
        [
          { label: target.backend, items: markers },
          { label: 'SubMiner', items: subMinerRoles },
          { label: 'Other', items: old ? ['keep', 'blank'] : ['blank'] },
        ],
        role,
        (next) => {
          choice.mapping[i] = next;
          renderPreview();
          preview.children[i]?.querySelector('select')?.focus({ preventScroll: true });
        },
        mappingOptionLabel,
      );
      preview.append(group(select, source));
    }
    try {
      const { preserve } = buildSetupPlan(choice, target);
      const missing = [];
      if (!mapping.includes('audio') && data.values['ankiConnect.media.generateAudio'] === true)
        missing.push('sentence audio');
      if (!mapping.includes('image') && data.values['ankiConnect.media.generateImage'] === true)
        missing.push('screenshots');
      if (missing.length) {
        const warning = text(
          'p',
          'Map ' + missing.join(' and ') + ' below or turn off generation in Mining & Anki.',
        );
        warning.className = 'setup-warning';
        summary.append(warning);
      }
      if (!target.readOnly) {
        summary.append(
          text(
            'p',
            (preserve
              ? 'Keeps the previous format and adds a new one first. '
              : 'Updates ' + target.name + '. ') +
              (target.backend === 'Yomitan'
                ? 'Apply enables Anki in Yomitan.'
                : 'Apply updates the local Hachidori template.') +
              (choice.family === 'Lapis' ? ' Sentence cards use ' + model + '.' : ''),
          ),
        );
      }
      valid = Boolean(choice.deck);
      if (!valid) report('Choose a deck or create one in Anki and click Refresh.');
    } catch (error) {
      mappings.open = true;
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
    if (refreshRequired) {
      if (!status.textContent?.toLowerCase().includes('refresh'))
        status.append(' Click Refresh before trying again.');
      refresh.focus();
    }
  }

  void discover();
}
