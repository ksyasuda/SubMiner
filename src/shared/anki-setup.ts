import {
  applyCardKindFlagFields,
  CARD_KIND_FLAG_FIELDS,
  isWordCardKind,
} from '../anki-integration/card-kinds';
import type { WordCardKind } from '../types/anki';
import type { ConfigSettingsPatch, ConfigSettingsSaveResult } from '../types/settings';

export const setupLinks = {
  Anki: 'https://apps.ankiweb.net/',
  AnkiConnect: 'https://ankiweb.net/shared/info/2055492159',
  Lapis: 'https://github.com/donkuri/lapis/releases/latest',
  Kiku: 'https://kiku.youyoumu.my.id/',
  Senren: 'https://github.com/BrenoAqua/Senren',
};

export const families = ['Lapis', 'Kiku', 'Senren', 'Custom'] as const;
export const groupingModes = ['disabled', 'manual', 'auto'] as const;
export const wordFlags = { ...CARD_KIND_FLAG_FIELDS, none: '' };
export type Family = (typeof families)[number];
export type FieldTemplate = { value: string; overwriteMode: string };
export type Templates = Record<string, FieldTemplate>;

export const roles = {
  word: ['Word', '{expression}', 'Expression', 'Word', 'Term', 'Front'],
  reading: ['Reading', '{reading}', 'ExpressionReading', 'Reading', 'Kana', 'WordReading'],
  furigana: ['Furigana', '{furigana-plain}', 'ExpressionFurigana', 'Furigana'],
  glossary: ['Definition', '{glossary}', 'Glossary', 'Definition', 'Meaning', 'Back'],
  mainDefinition: ['First definition', '{glossary-first}', 'MainDefinition', 'Definition'],
  selection: ['Selected text', '{popup-selection-text}', 'SelectionText'],
  wordAudio: ['Pronunciation', '{audio}', 'ExpressionAudio', 'WordAudio', 'Pronunciation', 'Audio'],
  sentence: ['Subtitle', '{sentence}', 'Sentence', 'Context', 'ExampleSentence'],
  audio: ['Sentence audio', '', 'SentenceAudio', 'ExampleAudio'],
  image: ['Screenshot', '', 'Picture', 'Image', 'Screenshot'],
  miscInfo: ['Metadata', '', 'MiscInfo', 'Source'],
  frequency: ['Frequency', '{frequencies}', 'Frequencies', 'Frequency'],
  rank: ['Frequency rank', '{frequency-harmonic-rank}', 'FreqSort'],
  pitch: ['Pitch positions', '{pitch-accent-positions}', 'PitchPosition', 'PitchPositions'],
  categories: ['Pitch categories', '{pitch-accent-categories}', 'PitchCategories'],
  keep: ['Keep template', ''],
  blank: ['Leave blank', ''],
} as const;
export type Role = keyof typeof roles;
type YomitanMarker = `{${string}}`;
export type FieldMapping = Role | YomitanMarker;
const presetMarkers: ReadonlySet<string> = new Set(
  Object.values(roles).map(([, marker]) => marker),
);
export const roleNames = Object.keys(roles) as Role[];
const configRoles = ['word', 'wordAudio', 'sentence', 'audio', 'image', 'miscInfo'] as const;

export function isSetupRole(mapping: FieldMapping): mapping is Role {
  return Object.hasOwn(roles, mapping);
}

export function additionalYomitanMarkers(target: SetupTarget): YomitanMarker[] {
  return target.backend === 'Yomitan'
    ? (target.yomitanMarkers ?? []).filter((marker) => !presetMarkers.has(marker))
    : [];
}

export interface SetupTarget {
  backend: 'Yomitan' | 'Hachidori';
  name: string;
  model: string;
  deck: string;
  fields: Templates;
  server: string;
  enabled: boolean;
  readOnly: boolean;
  preventsDuplicates?: boolean;
  yomitanMarkers?: YomitanMarker[];
}

export interface SetupDiscovery {
  token: string;
  target: SetupTarget;
  server: string;
  proxy: boolean;
  deferredProxy: boolean;
  decks: string[];
  models: string[];
  values: Record<string, unknown>;
}

export interface SetupChoice {
  token: string;
  deck: string;
  model: string;
  family: Family;
  fields: string[];
  mapping: FieldMapping[];
  kind: WordCardKind;
  grouping: (typeof groupingModes)[number];
  deleteDuplicate: boolean;
}

export type SetupRequest =
  | { action: 'open'; link: keyof typeof setupLinks }
  | { action: 'discover' }
  | { action: 'test' | 'apply'; choice: SetupChoice };
export type SetupResult =
  | { ok: false; error: string; refreshRequired?: boolean }
  | { ok: true; discovery?: SetupDiscovery; saved?: ConfigSettingsSaveResult };

export function familyFor(model: string): Family {
  const prefix = /^(lapis|kiku|senren)(?![\p{L}\p{N}])/iu.exec(model.trim())?.[1];
  return families.find((f) => f.toLowerCase() === prefix?.toLowerCase()) ?? 'Custom';
}

// Replace the bundled dictionary defaults with the video frame, metadata and
// current subtitle. Preserve any other template text written by the user.
const dictionaryPresets = new Set([
  '{screenshot}',
  '{document-title}',
  '{cloze-prefix}<b>{cloze-body}</b>{cloze-suffix}',
  '<span class="group">{cloze-prefix}<span class="highlight">{cloze-body}</span>{cloze-suffix}</span>',
]);

function isSentenceReadingPreset(field: string, value: string) {
  return (
    field.toLowerCase() === 'sentencefurigana' &&
    (value === '{sentence-furigana}' ||
      value === '{sentence-furigana-plain}' ||
      value === '<span class="group">{sentence-furigana}</span>')
  );
}

export function suggestRoles(
  fields: string[],
  model: string,
  data: SetupDiscovery,
): FieldMapping[] {
  const { target, values } = data;
  const current = target.model === model ? target.fields : {};
  const mapping: Role[] = fields.map((name) => {
    const value = current[name]?.value;
    return value && !dictionaryPresets.has(value) ? 'keep' : 'blank';
  });

  // Match existing markers and explicit destinations before an alias such as
  // "Audio" can claim a field configured for another role.
  for (const role of roleNames) {
    const marker = roles[role][1];
    if (!marker) continue;
    const index = fields.findIndex((name) => current[name]?.value === marker);
    if (index >= 0) mapping[index] = role;
  }
  for (const role of configRoles) {
    if (mapping.includes(role)) continue;
    const configured = values['ankiConnect.fields.' + role];
    const index = fields.findIndex((field, i) => field === configured && mapping[i] === 'blank');
    if (index >= 0) mapping[index] = role;
  }
  const normalized = fields.map((field) => field.toLowerCase().replace(/[ _-]/g, ''));
  for (const role of roleNames) {
    if (mapping.includes(role)) continue;
    const [, , ...aliases] = roles[role];
    for (const alias of aliases) {
      const index = normalized.findIndex(
        (key, i) => key === alias.toLowerCase() && mapping[i] === 'blank',
      );
      if (index < 0) continue;
      mapping[index] = role;
      break;
    }
  }
  const hasSubtitle = mapping.includes('sentence');
  const markers = new Map<string, YomitanMarker>(
    additionalYomitanMarkers(target).map((marker) => [marker, marker]),
  );
  return mapping.map((role, i) => {
    const name = fields[i]!;
    const value = current[name]?.value;
    if (value && hasSubtitle && isSentenceReadingPreset(name, value)) return 'blank';
    if (value && (role === 'keep' || role === 'blank')) return markers.get(value) ?? 'keep';
    return role;
  });
}

// Keep manual choices in the draft so switching back to "unchanged" restores them.
export function resolveSetupMappings(choice: SetupChoice) {
  const { family, kind, fields } = choice;
  const values: Record<string, string> = {};
  if ((family === 'Kiku' || family === 'Lapis') && kind !== 'none') {
    applyCardKindFlagFields(values, kind, (name) => (fields.includes(name) ? name : null));
  }
  const flags = new Map(Object.entries(values));
  const mapping = choice.mapping.map((role, i) => (flags.has(fields[i]!) ? 'blank' : role));
  return { flags, mapping };
}

export function buildSetupPlan(choice: SetupChoice, target: SetupTarget) {
  const { model, deck, fields, family, grouping, kind } = choice;
  const markers = new Set<FieldMapping>(additionalYomitanMarkers(target));
  if (
    !families.includes(family) ||
    !groupingModes.includes(grouping) ||
    !isWordCardKind(kind) ||
    typeof choice.deleteDuplicate !== 'boolean' ||
    !Array.isArray(choice.mapping) ||
    choice.mapping.length !== fields.length ||
    !choice.mapping.every(
      (role) => typeof role === 'string' && (isSetupRole(role) || markers.has(role)),
    )
  ) {
    throw new Error('Invalid Anki setup choices. Refresh and try again.');
  }
  const { flags, mapping } = resolveSetupMappings(choice);
  const assigned = mapping.filter(
    (role) => isSetupRole(role) && role !== 'blank' && role !== 'keep',
  );
  if (new Set(assigned).size !== assigned.length) throw new Error('Use each mapping only once.');
  const previous = model === target.model ? target.fields : {};
  const templates: Templates = Object.fromEntries(
    fields.map((name, index) => {
      const role = mapping[index]!;
      const old = previous[name];
      if (role === 'keep' && !old) throw new Error('Missing template for ' + name);
      const value =
        flags.get(name) ??
        (role === 'keep' ? old!.value : isSetupRole(role) ? roles[role][1] : role);
      return [name, { value, overwriteMode: old?.overwriteMode ?? 'coalesce' }];
    }),
  );
  const first = fields[0];
  const mediaMappings: FieldMapping[] = ['wordAudio', '{screenshot}', '{clipboard-image}'];
  if (
    !first ||
    flags.has(first) ||
    !templates[first]?.value.trim() ||
    mediaMappings.includes(mapping[0]!)
  ) {
    throw new Error('Map the first Anki field (' + first + ') to text supplied by the dictionary.');
  }
  const settings: Record<string, string | boolean> = { deck };
  for (const role of configRoles) settings['fields.' + role] = fields[mapping.indexOf(role)] ?? '';
  if (!settings['fields.word']) {
    const words = fields.filter(
      (name, i) => mapping[i] === 'keep' && templates[name]?.value.includes('{expression}'),
    );
    if (words.length !== 1) throw new Error('Choose a field for the word.');
    settings['fields.word'] = words[0]!;
  }
  for (const f of ['Lapis', 'Kiku', 'Senren']) settings['is' + f + '.enabled'] = f === family;
  if (family === 'Lapis') settings['isLapis.sentenceCardModel'] = model;
  if (family === 'Kiku' || family === 'Lapis') {
    const flag = wordFlags[kind];
    if (flag && !fields.includes(flag))
      throw new Error('Missing ' + flag + '. Choose another word card mode or none.');
    settings['lapisKiku.wordCardKind'] = kind;
  }
  if (family === 'Kiku' || family === 'Senren') {
    settings['is' + family + '.fieldGrouping'] = grouping;
    if (grouping === 'auto')
      settings['is' + family + '.deleteDuplicateInAuto'] = choice.deleteDuplicate;
  }
  const patch: ConfigSettingsPatch = {
    operations: Object.entries(settings).map(([key, value]) => ({
      op: 'set',
      path: 'ankiConnect.' + key,
      value,
    })),
  };
  // Retain the original format when switching models or replacing customized markers.
  const preserve =
    Boolean(target.model && target.model !== model) ||
    Object.entries(target.fields).some(
      ([name, row]) =>
        row.value &&
        row.value !== templates[name]?.value &&
        !(flags.has(name) && row.value === 'x') &&
        !dictionaryPresets.has(row.value) &&
        !isSentenceReadingPreset(name, row.value),
    );
  return { templates, patch, preserve };
}
