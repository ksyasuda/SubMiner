import { CARD_KIND_FLAG_FIELDS, isWordCardKind } from '../anki-integration/card-kinds';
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
  mainDefinition: ['First definition', '{glossary-first}', 'MainDefinition'],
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
export const roleNames = Object.keys(roles) as Role[];
const configRoles = ['word', 'wordAudio', 'sentence', 'audio', 'image', 'miscInfo'] as const;

export interface SetupTarget {
  backend: 'Yomitan' | 'Hachidori';
  name: string;
  model: string;
  deck: string;
  fields: Templates;
  server: string;
  enabled: boolean;
  readOnly: boolean;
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
  mapping: Role[];
  kind: WordCardKind;
  grouping: (typeof groupingModes)[number];
  deleteDuplicate: boolean;
}

export type SetupRequest =
  | { action: 'open'; link: keyof typeof setupLinks }
  | { action: 'discover' }
  | { action: 'test' | 'apply'; choice: SetupChoice };
export type SetupResult =
  | { ok: false; error: string }
  | { ok: true; discovery?: SetupDiscovery; saved?: ConfigSettingsSaveResult };

export function familyFor(model: string): Family {
  const prefix = /^(lapis|kiku|senren)(?![\p{L}\p{N}])/iu.exec(model.trim())?.[1];
  return families.find((f) => f.toLowerCase() === prefix?.toLowerCase()) ?? 'Custom';
}

export function suggestRoles(fields: string[], model: string, data: SetupDiscovery): Role[] {
  const { target, values } = data;
  const current = target.model === model ? target.fields : {};
  // The dictionary's own presets can include a screenshot and page title.
  // Prefer the actual video frame and media metadata on the new format.
  const preset = new Set([
    '{screenshot}',
    '{document-title}',
    '{cloze-prefix}<b>{cloze-body}</b>{cloze-suffix}',
    '<span class="group">{cloze-prefix}<span class="highlight">{cloze-body}</span>{cloze-suffix}</span>',
  ]);
  const mapping: Role[] = fields.map((name) => {
    const value = current[name]?.value;
    return value && !preset.has(value) ? 'keep' : 'blank';
  });
  const normalized = fields.map((field) => field.toLowerCase().replace(/[ _-]/g, ''));
  for (const role of roleNames) {
    if (role === 'blank' || role === 'keep') continue;
    const [, marker, ...aliases] = roles[role];
    const configured = values['ankiConnect.fields.' + role];
    const existing = marker ? fields.findIndex((name) => current[name]?.value === marker) : -1;
    let index = existing;
    if (index < 0 && typeof configured === 'string') {
      index = fields.findIndex((field, i) => field === configured && mapping[i] === 'blank');
    }
    if (index < 0) {
      for (const alias of aliases) {
        index = normalized.findIndex(
          (key, i) => key === alias.toLowerCase() && mapping[i] === 'blank',
        );
        if (index >= 0) break;
      }
    }
    if (index >= 0) mapping[index] = role;
  }
  return mapping.map((role, i) => (role === 'blank' && current[fields[i]!]?.value ? 'keep' : role));
}

export function buildSetupPlan(choice: SetupChoice, target: SetupTarget) {
  const { model, deck, fields, mapping, family, grouping, kind } = choice;
  if (
    !families.includes(family) ||
    !groupingModes.includes(grouping) ||
    !isWordCardKind(kind) ||
    typeof choice.deleteDuplicate !== 'boolean' ||
    !Array.isArray(mapping) ||
    mapping.length !== fields.length ||
    !mapping.every((role) => roleNames.includes(role))
  ) {
    throw new Error('Invalid Anki setup choices. Refresh and try again.');
  }
  if (
    (family === 'Kiku' || family === 'Lapis') &&
    kind !== 'none' &&
    fields.some(
      (name, i) =>
        Object.values(wordFlags).includes(name) && mapping[i] !== 'blank' && mapping[i] !== 'keep',
    )
  ) {
    throw new Error('Leave card flags blank for SubMiner or choose word card mode none.');
  }
  const assigned = mapping.filter((role) => role !== 'blank' && role !== 'keep');
  if (new Set(assigned).size !== assigned.length) throw new Error('Use each mapping only once.');
  const previous = model === target.model ? target.fields : {};
  const templates: Templates = Object.fromEntries(
    fields.map((name, index) => {
      const role = mapping[index]!;
      const old = previous[name];
      if (role === 'keep' && !old) throw new Error('Missing template for ' + name);
      const value = role === 'keep' ? old!.value : roles[role][1];
      return [name, { value, overwriteMode: old?.overwriteMode ?? 'coalesce' }];
    }),
  );
  const first = fields[0];
  if (!first || !templates[first]?.value.trim() || mapping[0] === 'wordAudio') {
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
      ([name, row]) => row.value && row.value !== templates[name]?.value,
    );
  return { templates, patch, preserve };
}
