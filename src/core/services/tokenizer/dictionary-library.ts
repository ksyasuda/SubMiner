import type { DictionaryBackend } from '../../../types/config';
import { invokeYomitanBackendAction, getYomitanSettingsFull } from './yomitan-parser-runtime';

export interface DictionarySource {
  id: string;
  label: string;
  title: RegExp;
  preselected?: boolean;
  url?: string;
}

// Setup accepts only these source IDs. Hachidori resolves its own catalogue
// entries by ID, while JMdict uses the same ZIP download on both backends.
const shared: DictionarySource[] = [
  {
    id: 'jitendex',
    label: 'Jitendex · Definitions with examples',
    title: /^Jitendex(?:\.org)?(?: \[\d{4}-\d{2}-\d{2}\])?$/i,
    preselected: true,
    url: 'https://github.com/stephenmk/stephenmk.github.io/releases/latest/download/jitendex-yomitan.zip',
  },
  {
    id: 'jmdict',
    label: 'JMdict · Concise definitions',
    title: /^JMdict(?: \[\d{4}-\d{2}-\d{2}\])?$/i,
    url: 'https://github.com/yomidevs/jmdict-yomitan/releases/latest/download/JMdict_english.zip',
  },
  {
    id: 'jiten',
    label: 'Jiten · Frequency ranks',
    title: /^Jiten(?: Frequency Dictionary)?(?: \[\d{4}-\d{2}-\d{2}\])?$/i,
    preselected: true,
    url: 'https://api.jiten.moe/api/frequency-list/download?downloadType=yomitan',
  },
  {
    id: 'jmnedict',
    label: 'JMnedict · Proper names',
    title: /^JMnedict(?: \[\d{4}-\d{2}-\d{2}\])?$/i,
    url: 'https://github.com/yomidevs/jmdict-yomitan/releases/latest/download/JMnedict.zip',
  },
];

export function dictionarySources(backend: DictionaryBackend): DictionarySource[] {
  if (backend === 'yomitan')
    return [
      ...shared,
      {
        id: 'kanjidic',
        label: 'KANJIDIC · Kanji',
        title: /^KANJIDIC(?:2)?(?: \(English\)| English)?(?: \[\d{4}-\d{2}-\d{2}\])?$/i,
        url: 'https://github.com/yomidevs/jmdict-yomitan/releases/latest/download/KANJIDIC_english.zip',
      },
    ];
  return [
    ...shared,
    ...['Kanji', 'Grammar'].map((topic) => ({
      id: 'bees-ultimate-' + topic.toLowerCase() + '-dictionary',
      label: "Bee's Ultimate " + topic + ' Dictionary',
      title: new RegExp("^Bee's Ultimate " + topic + ' Dictionary$', 'i'),
    })),
  ];
}

export interface LibraryItem {
  title: string;
  enabled: boolean;
  terms?: number;
  frequencies?: number;
  sourceId?: string;
  downloadUrl?: string;
  importSuccess?: boolean;
}

export const INCOMPLETE_IMPORT_GUIDANCE =
  'Remove the incomplete entry in dictionary settings, then refresh status and retry.';

export function findInstalled(source: DictionarySource, items: LibraryItem[]) {
  return items.find(
    (item) =>
      source.id === item.sourceId ||
      (source.url !== undefined && source.url === item.downloadUrl) ||
      source.title.test(item.title.trim()),
  );
}

export type ParserDeps = Parameters<typeof getYomitanSettingsFull>[0];
export type ParserLogger = Parameters<typeof getYomitanSettingsFull>[1];

interface DictionaryInfo {
  title: string;
  counts?: { terms?: { total: number }; termMeta?: { freq?: number } };
  termCount?: number;
  frequencyCount?: number;
  sourceId?: string;
  downloadUrl?: string;
  importSuccess?: boolean;
}

export async function readDictionaryLibrary(deps: ParserDeps, logger: ParserLogger) {
  const info = await invokeYomitanBackendAction<DictionaryInfo[]>(
    'getDictionaryInfo',
    undefined,
    deps,
    logger,
  );
  const settings = await invokeYomitanBackendAction<{
    profileCurrent: number;
    profiles: { options: { dictionaries: { name: string; enabled: boolean }[] } }[];
  }>('optionsGetFull', undefined, deps, logger);
  const index = settings?.profileCurrent;
  const dictionaries =
    typeof index === 'number' ? settings?.profiles?.[index]?.options?.dictionaries : undefined;
  if (typeof index !== 'number' || !Array.isArray(dictionaries) || !Array.isArray(info)) {
    throw new Error(
      'Cannot read the active dictionary profile. Refresh status or open dictionary settings.',
    );
  }
  const enabled = new Set(
    dictionaries.filter((entry) => entry?.enabled === true).map((entry) => entry.name),
  );
  const items: LibraryItem[] = info.map((entry) => ({
    title: entry.title,
    enabled: enabled.has(entry.title),
    terms: entry.termCount ?? entry.counts?.terms?.total,
    frequencies: entry.frequencyCount ?? entry.counts?.termMeta?.freq,
    sourceId: entry.sourceId,
    downloadUrl: entry.downloadUrl,
    importSuccess: entry.importSuccess,
  }));
  return { items, index };
}

export type LookupStatus =
  | 'missing'
  | 'disabled'
  | 'frequency'
  | 'supplemental'
  | 'unverified'
  | 'unavailable'
  | 'verified';
export interface LookupResult {
  status: LookupStatus;
  message: string;
}

export async function checkDictionaryLookup(
  items: LibraryItem[],
  lookup: (text: string) => Promise<unknown>,
): Promise<LookupResult> {
  if (!items.length)
    return {
      status: 'missing',
      message: 'Choose Jitendex, JMdict, or both for English definitions.',
    };
  const enabled = items.filter((item) => item.enabled && item.importSuccess !== false);
  if (!enabled.length && items.some((item) => item.importSuccess === false)) {
    return {
      status: 'unavailable',
      message: INCOMPLETE_IMPORT_GUIDANCE,
    };
  }
  if (!enabled.length)
    return {
      status: 'disabled',
      message: 'Enable a dictionary in the active profile to look up words.',
    };
  let failed = false;
  for (const word of ['食べる', '日本', '猫']) {
    const result = await lookup(word);
    if (
      !result ||
      typeof result !== 'object' ||
      !('dictionaryEntries' in result) ||
      !Array.isArray(result.dictionaryEntries)
    ) {
      failed = true;
      continue;
    }
    if (
      result.dictionaryEntries.some(
        (entry) =>
          Array.isArray(entry?.definitions) &&
          entry.definitions.some(
            (definition: { entries?: unknown }) =>
              Array.isArray(definition?.entries) && definition.entries.length > 0,
          ),
      )
    ) {
      return {
        status: 'verified',
        message: 'Found a definition for ' + word + ' in the active profile.',
      };
    }
  }
  if (failed)
    return {
      status: 'unavailable',
      message: 'Lookup did not respond. Refresh status or check dictionary settings.',
    };
  if (
    items.some((item) => !item.enabled && (item.terms ?? 0) > 0) &&
    enabled.every((item) => item.terms === 0)
  ) {
    return {
      status: 'disabled',
      message: 'Term dictionaries are disabled. Enable one to see definitions.',
    };
  }
  if (
    enabled.every((item) => item.terms === 0) &&
    enabled.some((item) => (item.frequencies ?? 0) > 0)
  ) {
    return {
      status: 'frequency',
      message: 'Frequency ranks alone cannot show definitions. Add or enable a term dictionary.',
    };
  }
  if (enabled.every((item) => item.terms === 0)) {
    return {
      status: 'supplemental',
      message: 'Add or enable a term dictionary to see word definitions.',
    };
  }
  return {
    status: 'unverified',
    message:
      'No sample definitions found. Check your term dictionary or continue with your specialized library.',
  };
}

export async function verifyDictionaryLibrary(deps: ParserDeps, logger: ParserLogger) {
  const { items, index } = await readDictionaryLibrary(deps, logger);
  const lookup = await checkDictionaryLookup(items, (text) =>
    invokeYomitanBackendAction(
      'termsFind',
      { text, details: { matchType: 'exact', deinflect: true }, optionsContext: { index } },
      deps,
      logger,
    ),
  );
  // Hachidori exposes one fixed profile. Yomitan can switch profiles while
  // the sample requests are in flight, invalidating both the rows and result.
  if (deps.getYomitanExt()?.name !== 'Hachidori') {
    const current = await getYomitanSettingsFull(deps, logger);
    if (current?.profileCurrent !== index)
      throw new Error(
        'Could not confirm the active Yomitan profile. Refresh status to check again.',
      );
  }
  return { items, lookup };
}
