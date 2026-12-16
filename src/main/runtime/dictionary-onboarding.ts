import path from 'node:path';
import {
  dictionarySources,
  findInstalled,
  INCOMPLETE_IMPORT_GUIDANCE,
  type LibraryItem,
  type LookupResult,
} from '../../core/services/tokenizer/dictionary-library';
import type {
  DictionaryDestination,
  DictionaryOperation,
} from '../../core/services/tokenizer/dictionary-install';
import {
  HACHIDORI_LINKED_IMPORT_CAPABILITY,
  type HachidoriHostStatus,
} from '../../shared/hachidori-sharing';
import type { DictionaryBackend } from '../../types/config';

export type DictionarySubmission =
  | { action: 'install-dictionaries'; ids: string[] }
  | { action: 'import-dictionary' }
  | { action: 'enable-dictionary'; title: string };

export interface DictionaryView {
  items: LibraryItem[];
  lookup: LookupResult;
  blocked?: string;
  failures: Map<string, string>;
}

export function getDictionaryDestination(
  backend: DictionaryBackend,
  host?: HachidoriHostStatus,
): DictionaryDestination {
  if (backend === 'yomitan' || host?.kind === 'local') return null;
  if (!host) throw new Error('Refresh status to check the Hachidori destination.');
  if (host.kind !== 'connected') throw new Error(host.message);
  if (!host.capabilities.includes(HACHIDORI_LINKED_IMPORT_CAPABILITY)) {
    throw new Error(
      'Update Hachidori or manage dictionaries on the linked host, then refresh status.',
    );
  }
  return { name: host.name, address: host.address };
}

function errorMessage(error: unknown) {
  return error instanceof Error ? error.message : String(error);
}

export function createDictionaryOnboarding(deps: {
  backend: DictionaryBackend;
  isReadOnly: () => boolean;
  getHost: () => Promise<HachidoriHostStatus>;
  readItems: () => Promise<LibraryItem[]>;
  inspect: () => Promise<{ items: LibraryItem[]; lookup: LookupResult }>;
  pickZip: () => Promise<string | undefined>;
  confirmHost: (
    destination: NonNullable<DictionaryDestination>,
    action: string,
  ) => Promise<boolean>;
  apply: (
    operation: DictionaryOperation,
    destination: DictionaryDestination,
    progress: (message: string) => void,
  ) => Promise<void>;
  progress: (message: string) => void;
}) {
  const sources = dictionarySources(deps.backend);
  const failures = new Map<string, string>();
  let busy = false;

  async function view(host?: HachidoriHostStatus): Promise<DictionaryView | undefined> {
    if (deps.isReadOnly() || host?.kind === 'unavailable' || host?.kind === 'disconnected') return;
    try {
      const library = await deps.inspect();
      let blocked: string | undefined;
      try {
        getDictionaryDestination(deps.backend, host);
      } catch (error) {
        blocked = errorMessage(error);
      }
      return { ...library, blocked, failures };
    } catch (error) {
      const message = errorMessage(error);
      return { items: [], failures, blocked: message, lookup: { status: 'unavailable', message } };
    }
  }

  async function run(submission: DictionarySubmission) {
    if (busy) return;
    busy = true;
    try {
      if (deps.isReadOnly()) throw new Error('External Yomitan profiles are read-only.');
      const destination = getDictionaryDestination(
        deps.backend,
        deps.backend === 'hachidori' ? await deps.getHost() : undefined,
      );
      const tasks: { label: string; operation: DictionaryOperation }[] = [];
      if (submission.action === 'install-dictionaries') {
        for (const source of sources) {
          if (submission.ids.includes(source.id))
            tasks.push({ label: source.label, operation: { kind: 'install', source } });
        }
      } else if (submission.action === 'enable-dictionary') {
        tasks.push({
          label: 'Enable ' + submission.title,
          operation: { kind: 'enable', title: submission.title },
        });
      } else {
        const file = await deps.pickZip();
        if (!file) return null;
        tasks.push({
          label: 'Import ' + path.basename(file),
          operation: { kind: 'import', path: file },
        });
      }
      if (!tasks.length) return 'Select at least one dictionary.';
      if (
        destination &&
        !(await deps.confirmHost(destination, tasks.map((task) => task.label).join('\n')))
      )
        return null;
      const results: string[] = [];
      for (const [index, { label, operation }] of tasks.entries()) {
        const progress = (phase: string) =>
          deps.progress(`${index + 1}/${tasks.length} · ${label} · ${phase}`);
        try {
          progress('Checking library…');
          const before = await deps.readItems();
          if (operation.kind === 'install') {
            failures.delete(operation.source.id);
            const existing = findInstalled(operation.source, before);
            if (existing?.importSuccess === false) throw new Error(INCOMPLETE_IMPORT_GUIDANCE);
            if (existing) {
              results.push(label + ' already installed.');
              continue;
            }
          }
          if (
            operation.kind === 'enable' &&
            !before.some(
              (item) =>
                item.title === operation.title && !item.enabled && item.importSuccess !== false,
            )
          ) {
            throw new Error('Dictionary state changed. Refresh status.');
          }
          if (deps.isReadOnly()) throw new Error('External Yomitan profiles are read-only.');
          progress(
            operation.kind === 'install' ? 'Downloading and importing…' : 'Updating library…',
          );
          await deps.apply(operation, destination, progress);
          progress('Verifying…');
          const after = await deps.readItems();
          const added = after.filter((item) => !before.some((prev) => prev.title === item.title));
          const installed =
            operation.kind === 'install'
              ? findInstalled(operation.source, after)
              : operation.kind === 'enable'
                ? after.find((item) => item.title === operation.title && item.enabled)
                : added.length === 1
                  ? added[0]
                  : undefined;
          if (!installed)
            throw new Error('Could not verify this change. Check dictionary settings and retry.');
          if (installed.importSuccess === false) throw new Error(INCOMPLETE_IMPORT_GUIDANCE);
          // Yomitan can import a ZIP without enabling it in the active profile.
          // Never turn an existing disabled dictionary back on implicitly.
          if (!installed.enabled && deps.backend === 'yomitan' && added.includes(installed)) {
            if (deps.isReadOnly()) throw new Error('External Yomitan profiles are read-only.');
            progress('Enabling dictionary…');
            await deps.apply({ kind: 'enable', title: installed.title }, destination, progress);
            const active = await deps.readItems();
            if (!active.some((item) => item.title === installed.title && item.enabled)) {
              throw new Error('Imported but still disabled. Choose Enable dictionary to retry.');
            }
          }
          results.push(
            installed.title + (operation.kind === 'enable' ? ' enabled.' : ' installed.'),
          );
        } catch (error) {
          const message = errorMessage(error);
          if (operation.kind === 'install') failures.set(operation.source.id, message);
          results.push(label + ' failed. ' + message);
        }
      }
      return results.join(' ');
    } catch (error) {
      return errorMessage(error);
    } finally {
      busy = false;
    }
  }
  return { view, run, clearFailures: () => failures.clear() };
}
