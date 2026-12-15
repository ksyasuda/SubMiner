import { isDeepStrictEqual } from 'node:util';
import type { AnkiConnectClient } from '../../anki-connect';
import type { SetupBackend } from '../../core/services/tokenizer/anki-setup-backend';
import {
  buildSetupPlan,
  setupLinks,
  type SetupDiscovery,
  type SetupRequest,
  type SetupResult,
} from '../../shared/anki-setup';
import type { ResolvedConfig } from '../../types';
import type {
  ConfigSettingsPatch,
  ConfigSettingsSaveResult,
  ConfigSettingsSnapshot,
} from '../../types/settings';
import { getPreferredYomitanAnkiServerUrl } from './yomitan-anki-server';

interface SetupDeps {
  getConfig(): ResolvedConfig;
  getSnapshot(): ConfigSettingsSnapshot;
  readConfigFile(): string;
  savePatch(patch: ConfigSettingsPatch): ConfigSettingsSaveResult;
  inspect(): Promise<SetupBackend>;
  integrationRunning(): boolean;
  openExternal(url: string): Promise<void>;
  client(url: string): Pick<AnkiConnectClient, 'invoke'>;
}

function message(error: unknown) {
  return error instanceof Error ? error.message : String(error);
}

export function createAnkiSetupHandler(deps: SetupDeps) {
  let session: { data: SetupDiscovery; backend: SetupBackend; file: string } | undefined;
  let busy = false;

  async function run(request: SetupRequest): Promise<SetupResult> {
    if (
      request.action === 'open' &&
      typeof request.link === 'string' &&
      Object.hasOwn(setupLinks, request.link)
    ) {
      await deps.openExternal(setupLinks[request.link]);
      return { ok: true };
    }
    const config = deps.getConfig().ankiConnect;
    const server = getPreferredYomitanAnkiServerUrl(config);
    const proxy = config.proxy.enabled;
    // First-run and standalone Settings have no overlay to host the local proxy.
    const deferredProxy = proxy && !deps.integrationRunning();
    const checkUrl = deferredProxy ? config.proxy.upstreamUrl : server;
    if (!config.enabled)
      throw new Error('Enable AnkiConnect in Mining & Anki, save and restart SubMiner first.');
    const file = deps.readConfigFile();
    const client = deps.client(config.url);
    async function list(action: string, params = {}) {
      try {
        const result = await client.invoke(action, params, { maxRetries: 0, timeout: 4000 });
        if (
          !Array.isArray(result) ||
          !result.every((v): v is string => typeof v === 'string' && v.length > 0)
        ) {
          throw new Error('Invalid response for ' + action);
        }
        return result;
      } catch (error) {
        throw new Error(
          `AnkiConnect at ${config.url} failed. Start Anki, check the add-on and URL, then refresh. ${message(error)}`,
        );
      }
    }

    if (request.action === 'discover') {
      session = undefined;
      const [decks, models] = await Promise.all([list('deckNames'), list('modelNames')]);
      const backend = await deps.inspect();
      const { target } = backend;
      const { values } = deps.getSnapshot();
      const data = {
        token: crypto.randomUUID(),
        decks,
        models,
        target,
        server,
        proxy,
        deferredProxy,
        values,
      };
      session = { data, backend, file };
      return { ok: true, discovery: data };
    }
    if (request.action !== 'test' && request.action !== 'apply')
      throw new Error('Invalid setup request.');
    const { choice } = request;
    if (
      !session ||
      session.data.token !== choice.token ||
      file !== session.file ||
      server !== session.data.server ||
      proxy !== session.data.proxy ||
      deferredProxy !== session.data.deferredProxy
    ) {
      return {
        ok: false,
        refreshRequired: true,
        error: 'Settings changed. Refresh and review the mappings again.',
      };
    }
    const { backend, data } = session;
    if (!data.decks.includes(choice.deck) || !data.models.includes(choice.model)) {
      throw new Error('Select an installed deck and note type.');
    }
    const [decks, models, fields] = await Promise.all([
      list('deckNames'),
      list('modelNames'),
      list('modelFieldNames', { modelName: choice.model }),
    ]);
    if (
      !decks.includes(choice.deck) ||
      !models.includes(choice.model) ||
      !fields.length ||
      !isDeepStrictEqual(fields, choice.fields)
    ) {
      return {
        ok: false,
        refreshRequired: true,
        error: 'Anki decks, note types or fields changed. Refresh and review the mappings.',
      };
    }
    const { patch, templates, preserve } = buildSetupPlan(choice, backend.target);
    const plan = { server, proxy, deck: choice.deck, model: choice.model, templates, preserve };
    try {
      await backend.test({ ...plan, server: checkUrl }, fields);
    } catch (error) {
      session = undefined;
      throw new Error(
        `${backend.target.backend} could not verify ${deferredProxy ? 'the proxy upstream' : proxy ? 'the proxy' : 'AnkiConnect'} at ${checkUrl}. ${message(error)} Check ${proxy ? 'the proxy port and upstream URL' : 'the AnkiConnect URL'}, then refresh. Restart SubMiner if you changed the connection.`,
      );
    }
    if (request.action === 'test') return { ok: true };
    if (backend.target.readOnly)
      throw new Error(
        'External Yomitan is read-only. Configure it manually or switch to the bundled profile and restart.',
      );
    const ensureCurrent = () => {
      if (deps.readConfigFile() !== file)
        throw new Error('Config changed. Refresh before applying.');
    };
    session = undefined;
    ensureCurrent();
    let restore;
    try {
      restore = await backend.apply(plan);
    } catch (error) {
      throw new Error(
        `Could not verify the dictionary save. Check its settings and refresh. ${message(error)}`,
      );
    }
    let saveAttempted = false;
    try {
      ensureCurrent();
      saveAttempted = true;
      const saved = deps.savePatch(patch);
      if (!saved.ok) throw new Error(saved.error ?? 'Config save failed.');
      return { ok: true, saved };
    } catch (error) {
      // Runtime updates can fail after the config has already been committed.
      if (saveAttempted && deps.readConfigFile() !== file) {
        throw new Error(
          `${message(error)} Config was saved. Dictionary settings were kept. Restart SubMiner before retrying.`,
        );
      }
      try {
        await restore();
      } catch (rollback) {
        throw new Error(
          `${message(error)} Could not restore dictionary settings. Check both before mining. ${message(rollback)}`,
        );
      }
      throw new Error(`${message(error)} Restored dictionary settings. Refresh before retrying.`);
    }
  }

  return async (request: SetupRequest): Promise<SetupResult> => {
    if (busy)
      return { ok: false, error: 'Anki setup is busy. Retry when the current check finishes.' };
    busy = true;
    try {
      return await run(request);
    } catch (error) {
      const refreshRequired = (request.action === 'apply' || request.action === 'test') && !session;
      return { ok: false, error: message(error), refreshRequired };
    } finally {
      busy = false;
    }
  };
}
