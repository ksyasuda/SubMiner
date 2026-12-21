import { contextBridge, ipcRenderer } from 'electron';
import type {
  ConfigSettingsAnkiDeckResult,
  ConfigSettingsAnkiListResult,
  ConfigSettingsAPI,
  ConfigSettingsPatch,
  ConfigSettingsSaveResult,
  ConfigSettingsSnapshot,
} from './types/settings';

const SETTINGS_IPC_CHANNELS = {
  openDictionarySetup: 'config-settings:open-dictionary-setup',
  getSnapshot: 'config:get-settings-snapshot',
  savePatch: 'config:save-settings-patch',
  openFile: 'config:open-settings-file',
  openWindow: 'config:open-settings-window',
  getAnkiDeckNames: 'config-settings:anki-deck-names',
  getAnkiDeckFieldNames: 'config-settings:anki-deck-field-names',
  getAnkiDeckModelNames: 'config-settings:anki-deck-model-names',
  getAnkiModelNames: 'config-settings:anki-model-names',
  getAnkiModelFieldNames: 'config-settings:anki-model-field-names',
  getYomitanAnkiDeckName: 'config-settings:yomitan-anki-deck-name',
  openAnkiSetup: 'config-settings:open-anki-setup',
  getJellyfinLibraries: 'config-settings:jellyfin-libraries',
  ankiSetup: 'config-settings:anki-setup',
} as const;

const configSettingsAPI: ConfigSettingsAPI = {
  openDictionarySetup: (): Promise<boolean> =>
    ipcRenderer.invoke(SETTINGS_IPC_CHANNELS.openDictionarySetup),
  getSnapshot: (): Promise<ConfigSettingsSnapshot> =>
    ipcRenderer.invoke(SETTINGS_IPC_CHANNELS.getSnapshot),
  savePatch: (patch: ConfigSettingsPatch): Promise<ConfigSettingsSaveResult> =>
    ipcRenderer.invoke(SETTINGS_IPC_CHANNELS.savePatch, patch),
  openSettingsFile: (): Promise<boolean> => ipcRenderer.invoke(SETTINGS_IPC_CHANNELS.openFile),
  openSettingsWindow: (): Promise<boolean> => ipcRenderer.invoke(SETTINGS_IPC_CHANNELS.openWindow),
  getAnkiDeckNames: (draftUrl?: string): Promise<ConfigSettingsAnkiListResult> =>
    ipcRenderer.invoke(SETTINGS_IPC_CHANNELS.getAnkiDeckNames, draftUrl),
  getAnkiDeckFieldNames: (
    deckName: string,
    draftUrl?: string,
  ): Promise<ConfigSettingsAnkiListResult> =>
    ipcRenderer.invoke(SETTINGS_IPC_CHANNELS.getAnkiDeckFieldNames, deckName, draftUrl),
  getAnkiDeckModelNames: (
    deckName: string,
    draftUrl?: string,
  ): Promise<ConfigSettingsAnkiListResult> =>
    ipcRenderer.invoke(SETTINGS_IPC_CHANNELS.getAnkiDeckModelNames, deckName, draftUrl),
  getAnkiModelNames: (draftUrl?: string): Promise<ConfigSettingsAnkiListResult> =>
    ipcRenderer.invoke(SETTINGS_IPC_CHANNELS.getAnkiModelNames, draftUrl),
  getAnkiModelFieldNames: (
    modelName: string,
    draftUrl?: string,
  ): Promise<ConfigSettingsAnkiListResult> =>
    ipcRenderer.invoke(SETTINGS_IPC_CHANNELS.getAnkiModelFieldNames, modelName, draftUrl),
  getYomitanAnkiDeckName: (): Promise<ConfigSettingsAnkiDeckResult> =>
    ipcRenderer.invoke(SETTINGS_IPC_CHANNELS.getYomitanAnkiDeckName),
  onOpenAnkiSetup: (callback) => {
    ipcRenderer.on(SETTINGS_IPC_CHANNELS.openAnkiSetup, () => callback());
  },
  getJellyfinLibraries: () => ipcRenderer.invoke(SETTINGS_IPC_CHANNELS.getJellyfinLibraries),
  ankiSetup: (request) => ipcRenderer.invoke(SETTINGS_IPC_CHANNELS.ankiSetup, request),
};

contextBridge.exposeInMainWorld('configSettingsAPI', configSettingsAPI);
