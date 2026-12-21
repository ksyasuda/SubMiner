import { parseJellyfinServer } from '../shared/jellyfin-server';
import { openAnkiSetup } from './anki-setup';
import { selectSetupModel } from './settings-anki-controls';
import type {
  ConfigSettingsAPI,
  ConfigSettingsCategory,
  ConfigSettingsField,
  ConfigSettingsPatchOperation,
  ConfigSettingsSnapshot,
  ConfigSettingsSnapshotValue,
} from '../types/settings';
import {
  configureSettingsControls,
  initializeSettingsControls,
  renderControl,
  renderNoteFieldModelPicker,
} from './settings-controls';
import {
  createSettingsDraft,
  filterSettingsFields,
  getDirtyOperations,
  resetDraftPath,
  setDraftValue,
  type SettingsDraft,
} from './settings-model';
import { getFieldTitleBadges } from './settings-field-layout';
import { getSubtitleCssManagedConfigPaths, getSubtitleCssScopeForPath } from './subtitle-style-css';

declare global {
  interface Window {
    configSettingsAPI: ConfigSettingsAPI;
  }
}

const CATEGORY_LABELS: Record<ConfigSettingsCategory, string> = {
  appearance: 'Appearance',
  behavior: 'Behavior',
  'mining-anki': 'Mining & Anki',
  input: 'Input',
  integrations: 'Integrations',
  'tracking-app': 'Tracking & App',
  advanced: 'Advanced',
};

const CATEGORY_ORDER: ConfigSettingsCategory[] = [
  'appearance',
  'behavior',
  'mining-anki',
  'input',
  'integrations',
  'tracking-app',
  'advanced',
];

const state: {
  snapshot: ConfigSettingsSnapshot | null;
  draft: SettingsDraft | null;
  category: ConfigSettingsCategory;
  query: string;
  inputErrors: Map<string, string>;
} = {
  snapshot: null,
  draft: null,
  category: 'appearance',
  query: '',
  inputErrors: new Map(),
};

function getElement<T extends HTMLElement>(id: string): T {
  const element = document.getElementById(id);
  if (!element) {
    throw new Error(`Missing settings element: ${id}`);
  }
  return element as T;
}

const dom = {
  categoryNav: getElement<HTMLElement>('categoryNav'),
  categoryTitle: getElement<HTMLHeadingElement>('categoryTitle'),
  categoryMeta: getElement<HTMLElement>('categoryMeta'),
  searchInput: getElement<HTMLInputElement>('searchInput'),
  saveButton: getElement<HTMLButtonElement>('saveButton'),
  statusBanner: getElement<HTMLElement>('statusBanner'),
  warningsPanel: getElement<HTMLElement>('warningsPanel'),
  settingsContent: getElement<HTMLElement>('settingsContent'),
};

function setStatus(message: string, tone: 'info' | 'error' | 'success' = 'info'): void {
  dom.statusBanner.textContent = message;
  dom.statusBanner.className = `status-banner ${tone}`;
}

function clearStatus(): void {
  dom.statusBanner.textContent = '';
  dom.statusBanner.className = 'status-banner hidden';
}

function getDirtyCount(): number {
  return state.draft ? getDirtyOperations(state.draft).length : 0;
}

function syncSaveButton(): void {
  const dirtyCount = getDirtyCount();
  dom.saveButton.disabled = dirtyCount === 0 || state.inputErrors.size > 0;
  dom.saveButton.textContent = dirtyCount > 0 ? `Save ${dirtyCount}` : 'Save';
}

function createElement<K extends keyof HTMLElementTagNameMap>(
  tagName: K,
  className?: string,
): HTMLElementTagNameMap[K] {
  const element = document.createElement(tagName);
  if (className) {
    element.className = className;
  }
  return element;
}

function valueForField(field: ConfigSettingsField): ConfigSettingsSnapshotValue {
  if (!state.draft) {
    return field.defaultValue;
  }
  return Object.hasOwn(state.draft.values, field.configPath)
    ? state.draft.values[field.configPath]
    : field.defaultValue;
}

function valueForPath(path: string): ConfigSettingsSnapshotValue | undefined {
  if (!state.draft || !Object.hasOwn(state.draft.values, path)) {
    return undefined;
  }
  return state.draft.values[path];
}

function setFieldError(path: string, message: string | null): void {
  if (message) {
    state.inputErrors.set(path, message);
  } else {
    state.inputErrors.delete(path);
  }
  syncSaveButton();
}

let libraryRequest = 0;
async function syncJellyfinLibraries(server: unknown, configured: boolean) {
  const request = ++libraryRequest;
  const control = dom.settingsContent.querySelector('.jellyfin-libraries');
  if (!control) return;
  const hint = createElement('div', 'control-hint');
  control.replaceChildren(hint);
  const saved = state.snapshot?.values;
  if (!configured) {
    hint.textContent = 'Set up Jellyfin to choose libraries.';
    return;
  }
  if (!saved?.['jellyfin.enabled'] || saved['jellyfin.serverUrl'] !== server) {
    hint.textContent = 'Save your server settings to load libraries.';
    return;
  }
  hint.textContent = 'Loading libraries…';
  const libraries = await window.configSettingsAPI.getJellyfinLibraries().catch(() => undefined);
  if (request !== libraryRequest) return;
  if (!libraries?.length) {
    hint.textContent =
      libraries === null
        ? 'Sign in to Jellyfin to choose libraries.'
        : libraries
          ? 'No video libraries found.'
          : 'Could not load Jellyfin libraries.';
    const retry = createElement('button', 'reset-button');
    retry.textContent = 'Retry';
    retry.addEventListener('click', syncJellyfinControls);
    control.append(retry);
    return;
  }
  const path = 'jellyfin.homeLibraryIds';
  const value = valueForPath(path);
  const selected = new Set(Array.isArray(value) ? value : ['*']);
  const list = createElement('div', 'field-checkbox-list');
  list.setAttribute('role', 'group');
  list.setAttribute('aria-label', 'Libraries shown on Home');
  for (const { id, name } of libraries) {
    const row = createElement('label', 'field-checkbox-row');
    const input = document.createElement('input');
    input.type = 'checkbox';
    input.value = id;
    input.checked = selected.has('*') || selected.has(id);
    const title = createElement('span');
    title.textContent = name;
    row.append(input, title);
    list.append(row);
  }
  list.addEventListener('change', () => {
    const ids = Array.from(
      list.querySelectorAll<HTMLInputElement>('input:checked'),
      (input) => input.value,
    );
    updateDraft(path, ids.length === libraries.length ? ['*'] : ids);
  });
  control.replaceChildren(list);
}

function syncJellyfinControls(): void {
  const server = valueForPath('jellyfin.serverUrl');
  const configured = Boolean(valueForPath('jellyfin.enabled') && parseJellyfinServer(server));
  void syncJellyfinLibraries(server, configured);
  const path = 'jellyfin.autoCastToThisComputer';
  const label = dom.settingsContent.querySelector<HTMLLabelElement>(
    `[data-config-path="${path}"] .switch-control`,
  );
  const input = label?.querySelector('input');
  if (!label || !input) return;
  input.disabled = !configured;
  input.checked = !input.disabled && Boolean(valueForPath(path));
  label.title = input.disabled ? 'Set up Jellyfin to enable automatic casting.' : '';
}

function updateDraft(path: string, value: ConfigSettingsSnapshotValue): void {
  if (!state.draft) return;
  setDraftValue(state.draft, path, value);
  if (path === 'jellyfin.enabled' || path === 'jellyfin.serverUrl') syncJellyfinControls();
  syncSaveButton();
}

function resetDraftPathContext(path: string, defaultValue?: ConfigSettingsSnapshotValue): void {
  if (!state.draft) return;
  resetDraftPath(state.draft, path, defaultValue);
  state.inputErrors.delete(path);
  syncSaveButton();
}

function renderWarnings(snapshot: ConfigSettingsSnapshot): void {
  dom.warningsPanel.replaceChildren();
  if (snapshot.warnings.length === 0) {
    dom.warningsPanel.className = 'warnings-panel hidden';
    return;
  }

  const title = createElement('div', 'warnings-title');
  title.textContent = `${snapshot.warnings.length} validation warning${
    snapshot.warnings.length === 1 ? '' : 's'
  }`;
  dom.warningsPanel.append(title);

  for (const warning of snapshot.warnings.slice(0, 6)) {
    const row = createElement('div', 'warning-row');
    const path = createElement('code');
    path.textContent = warning.path;
    const message = createElement('span');
    message.textContent = warning.message;
    row.append(path, message);
    dom.warningsPanel.append(row);
  }
  dom.warningsPanel.className = 'warnings-panel';
}

function renderCategoryNav(snapshot: ConfigSettingsSnapshot): void {
  dom.categoryNav.replaceChildren();
  for (const category of CATEGORY_ORDER) {
    const count = snapshot.fields.filter(
      (field) => field.category === category && !field.legacyHidden && !field.settingsHidden,
    ).length;
    if (count === 0) continue;
    const button = createElement('button', 'category-button') as HTMLButtonElement;
    button.type = 'button';
    button.classList.toggle('active', state.category === category);
    const label = createElement('span');
    label.textContent = CATEGORY_LABELS[category];
    const badge = createElement('strong');
    badge.textContent = String(count);
    button.append(label, badge);
    button.addEventListener('click', () => {
      state.category = category;
      render();
      dom.settingsContent.scrollTop = 0;
    });
    dom.categoryNav.append(button);
  }
}

function renderField(field: ConfigSettingsField): HTMLElement {
  const row = createElement('article', 'field-row');
  row.dataset.configPath = field.configPath;
  const header = createElement('div', 'field-copy');
  const label = createElement('h3');
  const labelText = createElement('span', 'field-title-text');
  labelText.textContent = field.label;
  label.append(labelText);
  for (const badge of getFieldTitleBadges(field)) {
    const badgeEl = createElement('span', badge.className);
    badgeEl.textContent = badge.text;
    label.append(badgeEl);
  }
  const description = createElement('p');
  description.textContent = field.description;
  header.append(label, description);

  const controlWrap = createElement('div', 'field-control');
  controlWrap.append(
    renderControl(field, {
      setFieldError,
      resetDraftPath: resetDraftPathContext,
      updateDraft,
      valueForField,
      valueForPath,
    }),
  );
  const resetButton = createElement('button', 'reset-button') as HTMLButtonElement;
  resetButton.type = 'button';
  resetButton.textContent = 'Reset';
  resetButton.addEventListener('click', () => {
    if (!state.draft) return;
    resetDraftPath(state.draft, field.configPath, field.defaultValue);
    const cssScope = getSubtitleCssScopeForPath(field.configPath);
    if (cssScope) {
      for (const path of getSubtitleCssManagedConfigPaths(cssScope)) {
        resetDraftPath(state.draft, path, undefined);
      }
    }
    state.inputErrors.delete(field.configPath);
    render();
  });
  controlWrap.append(resetButton);
  row.append(header, controlWrap);
  return row;
}

function renderAnkiSetupEntry() {
  const entry = createElement('section', 'settings-section setup-entry');
  const title = createElement('strong');
  title.textContent = 'Anki Setup Assistant';
  const open = createElement('button', 'primary-button');
  open.textContent = 'Set up Anki';
  open.onclick = startAnkiSetup;
  entry.append(title, open);
  return entry;
}

function startAnkiSetup() {
  if (!state.draft || document.querySelector('dialog.anki-setup[open]')) return;
  const pending = getDirtyOperations(state.draft);
  if (
    [...pending.map((op) => op.path), ...state.inputErrors.keys()].some((path) =>
      /^(ankiConnect\.(enabled|deck|url|proxy|fields|isKiku|isLapis|isSenren|lapisKiku)|dictionaryBackend|yomitan\.externalProfilePath)(\.|$)/.test(
        path,
      ),
    )
  ) {
    setStatus(
      'Save or correct your pending Anki setup edits before opening the assistant.',
      'error',
    );
    return;
  }
  openAnkiSetup((saved, choice) => {
    if (!saved.snapshot || !state.draft) return;
    state.snapshot = saved.snapshot;
    const next = createSettingsDraft(saved.snapshot.values);
    for (const op of pending) {
      if (op.op === 'reset') resetDraftPath(next, op.path, state.draft.values[op.path]);
      else setDraftValue(next, op.path, op.value);
    }
    state.draft = next;
    selectSetupModel(choice.model, choice.fields);
    render();
    setStatus(
      saved.restartRequiredFields.length
        ? 'Anki setup saved. Restart SubMiner before mining to activate all changes.'
        : 'Anki setup saved. No note was created.',
      'success',
    );
  });
}

function renderSettingsContent(snapshot: ConfigSettingsSnapshot): void {
  dom.settingsContent.replaceChildren();
  const query = state.query.trim();
  const fields = filterSettingsFields(snapshot.fields, {
    category: query ? undefined : state.category,
    query,
  });

  if (query) {
    const categoryCount = new Set(fields.map((field) => field.category)).size;
    dom.categoryTitle.textContent = 'Search results';
    dom.categoryMeta.textContent = `${fields.length} setting${fields.length === 1 ? '' : 's'}${
      categoryCount > 0
        ? ` across ${categoryCount} categor${categoryCount === 1 ? 'y' : 'ies'}`
        : ''
    }`;
  } else {
    dom.categoryTitle.textContent = CATEGORY_LABELS[state.category];
    dom.categoryMeta.textContent = `${fields.length} setting${fields.length === 1 ? '' : 's'}`;
  }

  if ((!query && state.category === 'mining-anki') || /anki|setup assistant/i.test(query)) {
    dom.settingsContent.append(renderAnkiSetupEntry());
  }
  if (fields.length === 0) {
    if (dom.settingsContent.childElementCount) return;
    const empty = createElement('div', 'empty-state');
    empty.textContent = 'No matching settings';
    dom.settingsContent.append(empty);
    return;
  }

  const sections = new Map<
    string,
    { title: string; rawSection: string; fields: ConfigSettingsField[] }
  >();
  for (const field of fields) {
    const title = query ? `${CATEGORY_LABELS[field.category]} / ${field.section}` : field.section;
    const section = sections.get(title) ?? { title, rawSection: field.section, fields: [] };
    section.fields.push(field);
    sections.set(title, section);
  }

  for (const section of sections.values()) {
    const sectionEl = createElement('section', 'settings-section');
    const title = createElement('h2');
    title.textContent = section.title;
    sectionEl.append(title);
    if (section.rawSection === 'Note Fields') {
      sectionEl.append(
        renderNoteFieldModelPicker({
          setFieldError,
          resetDraftPath: resetDraftPathContext,
          updateDraft,
          valueForField,
          valueForPath,
        }),
      );
    }
    let currentSubsection = '';
    for (const field of section.fields) {
      if (field.subsection && field.subsection !== currentSubsection) {
        currentSubsection = field.subsection;
        const subsectionTitle = createElement('h3', 'settings-subsection-title');
        subsectionTitle.textContent = field.subsection;
        sectionEl.append(subsectionTitle);
      }
      sectionEl.append(renderField(field));
    }
    dom.settingsContent.append(sectionEl);
  }
}

function render(): void {
  const snapshot = state.snapshot;
  if (!snapshot) return;
  renderCategoryNav(snapshot);
  renderWarnings(snapshot);
  renderSettingsContent(snapshot);
  syncJellyfinControls();
  syncSaveButton();
}

configureSettingsControls({ requestRender: render });

const refreshWarning = 'Could not refresh settings.';
let snapshotRequest = 0;

async function loadSnapshot(refresh = false): Promise<void> {
  const previous = state.snapshot;
  if (!refresh) clearStatus();
  const request = ++snapshotRequest;
  const isCurrent = () => request === snapshotRequest && state.snapshot === previous;
  const snapshot = await window.configSettingsAPI.getSnapshot().catch((error) => {
    if (!refresh) throw error;
    if (isCurrent()) setStatus(refreshWarning, 'error');
    return null;
  });
  if (!snapshot || !isCurrent()) return;
  if (refresh) {
    if (dom.statusBanner.textContent === refreshWarning) clearStatus();
    if (
      getDirtyCount() ||
      state.inputErrors.size ||
      JSON.stringify(snapshot) === JSON.stringify(previous)
    )
      return;
  }
  state.snapshot = snapshot;
  state.draft = createSettingsDraft(snapshot.values);
  initializeSettingsControls(snapshot.values);
  state.inputErrors.clear();
  render();
}

async function save(): Promise<void> {
  if (!state.draft) return;
  const operations: ConfigSettingsPatchOperation[] = getDirtyOperations(state.draft);
  if (operations.length === 0) return;

  dom.saveButton.disabled = true;
  snapshotRequest++;
  setStatus('Saving...', 'info');
  let result;
  try {
    result = await window.configSettingsAPI.savePatch({ operations });
  } catch (error) {
    setStatus(error instanceof Error ? error.message : 'Save failed', 'error');
    syncSaveButton();
    return;
  }
  if (!result.ok || !result.snapshot) {
    const message =
      result.error ??
      result.warnings?.map((warning) => `${warning.path}: ${warning.message}`).join('\n') ??
      'Save failed';
    setStatus(message, 'error');
    syncSaveButton();
    return;
  }

  state.snapshot = result.snapshot;
  state.draft = createSettingsDraft(result.snapshot.values);
  state.inputErrors.clear();
  const restartSections = result.restartRequiredSections ?? [];
  if (restartSections.length > 0) {
    setStatus(`Saved. Restart required: ${restartSections.join(', ')}`, 'info');
  } else if (result.hotReloadFields.length > 0) {
    setStatus('Saved. Live settings applied.', 'success');
  } else {
    setStatus('Saved.', 'success');
  }
  render();
}

dom.searchInput.addEventListener('input', () => {
  state.query = dom.searchInput.value;
  render();
});
dom.saveButton.addEventListener('click', () => {
  void save();
});

const ready = loadSnapshot().catch((error) => {
  setStatus(error instanceof Error ? error.message : 'Failed to load settings', 'error');
});

window.addEventListener('focus', () => {
  if (state.snapshot && !getDirtyCount() && !state.inputErrors.size) void loadSnapshot(true);
});

window.configSettingsAPI.onOpenAnkiSetup(() => {
  void ready.then(() => {
    if (!state.draft) return;
    state.category = 'mining-anki';
    dom.searchInput.value = '';
    state.query = '';
    render();
    dom.settingsContent.scrollTop = 0;
    startAnkiSetup();
  });
});
