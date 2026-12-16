import {
  dictionarySources,
  findInstalled,
  INCOMPLETE_IMPORT_GUIDANCE,
  type LookupStatus,
} from '../../core/services/tokenizer/dictionary-library';
import type { DictionaryBackend } from '../../types/config';
import type { DictionaryView } from './dictionary-onboarding';

export function escapeHtml(value: string): string {
  return value
    .replaceAll('&', '&amp;')
    .replaceAll('<', '&lt;')
    .replaceAll('>', '&gt;')
    .replaceAll('"', '&quot;');
}

export const lookupLabels: Record<LookupStatus, string> = {
  missing: 'Missing',
  disabled: 'Disabled',
  frequency: 'Frequency only',
  supplemental: 'No terms',
  unavailable: 'Unavailable',
  unverified: 'Check lookup',
  verified: 'Verified',
};

export function renderDictionaryOptions(
  backend: DictionaryBackend,
  view: DictionaryView,
  linked: boolean,
  ready = false,
) {
  if (view.blocked)
    return view.blocked === view.lookup.message ? '' : '<p>' + escapeHtml(view.blocked) + '</p>';
  let hasSelection = false;
  const sources = dictionarySources(backend);
  const hasJMdict = sources.some(
    (source) => source.id === 'jmdict' && findInstalled(source, view.items),
  );
  const rows = sources.map((source) => {
    const installed = findInstalled(source, view.items);
    const failure = view.failures.get(source.id);
    const status = !installed
      ? ''
      : installed.importSuccess === false
        ? ' · Incomplete'
        : installed.enabled
          ? ' · Installed'
          : ' · Disabled';
    const checked = !installed && source.preselected && !(source.id === 'jitendex' && hasJMdict);
    if (checked) hasSelection = true;
    return `<div>
      <label><input type="checkbox" name="id" value="${source.id}" ${installed ? 'disabled' : checked ? 'checked' : ''}>
      ${escapeHtml(source.label)}${status}</label>
      ${installed?.importSuccess === false ? `<div class="meta">${INCOMPLETE_IMPORT_GUIDANCE}</div>` : ''}
      ${failure && !installed ? `<div class="meta">${escapeHtml(failure)} <button type="button" onclick="window.location.href='subminer://first-run-setup?action=install-dictionaries&amp;id=${source.id}'">Retry ${escapeHtml(source.label.split(' · ')[0]!)}</button></div>` : ''}
    </div>`;
  });
  const disabled = view.items.filter((item) => !item.enabled && item.importSuccess !== false);
  const expanded =
    !ready || view.failures.size > 0 || view.items.some((item) => item.importSuccess === false);
  return `<details class="card block dictionary-options"${expanded ? ' open' : ''}>
    <summary><strong>Recommended dictionaries</strong><span class="meta">${linked ? 'Shared host · Confirmation required' : 'Local to SubMiner'}</span></summary>
    <form onchange="this.querySelector('button[type=submit]').disabled = !this.querySelector('input:checked')" onsubmit="event.preventDefault(); const params = new URLSearchParams(new FormData(this)); params.set('action','install-dictionaries'); window.location.href='subminer://first-run-setup?'+params">
      <div class="dictionary-list">${rows.join('')}</div>
      <div class="inline-actions">
        <button class="${ready ? 'ghost' : 'primary'}" type="submit" ${hasSelection ? '' : 'disabled'}>Install selected</button>
        <button type="button" class="ghost" onclick="window.location.href='subminer://first-run-setup?action=import-dictionary'">Import ZIP…</button>
      </div>
    </form>
    ${
      disabled.length
        ? `<form class="inline-actions" onsubmit="event.preventDefault(); window.location.href='subminer://first-run-setup?action=enable-dictionary&amp;title='+encodeURIComponent(this.elements.namedItem('dictionary').value)">
      <select name="dictionary" aria-label="Disabled dictionary">${disabled.map((item) => `<option value="${escapeHtml(item.title)}">${escapeHtml(item.title)}</option>`).join('')}</select>
      <button type="submit">Enable dictionary</button>
    </form>`
        : ''
    }
  </details>`;
}
