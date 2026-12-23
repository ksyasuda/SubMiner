import { deckSearchTerm, escapeAnkiSearchValue } from './anki-search';

export interface NoteField {
  value: string;
}

export interface NoteInfo {
  noteId: number;
  fields: Record<string, NoteField>;
}

export interface DuplicateDetectionDeps {
  findNotes: (query: string, options?: { maxRetries?: number }) => Promise<unknown>;
  notesInfo: (noteIds: number[]) => Promise<unknown>;
  getDeck: () => string | null | undefined;
  getWordFieldCandidates?: () => string[];
  resolveFieldName: (noteInfo: NoteInfo, preferredName: string) => string | null;
  logInfo?: (message: string) => void;
  logDebug?: (message: string) => void;
  logWarn: (message: string, error: unknown) => void;
}

export async function findDuplicateNote(
  expression: string,
  excludeNoteId: number,
  noteInfo: NoteInfo,
  deps: DuplicateDetectionDeps,
): Promise<number | null> {
  const duplicateNoteIds = await findDuplicateNoteIds(expression, excludeNoteId, noteInfo, deps, 1);
  return duplicateNoteIds[0] ?? null;
}

export async function findDuplicateNoteIds(
  expression: string,
  excludeNoteId: number,
  noteInfo: NoteInfo,
  deps: DuplicateDetectionDeps,
  maxMatches?: number,
): Promise<number[]> {
  const configuredWordFieldCandidates = deps.getWordFieldCandidates?.() ?? ['Expression', 'Word'];
  const sourceCandidates = getDuplicateSourceCandidates(
    noteInfo,
    expression,
    configuredWordFieldCandidates,
  );
  if (sourceCandidates.length === 0) return [];
  deps.logInfo?.(
    `[duplicate] start expr="${expression}" sourceCandidates=${sourceCandidates
      .map((entry) => `${entry.fieldName}:${entry.value}`)
      .join('|')}`,
  );

  // A configured deck is a hard limit: grouping can delete cards, so never look outside it.
  const deckTerm = deckSearchTerm(deps.getDeck());
  const scopeToDeck = (term: string): string => (deckTerm ? `${deckTerm} ${term}` : term);

  try {
    const noteIds = new Set<number>();
    const executedQueries = new Set<string>();
    for (const sourceCandidate of sourceCandidates) {
      const escapedExpression = escapeAnkiSearchValue(sourceCandidate.value);
      for (const queryFieldName of getDuplicateCandidateFieldNames(sourceCandidate.fieldName)) {
        const query = scopeToDeck(
          `"${escapeAnkiSearchValue(queryFieldName)}:${escapedExpression}"`,
        );
        if (executedQueries.has(query)) continue;
        executedQueries.add(query);
        const results = (await deps.findNotes(query)) as number[];
        deps.logDebug?.(
          `[duplicate] query(field)="${query}" hits=${Array.isArray(results) ? results.length : 0}`,
        );
        for (const noteId of results) {
          noteIds.add(noteId);
        }
      }
    }

    if (noteIds.size === 0) {
      for (const sourceCandidate of sourceCandidates) {
        const query = scopeToDeck(`"${escapeAnkiSearchValue(sourceCandidate.value)}"`);
        if (executedQueries.has(query)) continue;
        executedQueries.add(query);
        const results = (await deps.findNotes(query)) as number[];
        deps.logDebug?.(
          `[duplicate] query(text)="${query}" hits=${Array.isArray(results) ? results.length : 0}`,
        );
        for (const noteId of results) {
          noteIds.add(noteId);
        }
      }
    }

    return await findExactDuplicateNoteIds(
      noteIds,
      excludeNoteId,
      sourceCandidates.map((candidate) => candidate.value),
      configuredWordFieldCandidates,
      deps,
      maxMatches,
    );
  } catch (error) {
    deps.logWarn('Duplicate search failed:', error);
    return [];
  }
}

function findExactDuplicateNoteIds(
  candidateNoteIds: Iterable<number>,
  excludeNoteId: number,
  sourceValues: string[],
  candidateFieldNames: string[],
  deps: DuplicateDetectionDeps,
  maxMatches?: number,
): Promise<number[]> {
  if (maxMatches !== undefined && maxMatches <= 0) {
    return Promise.resolve([]);
  }

  const candidates = Array.from(candidateNoteIds).filter((id) => id !== excludeNoteId);
  deps.logDebug?.(`[duplicate] candidateIds=${candidates.length} exclude=${excludeNoteId}`);
  if (candidates.length === 0) {
    deps.logInfo?.('[duplicate] no candidates after query + exclude');
    return Promise.resolve([]);
  }

  const normalizedValues = new Set(
    sourceValues.map((value) => normalizeDuplicateValue(value)).filter((value) => value.length > 0),
  );
  if (normalizedValues.size === 0) {
    return Promise.resolve([]);
  }

  const chunkSize = 50;
  return (async () => {
    const matches: number[] = [];
    for (let i = 0; i < candidates.length; i += chunkSize) {
      const chunk = candidates.slice(i, i + chunkSize);
      const notesInfoResult = (await deps.notesInfo(chunk)) as unknown[];
      const notesInfo = notesInfoResult as NoteInfo[];
      for (const noteInfo of notesInfo) {
        for (const candidateFieldName of candidateFieldNames) {
          const resolvedField = deps.resolveFieldName(noteInfo, candidateFieldName);
          if (!resolvedField) continue;
          const candidateValue = noteInfo.fields[resolvedField]?.value || '';
          if (normalizedValues.has(normalizeDuplicateValue(candidateValue))) {
            deps.logDebug?.(
              `[duplicate] exact-match noteId=${noteInfo.noteId} field=${resolvedField}`,
            );
            deps.logInfo?.(`[duplicate] matched noteId=${noteInfo.noteId} field=${resolvedField}`);
            matches.push(noteInfo.noteId);
            if (maxMatches !== undefined && matches.length >= maxMatches) {
              return matches;
            }
            break;
          }
        }
      }
    }
    if (matches.length === 0) {
      deps.logInfo?.('[duplicate] no exact match in candidate notes');
    }
    return matches;
  })();
}

function getDuplicateCandidateFieldNames(fieldName: string): string[] {
  const candidates = [fieldName];
  const lower = fieldName.toLowerCase();
  if (lower === 'word') {
    candidates.push('expression');
  } else if (lower === 'expression') {
    candidates.push('word');
  }
  return candidates;
}

function getDuplicateSourceCandidates(
  noteInfo: NoteInfo,
  fallbackExpression: string,
  configuredFieldNames: string[],
): Array<{ fieldName: string; value: string }> {
  const candidates: Array<{ fieldName: string; value: string }> = [];
  const dedupeKey = new Set<string>();
  const configuredFieldNameSet = new Set(configuredFieldNames.map((name) => name.toLowerCase()));

  for (const fieldName of Object.keys(noteInfo.fields)) {
    const lower = fieldName.toLowerCase();
    if (!configuredFieldNameSet.has(lower)) continue;
    const value = noteInfo.fields[fieldName]?.value?.trim() ?? '';
    if (!value) continue;
    const key = `${lower}:${normalizeDuplicateValue(value)}`;
    if (dedupeKey.has(key)) continue;
    dedupeKey.add(key);
    candidates.push({ fieldName, value });
  }

  const trimmedFallback = fallbackExpression.trim();
  if (trimmedFallback.length > 0) {
    const fallbackFieldName = configuredFieldNames[0]?.toLowerCase() || 'expression';
    const fallbackKey = `${fallbackFieldName}:${normalizeDuplicateValue(trimmedFallback)}`;
    if (!dedupeKey.has(fallbackKey)) {
      candidates.push({
        fieldName: configuredFieldNames[0] || 'Expression',
        value: trimmedFallback,
      });
    }
  }

  return candidates;
}

function normalizeDuplicateValue(value: string): string {
  return value
    .replace(/<[^>]*>/g, '')
    .replace(/([^\s\[\]]+)\[[^\]]*\]/g, '$1')
    .replace(/\s+/g, ' ')
    .trim();
}
