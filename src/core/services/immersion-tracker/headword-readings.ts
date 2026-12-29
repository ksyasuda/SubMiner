import { isCompleteReadingForSurface } from '../tokenizer/known-word-match';
import { isKanaOnlyText, normalizeKana } from '../tokenizer/token-classification';

export interface HeadwordReadingRow {
  headword: string | null;
  word: string | null;
  reading: string | null;
  isName: number;
}

/** The part of a dictionary reading that inflection keeps: あ for 開く read あく. */
function readingStem(headword: string, reading: string): string {
  const ending = /[ぁ-ゖー]*$/.exec(normalizeKana(headword))?.[0] ?? '';
  const normalized = normalizeKana(reading);
  return normalized.endsWith(ending)
    ? normalized.slice(0, normalized.length - ending.length)
    : normalized;
}

function containsInOrder(text: string, part: string): boolean {
  let cursor = 0;
  for (const char of part) {
    const foundAt = text.indexOf(char, cursor);
    if (foundAt === -1) return false;
    cursor = foundAt + 1;
  }
  return true;
}

/** False when the form's own reading rules out `candidate` as its dictionary form's reading. */
function fitsForm(row: HeadwordReadingRow, headword: string, candidate: string): boolean {
  const word = row.word ?? '';
  const reading =
    normalizeKana(row.reading ?? '') || (isKanaOnlyText(word) ? normalizeKana(word) : '');
  if (!reading) return true;
  // A partial reading leaves parts out (よ for この世, わらごえ for 笑い声).
  return isCompleteReadingForSurface(word, reading)
    ? reading.startsWith(readingStem(headword, candidate))
    : containsInOrder(normalizeKana(candidate), reading);
}

/**
 * Works out dictionary-form readings for rows recorded before they were stored. A dictionary
 * form keeps its own reading. Other forms take one recorded for the same headword, if exactly
 * one fits how they were read: 開いた read ひらいた gets ひらく, never あく. Names neither give
 * nor take readings, since 走 the character (かける) says nothing about 走った.
 * Returns '' where the reading is unknown or ambiguous.
 */
export function createHeadwordReadingResolver(
  rows: readonly HeadwordReadingRow[],
): (row: HeadwordReadingRow) => string {
  const ownReading = (row: HeadwordReadingRow): string =>
    row.headword && row.word === row.headword && row.reading?.trim()
      ? isCompleteReadingForSurface(row.headword, row.reading)
        ? row.reading
        : ''
      : '';

  // headword → normalized reading → reading, so たべる and タベル count as one.
  const recorded = new Map<string, Map<string, string>>();
  for (const row of rows) {
    const reading = ownReading(row);
    if (!reading || row.isName || !row.headword) continue;
    const readings = recorded.get(row.headword) ?? new Map<string, string>();
    const normalized = normalizeKana(reading);
    if (!readings.has(normalized) || reading === normalized) readings.set(normalized, reading);
    recorded.set(row.headword, readings);
  }

  return (row) => {
    const own = ownReading(row);
    if (own || row.isName || !row.headword) return own;
    const headword = row.headword;
    const fitting = [...(recorded.get(headword)?.values() ?? [])].filter((candidate) =>
      fitsForm(row, headword, candidate),
    );
    return fitting.length === 1 ? fitting[0]! : '';
  };
}
