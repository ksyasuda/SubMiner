import { isCompleteReadingForSurface } from '../tokenizer/known-word-match';
import { isKanaOnlyText, normalizeKana } from '../tokenizer/token-classification';

export interface HeadwordReadingRow {
  headword: string | null;
  word: string | null;
  reading: string | null;
  isName: number;
}

/**
 * How the kanji in `text` are read, which inflection doesn't change: とど for 止めた read
 * とどめた. Partial readings already hold only that (わらごえ for 笑い声).
 */
function kanjiReading(text: string, reading: string): string {
  const pattern = normalizeKana(text).replace(/[^ぁ-ゖー]+/g, '(.+)');
  const parts = new RegExp(`^${pattern}$`).exec(normalizeKana(reading));
  return parts ? parts.slice(1).join('') : normalizeKana(reading);
}

function containsInOrder(text: string, part: string): boolean {
  let cursor = 0;
  for (const char of part) {
    const foundAt = normalizeKana(text).indexOf(char, cursor);
    if (foundAt === -1) return false;
    cursor = foundAt + 1;
  }
  return true;
}

/** False when the form's own reading rules out `candidate` as its dictionary form's reading. */
function fitsForm(row: HeadwordReadingRow, headword: string, candidate: string): boolean {
  const word = row.word ?? '';
  // A dictionary form in kana is its own reading, whatever the form looks like (してた).
  if (normalizeKana(headword) === normalizeKana(candidate)) return true;
  if (isKanaOnlyText(word)) {
    // Written in kana, a form keeps all but the ending: たべ of たべる in たべた.
    const inflects = isKanaOnlyText(headword.slice(-1));
    const spelling = normalizeKana(word);
    const reading = normalizeKana(candidate);
    if (!inflects) return spelling === reading;
    const kept = reading.replace(/(する|.)$/, '');
    return kept !== '' && spelling.startsWith(kept);
  }
  if (!row.reading?.trim()) return true;
  if (kanjiReading(word, row.reading) === kanjiReading(headword, candidate)) return true;
  // A dictionary form's reading can also leave out kana (ねがい for お願い). One kana is too
  // little to go on: い for 入る could be いる or はいる.
  const reading = normalizeKana(row.reading);
  return word === headword && reading.length > 1 && containsInOrder(candidate, reading);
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
