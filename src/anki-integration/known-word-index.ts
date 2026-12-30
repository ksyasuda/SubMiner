import { assertNever, type KnownWordCacheState } from './known-word-cache-format';
import {
  convertKatakanaToHiragana,
  normalizeKnownReadingForLookup,
  normalizeKnownWordEntryList,
  type KnownWordEntry,
} from './known-word-entries';

export interface KnownWordMatchOptions {
  allowReadingOnlyMatch?: boolean;
}

const NO_READING_KEY = '';
const NO_MATCH: ReadonlySet<number> = new Set();

export function normalizeRawKnownWordValue(value: string): string {
  return value
    .replace(/<[^>]*>/g, '')
    .replace(/\u3000/g, ' ')
    .trim();
}

export function normalizeKnownWordForLookup(value: string): string {
  return normalizeRawKnownWordValue(value).toLowerCase();
}

/**
 * Per-note known-word entries from a persisted cache. Entries saved before
 * readings existed load reading-less, so they match in any reading.
 */
export function* knownWordNotesFromState(
  state: KnownWordCacheState,
): Generator<[noteId: number, entries: KnownWordEntry[]]> {
  switch (state.version) {
    case 1:
      // v1 has no per-note snapshots, so its words share one synthetic note.
      yield [0, toReadinglessEntries(state.words)];
      return;
    case 2:
      for (const [noteId, words] of Object.entries(state.notes)) {
        yield [Number.parseInt(noteId, 10), toReadinglessEntries(words)];
      }
      return;
    case 3:
    case 4:
      for (const [noteId, entries] of Object.entries(state.notes)) {
        yield [Number.parseInt(noteId, 10), normalizeKnownWordEntryList(entries)];
      }
      return;
    default:
      assertNever(state);
  }
}

function toReadinglessEntries(words: readonly string[]): KnownWordEntry[] {
  return normalizeKnownWordEntryList(
    words.map((word) => ({ word: normalizeKnownWordForLookup(word), reading: null })),
  );
}

/**
 * The known-word lookup rules. The subtitle overlay (through
 * KnownWordCacheManager) and the stats server both match through this index, so
 * a word colored as known in subtitles also counts as known in stats.
 */
export class KnownWordIndex {
  // word → (hiragana reading | NO_READING_KEY → note ids). NO_READING_KEY
  // entries fail open: the word matches regardless of the token's reading.
  private readonly wordReadingNoteIds = new Map<string, Map<string, Set<number>>>();
  // hiragana reading → note ids, so kana tokens still match by reading alone.
  private readonly readingNoteIds = new Map<string, Set<number>>();

  static fromState(state: KnownWordCacheState): KnownWordIndex {
    const index = new KnownWordIndex();
    for (const [noteId, entries] of knownWordNotesFromState(state)) index.add(noteId, entries);
    return index;
  }

  get wordCount(): number {
    return this.wordReadingNoteIds.size;
  }

  clear(): void {
    this.wordReadingNoteIds.clear();
    this.readingNoteIds.clear();
  }

  add(noteId: number, entries: readonly KnownWordEntry[]): void {
    for (const entry of entries) {
      let readings = this.wordReadingNoteIds.get(entry.word);
      if (!readings) {
        readings = new Map();
        this.wordReadingNoteIds.set(entry.word, readings);
      }
      addNoteId(readings, entry.reading ?? NO_READING_KEY, noteId);
      if (entry.reading) addNoteId(this.readingNoteIds, entry.reading, noteId);
    }
  }

  remove(noteId: number, entries: readonly KnownWordEntry[]): void {
    for (const entry of entries) {
      const readings = this.wordReadingNoteIds.get(entry.word);
      if (readings) {
        removeNoteId(readings, entry.reading ?? NO_READING_KEY, noteId);
        if (readings.size === 0) this.wordReadingNoteIds.delete(entry.word);
      }
      if (entry.reading) removeNoteId(this.readingNoteIds, entry.reading, noteId);
    }
  }

  has(text: string, reading?: string, options?: KnownWordMatchOptions): boolean {
    return this.match(text, reading, options).size > 0;
  }

  /** Ids of the notes that make `text` known, or an empty set. */
  match(text: string, reading?: string, options?: KnownWordMatchOptions): ReadonlySet<number> {
    const normalized = normalizeKnownWordForLookup(text);
    if (normalized.length === 0) return NO_MATCH;

    const knownReadings = this.wordReadingNoteIds.get(normalized);
    if (knownReadings) {
      const normalizedReading =
        typeof reading === 'string' ? normalizeKnownReadingForLookup(reading) : '';
      if (normalizedReading.length === 0) return unionNoteIds([...knownReadings.values()]);
      return unionNoteIds([
        knownReadings.get(NO_READING_KEY) ?? NO_MATCH,
        knownReadings.get(normalizedReading) ?? NO_MATCH,
      ]);
    }

    // Callers that look up a kanji token's reading (not subtitle text) must
    // opt out of the reading-only fallback: readingNoteIds holds readings of
    // every note including kanji words, so 渓谷's けいこく would match a
    // mined 警告/けいこく.
    if (options?.allowReadingOnlyMatch === false) return NO_MATCH;

    // Reading-only fallback, except for single-kana text: particles and
    // interjections (よ, ね, え…) would otherwise borrow the reading of an
    // unrelated note (夜「よ」, 絵「え」) and count as known.
    const hiragana = convertKatakanaToHiragana(normalized);
    if ([...hiragana].length === 1) return NO_MATCH;
    return this.readingNoteIds.get(hiragana) ?? NO_MATCH;
  }
}

function addNoteId(index: Map<string, Set<number>>, key: string, noteId: number): void {
  const noteIds = index.get(key);
  if (noteIds) noteIds.add(noteId);
  else index.set(key, new Set([noteId]));
}

function removeNoteId(index: Map<string, Set<number>>, key: string, noteId: number): void {
  const noteIds = index.get(key);
  if (!noteIds) return;
  noteIds.delete(noteId);
  if (noteIds.size === 0) index.delete(key);
}

function unionNoteIds(sets: ReadonlyArray<ReadonlySet<number>>): ReadonlySet<number> {
  const nonEmpty = sets.filter((set) => set.size > 0);
  if (nonEmpty.length <= 1) return nonEmpty[0] ?? NO_MATCH;
  return new Set(nonEmpty.flatMap((set) => [...set]));
}
