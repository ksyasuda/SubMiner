import type { MergedToken, NPlusOneMatchMode } from '../../../types';
import { isKanaChar, normalizeKana } from './token-classification';

/** What the known-word check reads from a token, or from a word stored in the stats database. */
export type KnownWordToken = Pick<
  MergedToken,
  'surface' | 'headword' | 'reading' | 'headwordReading'
>;

export interface KnownWordLookup {
  text: string;
  reading?: string;
  options?: { allowReadingOnlyMatch?: boolean };
}

// Furigana-derived readings can be partial (kanji readings only, e.g. まあ for
// 待ち合わせてる); matching those against known words produces false positives,
// so the reading fallback requires a reading that plausibly covers the surface:
// at least as many characters as the surface, with the surface's kana appearing
// in order within the reading.
export function isCompleteReadingForSurface(surface: string, reading: string): boolean {
  const surfaceChars = [...normalizeKana(surface)];
  const readingChars = [...normalizeKana(reading)];
  if (readingChars.length < surfaceChars.length) {
    return false;
  }

  let cursor = 0;
  for (const char of surfaceChars) {
    if (!isKanaChar(char)) {
      continue;
    }
    const foundAt = readingChars.indexOf(char, cursor);
    if (foundAt === -1) {
      return false;
    }
    cursor = foundAt + 1;
  }
  return true;
}

function resolveCompleteTokenReading(token: KnownWordToken): string | undefined {
  const reading = token.reading.trim();
  return reading && isCompleteReadingForSurface(token.surface, reading) ? reading : undefined;
}

// Reading to disambiguate the known-word text match, or undefined when the
// token has no reading that describes the match text: in headword mode an
// inflected surface's reading does not match the dictionary form's reading,
// and partial furigana readings (see isCompleteReadingForSurface) would cause
// false negatives. Undefined falls back to text-only matching (fail-open).
function resolveMatchReading(
  token: KnownWordToken,
  matchMode: NPlusOneMatchMode,
): string | undefined {
  if (matchMode === 'headword') {
    const headwordReading = token.headwordReading?.trim();
    if (headwordReading) return headwordReading;
    if (token.surface !== token.headword) return undefined;
  }
  return resolveCompleteTokenReading(token);
}

/**
 * The lookups that decide whether a token is known, in priority order: it is
 * known when any of them matches. Overlay highlighting, maturity tiers and
 * stats all go through here so they can't disagree.
 */
export function getKnownWordLookups(
  token: KnownWordToken,
  matchMode: NPlusOneMatchMode,
): KnownWordLookup[] {
  const text = matchMode === 'surface' ? token.surface : token.headword;
  const matchReading = resolveMatchReading(token, matchMode);
  const lookups: KnownWordLookup[] = text ? [{ text, reading: matchReading }] : [];

  // Words mined in kana (token 大体, mined word だいたい; token 食べた, mined
  // word たべる). The reading must only match mined word texts: the cache's
  // reading-only index would let any kanji token match an unrelated note that
  // shares its reading (渓谷/けいこく vs a mined 警告/けいこく). Without a
  // dictionary-form reading, the surface's own counts only if it can also be read
  // for the headword (ください for 下さい): an inflected form can spell another
  // word (帰って vs a mined かえって).
  const surfaceReading = resolveCompleteTokenReading(token);
  const kanaReading =
    matchReading ??
    (surfaceReading && isCompleteReadingForSurface(token.headword, surfaceReading)
      ? surfaceReading
      : undefined);
  if (kanaReading && kanaReading !== text.trim()) {
    lookups.push({ text: kanaReading, options: { allowReadingOnlyMatch: false } });
  }
  return lookups;
}
