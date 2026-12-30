import { PartOfSpeech, type MergedToken } from '../../../types';
import {
  isGrammaticalKanaPhrase,
  shouldExcludeTokenFromVocabularyPersistence,
} from '../tokenizer/annotation-stage';
import { isProperNoun } from './countable-words';

export interface VocabularyVisibilityRow {
  word: string | null;
  headword: string | null;
  reading?: string | null;
  headwordReading?: string | null;
  isName?: number | boolean;
  partOfSpeech?: string | null;
  pos1?: string | null;
  pos2?: string | null;
  pos3?: string | null;
  frequencyRank?: number | null;
}

function toVocabularyToken(row: VocabularyVisibilityRow): MergedToken {
  const word = row.word ?? '';
  const headword = row.headword ?? word;
  const partOfSpeech =
    row.partOfSpeech && Object.values(PartOfSpeech).includes(row.partOfSpeech as PartOfSpeech)
      ? (row.partOfSpeech as PartOfSpeech)
      : PartOfSpeech.other;

  return {
    surface: word,
    reading: row.reading ?? '',
    headword,
    headwordReading: row.headwordReading ?? '',
    startPos: 0,
    endPos: word.length,
    partOfSpeech,
    pos1: row.pos1 ?? '',
    pos2: row.pos2 ?? '',
    pos3: row.pos3 ?? '',
    frequencyRank: row.frequencyRank ?? undefined,
    isMerged: false,
    isKnown: false,
    isNPlusOneTarget: false,
  };
}

/**
 * True when a stored form is vocabulary and not grammar or noise. Names are
 * vocabulary here so they can be listed; countableWordSql leaves them out of counts.
 */
export function isVocabularyStatsRowVisible(row: VocabularyVisibilityRow): boolean {
  if (!(row.word?.trim() || row.headword?.trim())) return false;
  // MeCab's tags for a character name describe an unrelated parse (かぐや as a verb).
  // Its own proper noun guesses include noise such as だー, so those are still filtered.
  if (row.isName && !isProperNoun(row.pos2)) return true;
  const token = toVocabularyToken(row);
  return !shouldExcludeTokenFromVocabularyPersistence(token) && !isGrammaticalKanaPhrase(token);
}
