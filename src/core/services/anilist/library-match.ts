import { normalizeTitleIdentity } from '../../utils/title-normalization';
import { lookupTitle } from '../../../shared/library-media';
import type { AnilistSeasonMedia } from './season-resolver';

export type LibraryFormat = 'movie' | 'series';
export interface LibraryMatch {
  format?: LibraryFormat;
  allowSubtitle?: boolean;
  onAmbiguous?: () => void;
}

// Bounded edit distance keeps a small typo in a long title matchable without
// allowing short aliases or a missing sequel number to select another work.
function similarity(a: string, b: string) {
  if (!a || !b) return 0;
  if (a === b) return 1;
  const size = Math.max(a.length, b.length);
  if (
    size > 256 ||
    Math.min(a.length, b.length) < 9 ||
    Math.abs(a.length - b.length) > size * 0.2 ||
    a.match(/\d+/g)?.join(',') !== b.match(/\d+/g)?.join(',')
  )
    return 0;
  let row = Array.from({ length: b.length + 1 }, (_, i) => i);
  for (let i = 1; i <= a.length; i++) {
    const next = [i];
    for (let j = 1; j <= b.length; j++)
      next.push(
        Math.min(row[j]! + 1, next[j - 1]! + 1, row[j - 1]! + Number(a[i - 1] !== b[j - 1])),
      );
    row = next;
  }
  return 1 - row[b.length]! / size;
}

export function libraryAnchor(
  title: string,
  candidates: AnilistSeasonMedia[],
  options: LibraryMatch,
) {
  const target = normalizeTitleIdentity(title);
  const ranked = candidates
    .filter(({ format }) => {
      if (!format || !options.format) return true;
      return options.format === 'movie'
        ? format === 'MOVIE'
        : ['TV', 'TV_SHORT', 'ONA', 'OVA'].includes(format);
    })
    .map((media) => {
      const titles = [
        media.title?.english,
        media.title?.romaji,
        media.title?.native,
        ...(media.synonyms ?? []),
      ];
      const score = titles.reduce<number>(
        (best, name) =>
          name
            ? Math.max(best, similarity(target, normalizeTitleIdentity(lookupTitle(name).title)))
            : best,
        0,
      );
      return { media, score };
    })
    .sort((a, b) => b.score - a.score);
  const best = ranked[0];
  if (!best) return null;
  if (best.score < 0.9) {
    // Stats users often omit the subtitle. Require a single compatible result
    // and a complete title before the colon, never a partial word or sequel.
    if (!options.allowSubtitle || target.length < 6) return null;
    const prefixes = ranked.filter(({ media }) =>
      Object.values(media.title ?? {}).some((name) => {
        const parts = name?.split(/[:：]/, 2);
        return parts?.[1] && normalizeTitleIdentity(parts[0]!) === target;
      }),
    );
    if (prefixes.length !== 1) return null;
    const { media } = prefixes[0]!;
    const { english, romaji, native } = media.title ?? {};
    return [english, romaji, native].some((name) => {
      const parts = name?.split(/[:：]/, 2);
      return (
        parts?.[1] &&
        normalizeTitleIdentity(parts[0]!) === target &&
        !/\d|\b(?:season|part|cour|II|III|IV)\b/i.test(parts[1])
      );
    })
      ? media
      : null;
  }
  const second = ranked[1];
  if (second && (best.score === 1 ? second.score === 1 : best.score - second.score < 0.08)) {
    options.onAmbiguous?.();
    return null;
  }
  return best.media;
}
