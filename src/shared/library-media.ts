import { hasVideoExtension } from './video-extensions';

export type LibraryCategory = 'episode' | 'movie' | 'special' | 'credits';

// Prefer explicit episode numbers over digits in a series name or episode subtitle.
export function numberedRelease(stem: string) {
  const match =
    /^(.+?)(?:\s+-\s+(?:ep(?:isode)?[ ._-]*)?|\s+ep(?:isode)?[ ._-]*)(\d{1,4}(?:\.\d+)?)(?:v\d+)?(?=$|[ ._[(\-])/i.exec(
      stem,
    );
  if (!match) return null;
  return { title: cleanReleaseTitle(match[1]!), episode: Number(match[2]) };
}

// Keep release years in catalog keys, but compare them separately during lookup.
export function lookupTitle(title: string) {
  const match = /^(.+?)\s+[\[(]((?:19|20)\d{2})[\])]$/.exec(title.trim());
  return match && !match[1]!.endsWith('-')
    ? { title: match[1]!.trim(), year: Number(match[2]) }
    : { title, year: null };
}

export function filmTitle(stem: string) {
  const lookup = lookupTitle(cleanReleaseTitle(stem));
  return lookup.year ? lookup.title : null;
}

export function libraryCategory(name: string, season?: number | null): LibraryCategory {
  // A numbered TV episode can mention a movie or the credits in its title.
  const marker = /(?:^|[ ._\[-])s(\d+)e\d+/i.exec(name);
  if (marker && Number(marker[1]) > 0) return 'episode';
  const stem = name.replace(/\.[a-z][a-z0-9]{1,5}$/i, '');
  const release = numberedRelease(stem);
  if (release && !Number.isInteger(release.episode)) return 'special';
  // Ignore the episode subtitle in "Show - 05 - Movie Night" and "05 - Movie Night".
  if (release) name = release.title;
  else if (/^(?:ep(?:isode)?[ ._-]*)?\d{1,4}(?:v\d+)?\s+-\s+/i.test(name)) name = '';
  if (
    /(?:^|[ ._\-[(])(?:NC)?(?:OP|ED)(?:\d{1,2}[a-z]?)?(?:v\d+)?(?=$|[ ._\-\])])|\b(?:opening|ending) credits\b/i.test(
      name,
    )
  )
    return 'credits';
  if (release && season !== 0 && !/\bSpecials?$/i.test(release.title)) return 'episode';
  if (season == null && !marker && filmTitle(stem)) return 'movie';
  if (
    /(?:^|[ ._-])(?:movie|gekijouban|trilogy)(?:$|[ ._-])|劇場版/i.test(name) ||
    (!season && /[ ._]I{1,3}[ ._]+-[ ._]+(?=[^ ._\d])/.test(name))
  )
    return 'movie';
  if (season === 0 || marker || /(?:^|[ ._-])Specials?(?=$|[ ._-]+(?:\d|[-.]|$))/i.test(name))
    return 'special';
  return 'episode';
}

// Year detection and cleanup must agree on which tokens describe a release.
const releaseTag =
  /[([]?(?:BD[ ._]?)?(?:\d{3,4}x\d{3,4}|2160p|1080[pi]|720p|480p|4K|WEB[ ._-]?DL|WEBRip|Blu[ ._-]?Ray|BDRip|HEVC|x26[45]|H[ ._]?26[45]|AV1|AAC|FLAC|(?:8|10)bit)/
    .source;
const datedRelease = new RegExp(
  '[ ._]((?:19|20)\\d{2})(?=[ ._]+(?:' + releaseTag + '|s\\d+e\\d+)(?:\\b|_))',
  'i',
);
const releaseSuffix = new RegExp('(?:^|[ -])' + releaseTag + '\\b.*$', 'i');

// Preserve release-year evidence before stripping the quality or episode marker.
// A bare title number such as Tokyo 2040 must survive provider matching.
export function markReleaseYear(title: string) {
  return title.replace(datedRelease, (match, year: string) =>
    Number(year) <= new Date().getFullYear() ? ' (' + year + ')' : match,
  );
}

export function cleanReleaseTitle(title: string) {
  const dot = title.lastIndexOf('.');
  const stem = dot > 0 && hasVideoExtension(title.slice(dot)) ? title.slice(0, dot) : title;
  return (
    markReleaseYear(stem)
      .replace(/^(?:\s*\[[^\]]+\]\s*)+/, '')
      .replace(/\s*\[((?:19|20)\d{2})\]/g, ' ($1)')
      .replace(/\s*\[[^\]]*\]/g, ' ')
      .replace(/[._]+/g, ' ')
      .replace(releaseSuffix, '')
      .replace(/\s+[-–]\s*$/, '')
      .replace(/\s+/g, ' ')
      .trim() || title.trim()
  );
}

export function seasonNumber(name: string) {
  if (/^specials?$/i.test(name)) return 0;
  const ordinal = /^(first|second|third|fourth|fifth)[ ._-]+season$/i.exec(name);
  if (ordinal)
    return ['first', 'second', 'third', 'fourth', 'fifth'].indexOf(ordinal[1]!.toLowerCase()) + 1;
  const match = /^(?:season|s)[ ._-]*(\d{1,3})$/i.exec(name);
  return match ? Number(match[1]) : null;
}

// AniList can return HTML line breaks even with asHtml disabled. Keep the
// renderer on plain text and preserve paragraph breaks in older cached entries.
export function libraryDescription(value: string | null | undefined): string | null {
  return (
    value
      ?.replace(/<br\s*(?:\/\s*)?>[ \t]*\r?\n?/gi, '\n')
      .replace(/<\/p>\s*<p(?:\s[^<>]*)?>/gi, '\n\n')
      .replace(/<\/?(?:i|em|b|strong|p|u|s|span|a)(?:\s[^<>]*)?>/gi, '')
      .replace(/&quot;/g, '"')
      .replace(/&#(?:39|x27);|&apos;/gi, "'")
      .replace(/&amp;/g, '&')
      .replace(/\n{3,}/g, '\n\n')
      .trim() || null
  );
}

export function usableEpisodeTitle(value: string | null | undefined) {
  const title = value?.trim();
  if (!title || /^(?:episode\s*\d+|tba|tbd)$/i.test(title)) return;
  return title;
}

export function localEpisodeLabel(ep: {
  path: string;
  label?: string | null;
  episode: number | null;
}) {
  const label = usableEpisodeTitle(ep.label);
  if (label || ep.episode === null) return label;
  const file = ep.path.split(/[\\/]/).pop() ?? '';
  const stem = file.replace(/\.[^.]+$/, '');
  // Prefer an explicit episode marker over a release's absolute episode number.
  const match =
    /(?:\b|_)S\d+E(\d+)\s*[-–]\s*(?:\d{1,4}\s+[-–]\s+)?(.+)/i.exec(stem) ??
    /(?:^| - )(\d+) [-–] (.+)/.exec(stem);
  if (!match || Number(match[1]) !== ep.episode) return;
  // A leading bracket can be part of the title, as in "[DEBUT STREAM] …".
  const title = match[2]!.trim();
  const tags = title.indexOf('[', 1);
  const cleaned = (tags < 0 ? title : title.slice(0, tags))
    .replace(/[\s.-](?:WEBDL|WEBRip|BluRay|HDTV)-\d{3,4}p(?: Proper|-v\d+)?$/i, '')
    .trim()
    .replace(/^\[[^\]]*\]$/, '');
  return usableEpisodeTitle(cleaned);
}
