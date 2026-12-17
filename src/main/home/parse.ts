import {
  cleanReleaseTitle,
  numberedRelease,
  filmTitle,
  markReleaseYear,
} from '../../shared/library-media';
import { execFile } from 'node:child_process';
import path from 'node:path';
import { promisify } from 'node:util';
import { guessAnimeVideoMetadata } from '../../core/services/immersion-tracker/metadata';
import type { Identity } from '../../home/types';

export type Parsed = Identity & { episode: number | null; label?: string };
const run = promisify(execFile);
const episodeMarker = /(?:^|[ ._\-\[])(?:s(\d{1,3})[ ._-]*e|(?<!\[)(\d{1,2})x)(\d{1,4})(?!\d)/i;

export function isVideoExtra(stem: string) {
  if (!/-\s*(?:trailer|featurette|behindthescenes|deletedscene|interview|sample)\d*$/i.test(stem))
    return false;
  // A numbered episode can have a title such as "Interview".
  return !episodeMarker.test(stem) && !numberedRelease(stem) && !/^\d{1,3}\s+-/.test(stem);
}

export function folderEpisodes(files: string[]) {
  const marked = new Set<number>();
  const plain = new Map<string, number>();
  for (const file of files) {
    const stem = path.parse(file).name;
    const marker = episodeMarker.exec(stem);
    if (marker) {
      marked.add(Number(marker[3]));
    } else {
      const number = /(?:^| - )(\d{1,4})$/.exec(stem);
      if (number) plain.set(file, Number(number[1]));
    }
  }
  const unpaired = new Set<string>();
  if ([...plain.values()].some((n) => marked.has(n))) {
    for (const [file, n] of plain) if (!marked.has(n)) unpaired.add(file);
  }
  return { hasSeason: marked.size > 0, unpaired };
}

// Only used for otherwise untitled MKVs in conflicting season folders.
export async function embeddedTitle(file: string) {
  const result = await run(
    'ffprobe',
    [
      '-v',
      'error',
      '-protocol_whitelist',
      'file',
      '-f',
      'matroska',
      '-probesize',
      '32',
      '-analyzeduration',
      '1',
      '-show_entries',
      'format_tags=title',
      '-of',
      'default=nw=1:nk=1',
      '-i',
      file,
    ],
    { timeout: 4000, maxBuffer: 4096, windowsHide: true },
  ).catch(() => null);
  return embeddedLabel(file, result?.stdout);
}

export function embeddedLabel(file: string, value?: string) {
  const raw = value?.trim();
  if (!raw || raw.length > 256 || /[\r\n]/.test(raw) || raw === path.parse(file).name) return null;
  const cleaned = cleanReleaseTitle(raw);
  const title = raw.startsWith('[') ? cleaned.replace(/^.+? - /, '').trim() : cleaned;
  return !title || /^(?:episode\s*|s\d+e)?\d+$/i.test(title) ? null : title;
}

export function folderName(dir: string) {
  const name = path
    .basename(dir)
    .replace(/\s*\[(?:imdb|tmdb|tvdb|anidb|anilist)(?:id)?[-= ]\w+\]/gi, '')
    .trim();
  return cleanReleaseTitle(name) || path.basename(dir);
}

// Resolve explicit episode markers locally. For "S01E01 - Pilot" the text
// following the marker describes the episode, never the series.
function explicit(file: string, series: string | null, season: number | null): Parsed | null {
  const stem = markReleaseYear(path.parse(file).name);
  const marker = episodeMarker.exec(stem);
  if (!marker) {
    const release = numberedRelease(stem);
    if (release) {
      // Keep decimal recaps out of integer episode lookups and the next-up queue.
      const title = series || release.title;
      return Number.isInteger(release.episode)
        ? { title, season, episode: release.episode }
        : { title, season, episode: null, label: 'Episode ' + release.episode };
    }
    const film = season === null && filmTitle(stem);
    if (film) return { title: film, season, episode: null };
    const cleaned = cleanReleaseTitle(stem);
    // GuessIt otherwise turns title numbers such as SAC_2045 into S20E45.
    if (/^.+\s(?:19|20)\d{2}$/.test(cleaned)) return { title: cleaned, season, episode: null };
    const title = cleanReleaseTitle(series ?? folderName(path.dirname(file)));
    if (cleaned.toLowerCase().startsWith(title.toLowerCase() + ' ')) {
      const suffix = cleaned.slice(title.length).trim();
      const number = /^(\d{1,3})(?:v\d+)?(?:$|[ _-])/.exec(suffix);
      if (number) return { title, season, episode: Number(number[1]) };
      if (/^\d/.test(title) && !/\s\d{2,3}(?:v\d+)?$/i.test(suffix))
        return { title, season, episode: null };
    }
    const numbered = /^(.+?)\s+(\d{2,3})(?:v\d+)?$/i.exec(cleaned);
    if (
      numbered &&
      cleaned.toLowerCase() !== title.toLowerCase() &&
      !/\b(?:season|part|cour)$/i.test(numbered[1]!)
    )
      return { title: numbered[1]!, season, episode: Number(numbered[2]) };
  }
  const bare = /^(?:e(?:p(?:isode)?)?[ ._-]*)?(\d{1,4})(?:$|[ ._-]+-?\s*[^\d].*)/i.exec(stem);
  if (!marker && !bare) {
    // GuessIt can read 1920x1080 as an episode marker in numbered BD releases.
    const trailing =
      series && /[ _-](\d{1,3})(?:v\d+)?[ _-]+[(\[](?=(?:BD|WEB|\d{3,4}[px]))/i.exec(stem);
    if (series && trailing) return { title: series, season, episode: Number(trailing[1]) };
    return null;
  }
  const prefix = marker
    ? stem
        .slice(0, marker.index)
        .replace(/^(?:\[[^\]]+\]\s*)+/, '')
        .replace(/[._]+/g, ' ')
        .replace(/[- ]+$/, '')
        .trim()
    : '';
  if (!marker && !series && stem !== bare?.[1] && !/^ep?\d+/i.test(stem)) return null;
  const parent = path.dirname(file);
  return {
    title: prefix || series || folderName(season !== null ? path.dirname(parent) : parent),
    season: season ?? (marker ? Number(marker[1] ?? marker[2]) : null),
    episode: Number(marker?.[3] ?? bare?.[1]),
  };
}

export async function parseVideos(files: string[], series: string | null, season: number | null) {
  const parsed = new Map<string, Parsed>();
  const rest: string[] = [];
  for (const file of files) {
    const simple = explicit(file, series, season);
    if (simple) parsed.set(file, simple);
    else rest.push(file);
  }
  // GuessIt emits one JSON line per argument. Bound command length and avoid
  // starting a Python process for each episode. Keep Stats' parser and fallback.
  for (let i = 0; i < rest.length; i += 32) {
    const batch = rest.slice(i, i + 32);
    const result = await run(
      'guessit',
      ['--json', '--', ...batch.map((file) => path.basename(file))],
      { timeout: 10000, maxBuffer: 1024 * 1024, windowsHide: true },
    ).catch(() => null);
    const lines = result?.stdout.trim().split(/\r?\n/);
    for (const [index, file] of batch.entries()) {
      const guess = await guessAnimeVideoMetadata(file, null, {
        runGuessit: async () => (lines?.length === batch.length ? lines[index]! : '{}'),
      });
      parsed.set(file, {
        title: guess?.parsedTitle || series || path.parse(file).name,
        season: season ?? guess?.parsedSeason ?? null,
        episode: guess?.parsedEpisode ?? null,
      });
    }
  }
  return parsed;
}
