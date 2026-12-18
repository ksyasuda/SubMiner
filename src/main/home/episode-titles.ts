import { isDeepStrictEqual } from 'node:util';
import { lookupTitle, usableEpisodeTitle } from '../../shared/library-media';
import { normalizeTitleIdentity } from '../../core/utils/title-normalization';
import {
  TmdbApiKeyMissingError,
  type TmdbSeasonClient,
} from '../../core/services/tmdb/tmdb-client';
import type { EpisodeTitles, Show } from '../../home/types';

export const UNMATCHED_RETRY_MS = 7 * 86400000;
export type EpisodeClient = Pick<TmdbSeasonClient, 'search' | 'getSeason'>;
type Link = Pick<EpisodeTitles, 'tmdbId' | 'season' | 'manual' | 'firstEpisode'>;

export function missingSeasons(show: Show) {
  const missing = new Set<number>();
  for (const ep of show.episodes) {
    if (ep.offline || ep.category !== 'episode' || ep.label || !ep.episode || ep.episode < 1)
      continue;
    const season = ep.season ?? 1;
    const cached = show.episodeTitles?.[season];
    if (!cached || (!cached.titles[ep.episode] && cached.retryAt <= Date.now()))
      missing.add(season);
  }
  return missing;
}

// Several standalone releases can be arcs of the same TMDB Specials season.
// Reuse its title map for this scan, never the full TMDB response.
export function batchClient(client: EpisodeClient): EpisodeClient {
  const specials = new Map<number, Map<number, string> | null>();
  return {
    search: (query, signal) => client.search(query, signal),
    async getSeason(id, season, signal) {
      if (season === 0 && specials.has(id)) return specials.get(id)!;
      const result = await client.getSeason(id, season, signal);
      if (season === 0) specials.set(id, result);
      return result;
    },
  };
}

function seriesName(show: Show) {
  return (show.seriesDetails?.name || show.details?.name || show.title)
    .replace(/\s+\(?v\d+\)?$/i, '')
    .replace(/×/g, 'x');
}

async function findSeries(client: EpisodeClient, show: Show, signal: AbortSignal) {
  const details = show.seriesDetails ?? show.details;
  if (details?.kind === 'live_action' && details.format === 'TV' && details.providerId)
    return { id: details.providerId, specials: false };
  if (details?.format === 'MOVIE') return null;
  const { title: name, year } = lookupTitle(seriesName(show));
  const expectedYear = details?.year ?? year;
  const normalized = normalizeTitleIdentity(name);
  const hits = (await client.search(name, signal)).filter(
    (hit) =>
      hit.tmdbType === 'tv' &&
      (!expectedYear || !hit.year || hit.year === expectedYear) &&
      (!details?.kind || hit.isAnimation === (details.kind === 'anime')),
  );
  const exact = hits.filter((hit) =>
    [hit.title, hit.originalTitle].some(
      (title) => normalizeTitleIdentity(lookupTitle(title).title.replace(/×/g, 'x')) === normalized,
    ),
  );
  const animated = hits.filter((hit) => hit.isAnimation);
  const standalone = show.episodes.every((ep) => ep.season === null);
  // An unclassified standalone anime can share its name with a live-action show.
  // Accept the animated parent only if the Specials list proves the entire arc.
  if (
    standalone &&
    animated.length === 1 &&
    !exact.some((hit) => hit.isAnimation) &&
    (!exact.length || !details?.year)
  )
    return {
      id: animated[0]!.tmdbId,
      specials: true,
      fallback: exact.length === 1 ? exact[0]!.tmdbId : undefined,
    };
  if (exact.length === 1) {
    const hit = exact[0]!;
    return { id: hit.tmdbId, specials: false };
  }
  return null;
}

function arcKey(name: string) {
  // Translate only established arc aliases, never arbitrary words in a series name.
  return normalizeTitleIdentity(name)
    .replace(/^nekomonogatari black$/, 'nekomonogatari kuro')
    .replace(/^nekomonogatari white$/, 'nekomonogatari shiro');
}

function arcStart(show: Show, remote: Map<number, string>, count: number) {
  const key = arcKey(seriesName(show));
  const candidates = [...remote]
    .filter(([, title]) => title.includes(':') && arcKey(title.split(':')[0]!) === key)
    .sort(([a], [b]) => a - b);
  // An extra special can share the prefix. Only set it aside for a complete numbered run.
  const matches =
    candidates.length === count
      ? candidates
      : candidates.filter(([, title]) => /\(\d+\)$/.test(title));
  const first = matches[0]?.[0];
  if (!first || count < 2 || matches.length !== count) return null;
  const partName = matches[0]![1].replace(/\s*\(1\)$/, '');
  for (const [i, [n, name]] of matches.entries()) {
    const part = /\((\d+)\)$/.exec(name);
    if (n !== first + i || (part && Number(part[1]) !== i + 1)) return null;
    if (candidates.length !== count && name.replace(/\s*\(\d+\)$/, '') !== partName) return null;
  }
  return first;
}

// Some releases split a single TMDB season and include both numbers, e.g. S02E02 - 014.
function absoluteStart(local: Show['episodes']) {
  if (!local.some((ep) => ep.label)) return null;
  let offset: number | undefined;
  for (const ep of local) {
    const file = ep.path.split(/[\\/]/).pop()!;
    const match = /(?:\b|_)S(\d+)E(\d+)\s*[-–]\s*(\d{1,4})\s+[-–]\s+/i.exec(file);
    if (!match || Number(match[1]) !== ep.season || Number(match[2]) !== ep.episode) return null;
    const delta = Number(match[3]) - ep.episode;
    if (delta <= 0 || (offset !== undefined && offset !== delta)) return null;
    offset = delta;
  }
  return offset === undefined ? null : offset + 1;
}

function episodeKey(title: string) {
  return normalizeTitleIdentity(title.replace(/['’]/g, ''));
}

// A newly labeled copy can invalidate a previously complete automatic match,
// even when online lookups are disabled.
export function conflictingTitles(show: Show) {
  const updates = new Map<number, EpisodeTitles>();
  for (const ep of show.episodes) {
    if (ep.category !== 'episode' || !ep.episode || !ep.label) continue;
    const season = ep.season ?? 1;
    const cached = show.episodeTitles?.[season];
    const title = cached?.titles[ep.episode];
    if (!cached || cached.manual || !title || episodeKey(title) === episodeKey(ep.label)) continue;
    const entry = updates.get(season) ?? { ...cached, titles: { ...cached.titles }, retryAt: 0 };
    delete entry.titles[ep.episode];
    updates.set(season, entry);
  }
  return updates;
}

export async function loadTitles(
  client: EpisodeClient,
  show: Show,
  season: number,
  link: Link,
  signal?: AbortSignal,
): Promise<EpisodeTitles> {
  const local = show.episodes.filter(
    (ep) =>
      ep.category === 'episode' && (ep.season ?? 1) === season && ep.episode && ep.episode > 0,
  );
  const copies = new Map<number, typeof local>();
  for (const ep of local) {
    const n = ep.episode!;
    const group = copies.get(n);
    if (group) group.push(ep);
    else copies.set(n, [ep]);
  }
  const numbers = [...copies.keys()];
  let remote = link.tmdbId ? await client.getSeason(link.tmdbId, link.season, signal) : null;
  if (link.tmdbId && !link.manual && season > 1 && (!remote || link.season === 1)) {
    const start = absoluteStart(local);
    if (start && link.season !== 1) remote = await client.getSeason(link.tmdbId, 1, signal);
    if (
      start &&
      remote &&
      local.every((ep) => {
        if (!ep.label) return true;
        const title = usableEpisodeTitle(remote?.get(start + ep.episode! - 1));
        const expected = title && episodeKey(title);
        return expected && expected === episodeKey(ep.label);
      })
    ) {
      link = { ...link, season: 1, firstEpisode: start };
    } else {
      remote = null;
    }
  }
  const titles: Record<number, string> = {};
  const first =
    remote && !link.manual && link.season === 0
      ? numbers.every((n) => n <= numbers.length)
        ? arcStart(show, remote, numbers.length)
        : null
      : link.firstEpisode;
  if (remote && first) {
    const nameAt = (n: number) => remote.get(n + first - 1);
    const fits = numbers.every((n) => nameAt(n) !== undefined);
    const standalone = local.some((ep) => ep.season === null);
    const compatible = fits && (!standalone || link.season === 0 || numbers.length === remote.size);
    const overlapping = numbers.length !== local.length;
    if (link.manual || compatible || (overlapping && !standalone)) {
      for (const [n, group] of copies) {
        if (group.every((ep) => ep.label)) continue;
        const name = usableEpisodeTitle(nameAt(n));
        if (!name) continue;
        // An extra episode need not invalidate other numbers when each has
        // independent confirmation from a locally titled copy.
        if (!link.manual && overlapping) {
          const labels = group.flatMap((ep) => ep.label || []);
          const expected = episodeKey(name);
          if (
            !expected ||
            !labels.length ||
            !labels.every((label) => episodeKey(label) === expected)
          )
            continue;
        }
        titles[n] = name;
      }
    }
  }
  const incomplete = local.some((ep) => !ep.label && !titles[ep.episode!]);
  return {
    ...link,
    firstEpisode: first ?? 1,
    tmdbId: link.manual || Object.keys(titles).length ? link.tmdbId : null,
    titles,
    retryAt: incomplete ? Date.now() + UNMATCHED_RETRY_MS : 0,
  };
}

export async function fillEpisodeTitles(
  client: EpisodeClient,
  show: Show,
  signal: AbortSignal,
  save: (season: number, entry: EpisodeTitles) => void,
) {
  let search: ReturnType<typeof findSeries> | undefined;
  let failure: unknown;
  for (const season of missingSeasons(show)) {
    const old = show.episodeTitles?.[season];
    let entry: EpisodeTitles;
    try {
      const automatic = old?.tmdbId ? null : await (search ??= findSeries(client, show, signal));
      signal.throwIfAborted();
      const link = old?.tmdbId
        ? old
        : {
            tmdbId: automatic?.id ?? null,
            season: automatic?.specials ? 0 : season,
            manual: false,
            firstEpisode: 1,
          };
      entry = await loadTitles(client, show, season, link, signal);
      if (!entry.tmdbId && automatic?.fallback && !signal.aborted) {
        entry = await loadTitles(
          client,
          show,
          season,
          { ...link, tmdbId: automatic.fallback, season },
          signal,
        );
      }
    } catch (error) {
      if (signal.aborted) return;
      if (error instanceof TmdbApiKeyMissingError) throw error;
      if (isDeepStrictEqual(old, show.episodeTitles?.[season]))
        save(season, {
          tmdbId: null,
          season,
          manual: false,
          firstEpisode: 1,
          titles: {},
          ...old,
          retryAt: Date.now() + 15 * 60000,
        });
      failure ??= error;
      continue;
    }
    if (signal.aborted) return;
    if (!isDeepStrictEqual(old, show.episodeTitles?.[season])) continue;
    if (old?.manual && old.tmdbId) entry.titles = { ...old.titles, ...entry.titles };
    save(season, entry);
  }
  if (failure) throw failure;
}
