import type { Episode, Show, WatchingItem } from '../../home/types';
import { normalizeTitleIdentity } from '../../core/utils/title-normalization';
import { libraryCategory } from '../../shared/library-media';

export interface Playback {
  key: string;
  path: string;
  session: string;
  started: number;
  watched: number;
  start: number;
  duration: number;
  dismissed?: boolean;
}

// The same library may be mounted under different roots. Only map an imported
// session to a local file when the title and episode identify one candidate.
export function localEpisode(
  shows: Map<string, Show>,
  title: string,
  season: number | null,
  episode: number | null,
  source: string,
) {
  const key = normalizeTitleIdentity(title) || title;
  const show = shows.get(key);
  if (!show) return;
  const name = source.split(/[\\/]/).pop();
  if (!name || libraryCategory(name, season) === 'credits') return;
  const candidates = show.episodes.filter(
    (ep) =>
      (ep.season ?? 1) === (season ?? 1) &&
      ep.episode === episode &&
      (episode === null
        ? ep.path.split(/[\\/]/).pop() === name
        : ep.category === libraryCategory(name, season)),
  );
  if (candidates.length === 1) return { key, path: candidates[0]!.path };
}

function compareEpisodes(a: Episode, b: Episode) {
  return (a.season ?? 1) - (b.season ?? 1) || (a.episode ?? 0) - (b.episode ?? 0);
}

export function isFinished({
  watched,
  duration,
  start,
}: Pick<Playback, 'watched' | 'duration' | 'start'>) {
  return Boolean(watched) || (duration > 0 && start >= duration);
}

// History is newest first. A finished finale must also suppress older partial episodes.
export function playbackTargets(shows: Map<string, Show>, history: Playback[]) {
  const seen = new Set<string>();
  const byPath = new Map(history.map((row) => [row.path, row]));
  function finished(path: string) {
    const row = byPath.get(path);
    return row && isFinished(row);
  }
  const items: WatchingItem[] = [];
  for (const { key, path, session, started, dismissed } of history) {
    if (seen.has(key)) continue;
    const show = shows.get(key);
    const current = show?.episodes.find((ep) => ep.path === path);
    if (!show || !current || current.category === 'credits') continue;
    const done = finished(path);
    if (done && (current.category !== 'episode' || current.episode === null)) continue;
    seen.add(key);
    const target = done
      ? show.episodes
          .filter(
            (ep) =>
              ep.category === 'episode' &&
              ep.episode !== null &&
              compareEpisodes(ep, current) > 0 &&
              !finished(ep.path),
          )
          .sort(compareEpisodes)[0]
      : current;
    if (!target) continue;
    const progress = byPath.get(target.path);
    items.push({
      ...target,
      key,
      session,
      started,
      dismissed,
      start: progress?.start ?? 0,
      duration: progress?.duration ?? 0,
    });
  }
  return items;
}
