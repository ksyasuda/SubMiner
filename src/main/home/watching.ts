import type { Episode, EpisodeProgress, Show, WatchingItem } from '../../home/types';
import { normalizeTitleIdentity } from '../../core/utils/title-normalization';
import { libraryCategory } from '../../shared/library-media';

export interface Playback {
  key: string;
  path: string;
  session: string;
  started: number;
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

// Sessions are newest first. Use the full progress map to skip watched episodes
// even after their sessions expire.
export function playbackTargets(
  shows: Map<string, Show>,
  { playback, progress }: { playback: Playback[]; progress: ReadonlyMap<string, EpisodeProgress> },
) {
  const seen = new Set<string>();
  const items: WatchingItem[] = [];
  for (const { key, path, session, started, dismissed } of playback) {
    if (seen.has(key)) continue;
    const show = shows.get(key);
    const current = show?.episodes.find((ep) => ep.path === path);
    if (!show || !current || current.category === 'credits') continue;
    const done = progress.get(path) === 'completed';
    if (done && (current.category !== 'episode' || current.episode === null)) continue;
    // A finished finale must also suppress older partial episodes.
    seen.add(key);
    const target = done
      ? show.episodes
          .filter(
            (ep) =>
              ep.category === 'episode' &&
              ep.episode !== null &&
              compareEpisodes(ep, current) > 0 &&
              progress.get(ep.path) !== 'completed',
          )
          .sort(compareEpisodes)[0]
      : current;
    if (!target) continue;
    const position = progress.get(target.path);
    items.push({
      ...target,
      key,
      session,
      started,
      dismissed,
      ...(typeof position === 'object' ? position : { start: 0, duration: 0 }),
    });
  }
  return items;
}
