import { randomUUID } from 'node:crypto';
import { detectImageContentType, readCoverImage } from '../../core/services/cover-thumbnail';
import { libraryDescription, lookupTitle } from '../../shared/library-media';
import { createAuthorizationHeader, ticksToSeconds } from '../../core/services/jellyfin';
import { normalizeTitleIdentity } from '../../core/utils/title-normalization';
import type { JellyfinCard } from '../../home/types';
import type { webTarget } from './jellyfin-login';

type Target = NonNullable<ReturnType<typeof webTarget>>;
interface Item {
  Id: string;
  ServerId?: string;
  Type: string;
  Name: string;
  ProductionYear?: number;
  Overview?: string;
  SeriesId?: string;
  SeriesName?: string;
  ParentIndexNumber?: number;
  IndexNumber?: number;
  LocationType?: string;
  RunTimeTicks?: number;
  UserData?: {
    PlaybackPositionTicks?: number;
    PlayedPercentage?: number;
    LastPlayedDate?: string;
    Played?: boolean;
  };
}

const validId = (value: unknown): value is string =>
  typeof value === 'string' && /^[\w-]+$/.test(value);

// One failed request leaves a gap. It is an error only when nothing got through.
function settled(results: PromiseSettledResult<Item[]>[]) {
  if (results.length && results.every((result) => result.status === 'rejected'))
    throw new Error('Jellyfin items unavailable');
  return results.map((result) => (result.status === 'fulfilled' ? result.value : []));
}

function lastPlayed(item: Item) {
  return Date.parse(item.UserData?.LastPlayedDate ?? '') || 0;
}

// Each signed-in account gets its own opaque keys. Only items on the current
// shelves can be opened or played, and credentials stay in the main process.
export function createJellyfinShelves(target: Target, request = fetch) {
  if (!target.userId || !target.accessToken) return;
  const { userId, accessToken } = target;
  const prefix = 'jellyfin:' + randomUUID() + ':';
  const controller = new AbortController();
  const headers = { Authorization: createAuthorizationHeader(target.client, accessToken) };
  let entries = new Map<string, { id: string; serverId?: string; itemId?: string }>();
  const posters = new Map<string, Promise<string | null>>();
  function get(path: string) {
    return request(target.base + path, {
      headers,
      redirect: 'error',
      signal: AbortSignal.any([controller.signal, AbortSignal.timeout(6000)]),
    });
  }
  async function list(path: string, params: Record<string, string>): Promise<Item[]> {
    const query = new URLSearchParams({
      UserId: userId,
      EnableTotalRecordCount: 'false',
      EnableUserData: 'true',
      EnableImages: 'false',
      Fields: 'Overview',
      ...params,
    });
    const response = await get(path + '?' + query);
    if (!response.ok) throw new Error('Jellyfin items unavailable');
    const { Items } = (await response.json()) as { Items: Item[] };
    return Array.isArray(Items)
      ? Items.filter((item) => validId(item?.Id) && item.LocationType !== 'Virtual')
      : [];
  }
  async function shelf(path: string, filters: Record<string, string>, limit = 24) {
    const params = { ...filters, Limit: String(limit) };
    const groups = settled(
      await Promise.allSettled(
        target.homeLibraryIds.map((id) =>
          list(path, id === '*' ? params : { ...params, ParentId: id }),
        ),
      ),
    );
    if (groups.length === 1) return groups[0]!;
    // Interleave by position so a large library can't fill the entire row.
    const items: Item[] = [];
    for (let rank = 0; rank < limit && items.length < limit; rank++) {
      for (const group of groups) {
        const item = group[rank];
        if (item) items.push(item);
      }
    }
    return items.slice(0, limit);
  }
  async function load() {
    const shelves = await Promise.allSettled([
      shelf('/UserItems/Resume', { IncludeItemTypes: 'Movie,Episode', MediaTypes: 'Video' }),
      shelf('/Shows/NextUp', { EnableResumable: 'false' }),
      shelf(
        '/Items',
        {
          Recursive: 'true',
          IncludeItemTypes: 'Series,Movie',
          Filters: 'IsUnplayed',
          SortBy: 'Random',
        },
        48,
      ),
    ]);
    if (shelves.every((result) => result.status === 'rejected')) entries = new Map();
    const [resume, next, suggestions] = settled(shelves) as [Item[], Item[], Item[]];
    // A later episode's production year can differ from its series premiere.
    const seriesYears = new Map<string, number>();
    const seriesPlayed = new Map<string, number>();
    const seriesIds = new Set<string>();
    for (const item of [...resume, ...next]) {
      if (item.Type === 'Episode' && validId(item.SeriesId)) seriesIds.add(item.SeriesId);
    }
    if (seriesIds.size) {
      const series = await list('/Items', {
        Ids: [...seriesIds].join(','),
        IncludeItemTypes: 'Series',
        Fields: '',
      }).catch(() => []);
      for (const item of series) {
        if (item.Type !== 'Series') continue;
        if (item.ProductionYear) seriesYears.set(item.Id, item.ProductionYear);
        if (lastPlayed(item)) seriesPlayed.set(item.Id, lastPlayed(item));
      }
    }
    // Next Up describes an unwatched episode. Some servers only date the
    // previously played episode, so batch the fallback by library, not by show.
    if (
      next.some(
        (item) => validId(item.SeriesId) && !lastPlayed(item) && !seriesPlayed.has(item.SeriesId),
      )
    ) {
      const recent = await shelf(
        '/Items',
        {
          Recursive: 'true',
          IncludeItemTypes: 'Episode',
          Filters: 'IsPlayed',
          SortBy: 'DatePlayed',
          SortOrder: 'Descending',
          Fields: '',
        },
        100,
      ).catch(() => []);
      for (const item of recent) {
        const id = item.SeriesId;
        if (id && seriesIds.has(id) && lastPlayed(item) > (seriesPlayed.get(id) ?? 0))
          seriesPlayed.set(id, lastPlayed(item));
      }
    }
    const cards: JellyfinCard[] = [];
    const current: typeof entries = new Map();
    function add(item: Item, watching: boolean) {
      const episode = item.Type === 'Episode';
      if (item.Type !== 'Movie' && item.Type !== (watching ? 'Episode' : 'Series')) return;
      const id = episode ? item.SeriesId : item.Id;
      const title = episode ? item.SeriesName : item.Name;
      if (!validId(id) || typeof title !== 'string' || !title.trim()) return;
      const key = prefix + id;
      const data = item.UserData;
      if (
        current.has(key) ||
        (!watching &&
          (data?.Played ||
            data?.PlayedPercentage ||
            data?.PlaybackPositionTicks ||
            data?.LastPlayedDate))
      )
        return;
      current.set(key, {
        id,
        serverId: item.ServerId,
        itemId: item.Type === 'Series' ? undefined : item.Id,
      });
      const identity = lookupTitle(title);
      cards.push({
        key,
        title,
        matchKey: normalizeTitleIdentity(identity.title),
        format: item.Type === 'Movie' ? 'Movie' : 'Series',
        year: (episode ? seriesYears.get(id) : item.ProductionYear) ?? identity.year ?? undefined,
        description:
          typeof item.Overview === 'string'
            ? (libraryDescription(item.Overview) ?? undefined)
            : undefined,
        progress: watching
          ? {
              key,
              started: lastPlayed(item) || (episode && seriesPlayed.get(id)) || 0,
              start: ticksToSeconds(data?.PlaybackPositionTicks ?? 0),
              duration: ticksToSeconds(item.RunTimeTicks ?? 0),
              category: episode ? 'episode' : 'movie',
              season: item.ParentIndexNumber ?? null,
              episode: item.IndexNumber ?? null,
            }
          : undefined,
      });
    }
    for (const item of resume) add(item, true);
    for (const item of next) add(item, true);
    for (const item of suggestions) add(item, false);
    entries = current;
    for (const key of posters.keys()) if (!entries.has(key)) posters.delete(key);
    return cards;
  }
  async function image(id: string) {
    const response = await get('/Items/' + id + '/Images/Primary?maxWidth=448&format=Jpg');
    const bytes = await readCoverImage(response);
    return 'data:' + detectImageContentType(bytes) + ';base64,' + bytes.toString('base64');
  }
  return {
    load,
    dispose: () => controller.abort(),
    details: (key: string) => entries.get(key),
    poster(key: string) {
      const entry = entries.get(key);
      if (!entry) return null;
      const cached = posters.get(key);
      if (cached) return cached;
      const result = image(entry.id).catch(() => {
        if (posters.get(key) === result) posters.delete(key);
        return null;
      });
      posters.set(key, result);
      return result;
    },
    async playable(key: string) {
      const entry = entries.get(key);
      if (!entry) throw new Error('Jellyfin title unavailable.');
      if (entry.itemId) return entry.itemId;
      const episodes = await list('/Shows/' + entry.id + '/Episodes', {
        IsMissing: 'false',
        Fields: '',
        Limit: '100',
      });
      const first = episodes.find((item) => item.ParentIndexNumber !== 0) ?? episodes[0];
      if (!first) throw new Error('No playable episodes found.');
      return first.Id;
    },
  };
}
