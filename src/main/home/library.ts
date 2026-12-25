import { TmdbApiKeyMissingError } from '../../core/services/tmdb/tmdb-client';
import { displayDetails } from '../../core/services/immersion-tracker/library-catalog';
import path from 'node:path';
import { isDeepStrictEqual } from 'node:util';
import { isProviderCover } from '../../core/services/cover-thumbnail';
import { libraryCategory, libraryDescription, localEpisodeLabel } from '../../shared/library-media';
import { watch, type FSWatcher } from 'node:fs';
import { downloadCoverImage } from '../../core/services/anilist/cover-art-fetcher';
import {
  batchClient,
  conflictingTitles,
  fillEpisodeTitles,
  loadTitles,
  missingSeasons,
  UNMATCHED_RETRY_MS,
  type EpisodeClient,
} from './episode-titles';
import type {
  Details,
  EpisodeProgress,
  EpisodeTitles,
  HomeUpdate,
  Identity,
  LibraryStatus,
  Show,
} from '../../home/types';
import { openLibraryStore, type AnimeMetadata, type FileRow, type Info } from './library-store';
import { parseVideos } from './parse';
import { inside, scanFolders, uniqueFolders, type SidecarCache } from './scan';
import { localPoster, type LocalDetails } from './sidecars';
import { playbackTargets } from './watching';

type LibraryDeps = {
  emit: (event: HomeUpdate) => void;
  lookup: (identity: Identity, signal: AbortSignal) => Promise<Details | null>;
  tmdb?: EpisodeClient;
  descriptions?: (ids: number[], signal: AbortSignal) => Promise<AnimeMetadata[]>;
  parse?: typeof parseVideos;
  download?: typeof downloadCoverImage;
  legacyPath?: string;
  beforeWrite?: () => void;
  // False skips live folder updates, leaving explicit scans as the only refresh.
  watchFolders?: boolean;
};

function category(row: FileRow, format?: string | null) {
  const kind = libraryCategory(path.basename(row.path), row.season);
  return kind !== 'credits' && format === 'MOVIE' ? 'movie' : kind;
}

function merge(show: Show, info: Info) {
  const regular = new Set(show.episodes.map((ep) => ep.season ?? 1));
  if (regular.size > 1) regular.delete(0);
  const cardSeason = regular.size === 1 ? [...regular][0]! : 1;
  const soleSeason = show.seasons?.[cardSeason];
  const series = displayDetails(show.title, info);
  show.seriesDetails = soleSeason ? series : undefined;
  show.seasonPosters = info.local.seasonPosters;
  show.details = { ...(soleSeason ?? series) };
  const local = show.seasonPosters?.[cardSeason];
  show.details.poster =
    (show.details.manual && show.details.poster) ||
    (regular.size === 1 && local) ||
    show.details.poster ||
    series.poster ||
    null;
  show.details.description = libraryDescription(show.details.description);
}

export function createLibrary(dbPath: string, deps: LibraryDeps) {
  const store = openLibraryStore(dbPath, deps.legacyPath, deps.beforeWrite);
  const { folders } = store;
  const sidecars: SidecarCache = new Map();
  const watchers = new Map<string, FSWatcher>();
  const queue = new Set<string>();
  const selectedPosters = new Map<string, string>();
  const titleQueue = new Set<string>();
  let nextTitleRetry = Infinity;
  const titlesWithNewFiles = new Set<string>();
  let episodeTitles = store.episodeTitles();
  const missingDescriptions = new Map<string, number[]>();
  const attempted = new Set<number>();
  const changed = new Set<string>();
  const status: LibraryStatus = {
    folders: [...folders],
    online: store.online,
    scanning: false,
    files: 0,
    total: 0,
    pending: 0,
    showMetadataProgress: false,
    warnings: [],
  };
  let files = store.files();
  let shows = new Map<string, Show>();
  let revision = store.version();
  let metadata = store.metadata();
  let seasons = store.seasons();
  let watching: ReturnType<typeof playbackTargets> = [];
  let episodeProgress = new Map<string, EpisodeProgress>();
  let dataVersion = 0;
  let started = new Set<string>();
  function refreshHome(reset = false) {
    const version = store.dataVersion();
    if (!reset && version === dataVersion) return;
    dataVersion = version;
    const history = shows.size
      ? store.history(shows)
      : { started: new Set<string>(), playback: [], progress: new Map<string, EpisodeProgress>() };
    const { started: seen, progress } = history;
    // Send only changed files as playback advances, even if the show's target stays the same.
    const changes = new Map<string, EpisodeProgress | null>();
    for (const [file, state] of progress) {
      if (reset || !isDeepStrictEqual(episodeProgress.get(file), state)) changes.set(file, state);
    }
    if (!reset) {
      for (const file of episodeProgress.keys()) {
        if (!progress.has(file)) changes.set(file, null);
      }
    }
    episodeProgress = progress;
    if (reset || changes.size) deps.emit({ type: 'episodeProgress', changes, reset });
    const next = playbackTargets(shows, history);
    if (reset || seen.size !== started.size || [...seen].some((key) => !started.has(key))) {
      started = seen;
      const keys = [...shows.values()]
        .filter(
          (show) =>
            !seen.has(show.key) &&
            show.episodes.some((ep) => !ep.offline && ep.category !== 'credits'),
        )
        .map((show) => show.key);
      deps.emit({ type: 'discover', keys });
    }
    if (!reset && JSON.stringify(next) === JSON.stringify(watching)) return;
    watching = next;
    deps.emit({ type: 'watching', items: watching });
  }
  function refreshCatalog() {
    const current = store.version();
    if (revision === current) return;
    revision = current;
    metadata = store.metadata();
    seasons = store.seasons();
    episodeTitles = store.episodeTitles();
    for (const [key, show] of shows) {
      const info = metadata.get(key);
      if (!info) continue;
      show.seasons = seasons.get(key);
      show.episodeTitles = episodeTitles.get(key);
      merge(show, info);
      changed.add(key);
    }
  }
  function queueTitles() {
    nextTitleRetry = Infinity;
    if (!deps.tmdb || !status.online) return;
    const now = Date.now();
    for (const [key, show] of shows) {
      if (missingSeasons(show).size) titleQueue.add(key);
      for (const entry of Object.values(show.episodeTitles ?? {})) {
        if (entry.retryAt > now) nextTitleRetry = Math.min(nextTitleRetry, entry.retryAt);
      }
    }
  }
  const poll = setInterval(() => {
    if (closed || status.scanning) return;
    refreshHome();
    if (revision !== store.version()) {
      refreshCatalog();
      publish();
    }
    if (!active && Date.now() >= nextTitleRetry) {
      queueTitles();
      if (titleQueue.size) {
        publish();
        startEnrichment(enrichTitles);
      }
    }
  }, 750);
  poll.unref();
  let timer: NodeJS.Timeout | undefined;
  let closed = false;
  let rescan = false;
  let active: AbortController | undefined;

  function publish(reset = false) {
    if (closed) return;
    status.total = shows.size;
    const pending = [...queue, ...titleQueue];
    status.pending = new Set(pending).size;
    status.showMetadataProgress = pending.some((key) => titlesWithNewFiles.has(key));
    if (reset || changed.size) {
      const batch = reset ? [...shows.values()] : [...changed].map((key) => shows.get(key)!);
      deps.emit({ type: 'shows', shows: batch, reset });
      if (reset) refreshHome(true);
      changed.clear();
    }
    deps.emit({ type: 'status', status: { ...status } });
  }
  function warn(message: string) {
    if (!status.warnings.includes(message)) status.warnings.push(message);
  }
  function scheduleScan() {
    clearTimeout(timer);
    timer = setTimeout(scan, 650);
  }
  const recursive = process.platform === 'win32' || process.platform === 'darwin';
  function observe(dir: string, root: string) {
    if (deps.watchFolders === false) return;
    if (recursive && dir !== root) return;
    if (watchers.has(dir)) return;
    function failed() {
      watchers.get(dir)?.close();
      watchers.delete(dir);
      const warning = 'Live updates unavailable for ' + root + '. Use Rescan.';
      if (!status.warnings.includes(warning)) {
        warn(warning);
        publish();
      }
    }
    try {
      const watcher = watch(dir, { persistent: false, recursive }, (event, name) => {
        if (
          !name?.startsWith('.') &&
          (event === 'rename' || /\.(nfo|png|jpe?g|webp)$/i.test(name ?? ''))
        )
          scheduleScan();
      });
      watchers.set(dir, watcher);
      watcher.on('error', failed);
    } catch {
      failed();
    }
  }

  function missingSeasonPosters(key: string) {
    return Object.values(seasons.get(key) ?? {}).flatMap(
      (remote) => needsPoster({ remote, local: {}, retryAt: null }) ?? [],
    );
  }
  function needsPoster(info: Info) {
    const url = info.remote?.poster;
    return (!info.local.poster || info.remote?.manual) &&
      isProviderCover(url) &&
      !store.hasPoster(url)
      ? url
      : null;
  }

  function needsMatch(info: Info) {
    // Preserve legacy Home hits. Stats can also supply art without identifying a title.
    return info.remote
      ? !info.remote.providerId && (!info.remote.kind || info.remote.manual === false)
      : !(info.local.poster && info.local.description);
  }

  function needsLookup(key: string, info: Info) {
    return missingSeasonPosters(key).length || needsMatch(info) || needsPoster(info);
  }

  // A different title can change while the filesystem or a provider is busy.
  // Retry the in-memory update once against the latest catalog under the revision guard.
  function saveCurrent(save: () => number | null) {
    const saved = save();
    if (saved !== null) return saved;
    refreshCatalog();
    return save();
  }

  function saveTitles(
    show: Show,
    season: number,
    entry: EpisodeTitles | null,
    expected: EpisodeTitles | undefined,
  ) {
    const saved = saveCurrent(() =>
      isDeepStrictEqual(show.episodeTitles?.[season], expected)
        ? store.saveEpisodeTitles(show.key, season, entry, revision)
        : null,
    );
    if (saved === null) {
      if (!status.scanning) publish();
      throw new Error('Library changed. Try again.');
    }
    revision = saved;
    const links = (show.episodeTitles ??= {});
    if (entry) links[season] = entry;
    else delete links[season];
    episodeTitles.set(show.key, links);
    if (entry?.retryAt && status.online) nextTitleRetry = Math.min(nextTitleRetry, entry.retryAt);
    // During indexing the full snapshot follows once all shows have been merged.
    if (!status.scanning) {
      changed.add(show.key);
      publish();
    }
  }

  async function enrich(signal: AbortSignal) {
    // Older Stats matches often include the ID and poster alone. Fill in
    // synopses in pages, without repeating title searches or changing links.
    if (deps.descriptions && missingDescriptions.size) {
      const ids = [...new Set([...missingDescriptions.values()].flat())];
      for (let i = 0; i < ids.length; i += 50) {
        const batch = ids.slice(i, i + 50);
        try {
          const entries = await deps.descriptions(batch, signal);
          if (signal.aborted) return;
          store.saveDescriptions(entries);
          for (const { id } of entries) attempted.add(id);
          refreshCatalog();
        } catch {
          if (signal.aborted) return;
          warn('Some descriptions could not be loaded.');
        }
        for (const [key, pending] of missingDescriptions) {
          if (pending.every((id) => attempted.has(id)) && !needsLookup(key, metadata.get(key)!))
            queue.delete(key);
        }
        publish();
      }
    }
    for (const key of queue) {
      const show = shows.get(key)!;
      refreshCatalog();
      const source = metadata.get(key)!;
      const info = { ...source };
      try {
        if (status.online && needsMatch(info)) {
          const format =
            info.local.format === 'MOVIE' || show.episodes.every((ep) => ep.category === 'movie')
              ? 'movie'
              : info.local.format === 'TV' ||
                  show.episodes.some(
                    (ep) =>
                      ep.category === 'episode' && (ep.episode !== null || ep.season !== null),
                  )
                ? 'series'
                : undefined;
          const details = await deps.lookup(
            { title: show.title, season: null, format, anilistId: info.local.anilistId },
            signal,
          );
          if (signal.aborted) return;
          if (details) info.remote = details;
          info.retryAt = details ? null : Date.now() + UNMATCHED_RETRY_MS;
        }
        const missing = needsPoster(info);
        let posterFailed = false;
        for (const url of new Set([...(missing ? [missing] : []), ...missingSeasonPosters(key)])) {
          if (!status.online && selectedPosters.get(key) !== url) continue;
          const image = await (deps.download ?? downloadCoverImage)(url, signal);
          if (signal.aborted) return;
          if (image) store.savePoster(url, image);
          else posterFailed = true;
        }
        if (posterFailed) info.retryAt = Date.now() + 15 * 60000;
        else if (info.remote && !needsLookup(key, info)) info.retryAt = null;
      } catch {
        if (signal.aborted) return;
        info.retryAt = Date.now() + 15 * 60000;
        warn('Some metadata could not be loaded. Local playback is available.');
      }
      const saved = saveCurrent(() =>
        isDeepStrictEqual(metadata.get(key), source) ? store.saveInfo(key, info, revision) : null,
      );
      selectedPosters.delete(key);
      if (saved !== null) {
        metadata.set(key, info);
        revision = saved;
        merge(show, info);
        changed.add(key);
      }
      queue.delete(key);
      publish();
    }
    await enrichTitles(signal);
  }

  async function enrichTitles(signal: AbortSignal) {
    if (!deps.tmdb) return;
    const client = batchClient(deps.tmdb);
    for (const key of titleQueue) {
      const show = shows.get(key)!;
      try {
        await fillEpisodeTitles(client, show, signal, (season, entry) =>
          saveTitles(show, season, entry, show.episodeTitles?.[season]),
        );
      } catch (error) {
        if (signal.aborted) return;
        if (error instanceof TmdbApiKeyMissingError) {
          titleQueue.clear();
          publish();
          return;
        }
        warn('Some episode titles could not be loaded from TMDB.');
      }
      if (signal.aborted) return;
      titleQueue.delete(key);
      publish();
    }
  }

  async function index() {
    const cancelled = () => closed || rescan;
    const nextFiles = new Map<string, FileRow>();
    const nextShows = new Map<string, Show>();
    const nextMetadata = new Map<string, Info>();
    const artwork = new Map<string, { key: string; file: string; season?: number }>();
    const unreachable = new Set<string>();
    let lastPublish = 0;
    function priorInfo({ key, path: file, season }: FileRow) {
      const prior = files.get(file);
      const previous =
        prior && prior.key !== key && prior.season === season ? metadata.get(prior.key) : undefined;
      return (
        metadata.get(key) ??
        (previous?.remote?.manual ? previous : undefined) ??
        metadata.get(JSON.stringify([key, 1])) ??
        metadata.get(JSON.stringify([key, season]))
      );
    }
    function add(
      row: FileRow,
      local: LocalDetails,
      poster?: string,
      seasonPoster?: string,
      offline = false,
    ) {
      const { key, title, path: file, season, episode } = row;
      if (!files.has(file)) titlesWithNewFiles.add(key);
      nextFiles.set(file, row);
      const show: Show = nextShows.get(key) ?? { key, title, episodes: [] };
      const old = offline || poster || seasonPoster ? priorInfo(row) : undefined;
      const info = nextMetadata.get(key) ?? {
        local: {},
        remote: null,
        retryAt: null,
      };
      if (offline && !nextMetadata.has(key)) info.local = { ...old?.local };
      Object.assign(info.local, local);
      if (poster && !artwork.has(key)) {
        artwork.set(key, { key, file: poster });
        if (old?.local.poster) info.local.poster = old.local.poster;
      }
      if ((seasonPoster || offline) && season !== null) {
        if (seasonPoster)
          artwork.set(JSON.stringify([key, season]), { key, file: seasonPoster, season });
        const priorPoster = old?.local.seasonPosters?.[season];
        if (priorPoster) (info.local.seasonPosters ??= {})[season] = priorPoster;
      }
      show.episodes.push({
        path: file,
        season,
        episode,
        label: localEpisodeLabel(row),
        offline,
        category: category(row, local.format || info.local.format),
      });
      nextShows.set(key, show);
      nextMetadata.set(key, info);
      status.files = nextFiles.size;
      if (Date.now() - lastPublish > 150) {
        publish();
        lastPublish = Date.now();
      }
    }

    const visited = await scanFolders({
      folders,
      previous: files,
      parse: deps.parse ?? parseVideos,
      cancelled,
      observe,
      sidecars,
      mounted: store.mounted,
      add,
      offline: (dir) => {
        unreachable.add(dir);
        warn('Folder unavailable. Keeping saved entries for ' + dir);
      },
    });
    if (cancelled()) return;
    for (const file of sidecars.keys()) {
      if (!nextFiles.has(file)) sidecars.delete(file);
    }
    // A missing share can look like an empty local mount point. Only prune
    // absent paths under directories we could actually inspect.
    for (const dir of unreachable) {
      for (const row of files.values()) {
        if (!nextFiles.has(row.path) && inside(dir, row.path))
          add(row, {}, undefined, undefined, true);
      }
    }
    for (const [dir, watcher] of watchers) {
      if (!visited.has(dir)) {
        watcher.close();
        watchers.delete(dir);
      }
    }
    const committed = saveCurrent(() => {
      const corrected = new Set<string>();
      for (const [key, info] of nextMetadata) {
        const first = nextShows.get(key)!.episodes[0]!;
        const old = priorInfo(nextFiles.get(first.path)!);
        info.remote = old?.remote ?? null;
        info.retryAt = old?.retryAt ?? null;
        if (!info.remote?.manual && info.local.anilistId !== metadata.get(key)?.local.anilistId) {
          if (info.local.anilistId) corrected.add(key);
          info.remote = null;
          info.retryAt = null;
        }
      }
      return store.commit(files, nextFiles, nextMetadata, revision, corrected);
    });
    if (committed === null) {
      scheduleScan();
      return;
    }
    files = nextFiles;
    shows = nextShows;
    // A revision retry can have queued changes for titles removed by this scan.
    changed.clear();
    metadata = store.metadata();
    seasons = store.seasons();
    revision = committed;
    episodeTitles = store.episodeTitles();
    for (const [key, show] of shows) {
      show.seasons = seasons.get(key);
      show.episodeTitles = episodeTitles.get(key);
      for (const [season, entry] of conflictingTitles(show)) {
        saveTitles(show, season, entry, show.episodeTitles?.[season]);
      }
      merge(show, metadata.get(key)!);
    }
    status.artwork = { done: 0, total: artwork.size };
    publish(true);
    for (const { key, file, season } of artwork.values()) {
      if (cancelled()) return;
      const url = await localPoster(file, store.hasPoster, (id, bytes) => {
        if (!cancelled()) store.savePoster(id, bytes);
      });
      if (cancelled()) return;
      status.artwork.done++;
      const saved = saveCurrent(() => {
        const info = metadata.get(key)!;
        if (url === (season === undefined ? info.local.poster : info.local.seasonPosters?.[season]))
          return revision;
        const local = { ...info.local };
        if (season === undefined) local.poster = url;
        else {
          local.seasonPosters = { ...local.seasonPosters };
          if (url) local.seasonPosters[season] = url;
          else delete local.seasonPosters[season];
        }
        const updated = { ...info, local };
        const version = store.saveInfo(key, updated, revision);
        if (version !== null) {
          metadata.set(key, updated);
          merge(shows.get(key)!, updated);
          changed.add(key);
        }
        return version;
      });
      if (saved === null) {
        scheduleScan();
        return;
      }
      revision = saved;
      if (Date.now() - lastPublish > 150) {
        publish();
        lastPublish = Date.now();
      }
    }
    store.prune();
    // A disconnected root has no watcher to signal when the mount returns.
    if (unreachable.size && !timer) timer = setTimeout(scan, 60_000);
    for (const key of selectedPosters.keys()) if (shows.has(key)) queue.add(key);
    queueTitles();
    if (status.online) {
      for (const key of shows.keys()) {
        const info = metadata.get(key)!;
        if (info.retryAt && info.retryAt > Date.now()) continue;
        if (shows.get(key)!.episodes.every((ep) => ep.offline)) continue;
        if (deps.descriptions) {
          const series = info.remote;
          const ids = [series, ...Object.values(seasons.get(key) ?? {})].flatMap((detail) =>
            detail?.kind === 'anime' &&
            detail.providerId &&
            (detail.episodesTotal === undefined ||
              (detail.description == null &&
                (detail !== series || !info.local.description || detail.manual))) &&
            !attempted.has(detail.providerId)
              ? [detail.providerId]
              : [],
          );
          if (ids.length) missingDescriptions.set(key, ids);
        }
        if (needsLookup(key, info) || missingDescriptions.has(key)) queue.add(key);
      }
    }
  }

  function startEnrichment(run: (signal: AbortSignal) => Promise<void>) {
    const controller = new AbortController();
    active = controller;
    void run(controller.signal)
      .catch(() => {
        if (controller.signal.aborted) return;
        warn('Cannot save library metadata.');
        queue.clear();
        titleQueue.clear();
        publish();
      })
      .finally(() => {
        if (active === controller) active = undefined;
      });
  }

  function scan(initial = false) {
    if (closed) return;
    clearTimeout(timer);
    timer = undefined;
    if (status.scanning) {
      if (initial) publish(true);
      rescan = true;
      return;
    }
    active?.abort();
    active = undefined;
    nextTitleRetry = Infinity;
    refreshCatalog();
    queue.clear();
    titleQueue.clear();
    titlesWithNewFiles.clear();
    missingDescriptions.clear();
    rescan = false;
    status.scanning = true;
    status.warnings = [];
    status.files = 0;
    status.folders = [...folders];
    if (!shows.size && files.size) {
      // Make the saved library browsable even while a network mount is waking up.
      for (const row of files.values()) {
        if (![...folders].some((dir) => inside(dir, row.path))) continue;
        const { key, title, path, season, episode } = row;
        const show: Show = shows.get(key) ?? { key, title, episodes: [] };
        const info = metadata.get(key);
        show.episodes.push({
          path,
          season,
          episode,
          label: localEpisodeLabel(row),
          category: category(row, info?.local.format),
        });
        show.seasons = seasons.get(key);
        show.episodeTitles = episodeTitles.get(key);
        shows.set(key, show);
      }
      for (const [key, show] of shows) {
        const info = metadata.get(key);
        if (info) merge(show, info);
      }
      publish(true);
    } else publish(initial);
    void index()
      .catch(() => warn('Scan failed. Check folder permissions and rescan.'))
      .finally(() => {
        status.scanning = false;
        status.artwork = undefined;
        if (closed) return;
        if (rescan) {
          scan();
          return;
        }
        publish(true);
        if (queue.size || titleQueue.size) startEnrichment(enrich);
      });
  }
  function canLink(key: string) {
    return !closed && !status.scanning && shows.has(key) && metadata.has(key);
  }
  return {
    scan,
    importDismissals: store.importDismissals,
    setDismissed(key: string, session: string, dismiss: boolean) {
      if (dismiss && !watching.some((item) => item.key === key && item.session === session))
        throw new Error('This playback session is no longer current.');
      store.setDismissed(key, session, dismiss);
      refreshHome(true);
    },
    continuation: (key: string) => watching.find((item) => item.key === key && !item.offline),
    resumePosition(file: string) {
      refreshHome();
      const state = episodeProgress.get(file);
      return typeof state === 'object' ? state.start : undefined;
    },
    canLink,
    async linkEpisodes(
      key: string,
      season: number,
      tmdbId: number | null,
      tmdbSeason: number,
      firstEpisode = 1,
      signal?: AbortSignal,
    ) {
      const show = shows.get(key);
      if (
        !canLink(key) ||
        !show ||
        !deps.tmdb ||
        !Number.isSafeInteger(season) ||
        season < 1 ||
        !Number.isSafeInteger(firstEpisode) ||
        firstEpisode < 1 ||
        firstEpisode > 9999 ||
        !Number.isSafeInteger(tmdbSeason) ||
        tmdbSeason < 0 ||
        tmdbSeason > 9999 ||
        !show.episodes.some(
          (ep) =>
            ep.category === 'episode' && (ep.season ?? 1) === season && ep.episode && !ep.label,
        )
      )
        throw new Error('No missing episodes for this season. Check the season or rescan.');
      const expected = show.episodeTitles?.[season];
      if (!tmdbId) {
        saveTitles(show, season, null, expected);
        scan();
        return;
      }
      const entry = await loadTitles(
        deps.tmdb,
        show,
        season,
        {
          tmdbId,
          season: tmdbSeason,
          manual: true,
          firstEpisode,
        },
        signal,
      );
      signal?.throwIfAborted();
      if (!canLink(key) || shows.get(key) !== show) throw new Error('Library changed. Try again.');
      if (!Object.keys(entry.titles).length)
        throw new Error('No matching episode numbers and titles. Check the TMDB season.');
      saveTitles(show, season, entry, expected);
    },
    assign(key: string, details: Details | null, season = 1) {
      if (!canLink(key)) throw new Error('Wait for the folder scan to finish and try again.');
      refreshCatalog();
      const info = { ...metadata.get(key)! };
      if (!Number.isSafeInteger(season) || season < 1) throw new Error('Unknown season');
      const selection = details ? { ...details, manual: true } : null;
      if (season > 1) {
        if (!shows.get(key)!.episodes.some((ep) => ep.season === season))
          throw new Error('Unknown season');
        store.assignSeason(key, season, selection, info);
      } else {
        info.remote = selection;
        info.retryAt = null;
        store.saveInfo(key, info, undefined, true);
        metadata.set(key, info);
        merge(shows.get(key)!, info);
      }
      // With automatic lookups off, fetch only the poster the user just picked.
      const requested = selection && needsPoster({ remote: selection, local: {}, retryAt: null });
      if (requested) selectedPosters.set(key, requested);
      else selectedPosters.delete(key);
      changed.add(key);
      scan();
    },
    hasFile: (file: string) => files.has(file) && [...folders].some((dir) => inside(dir, file)),
    poster(key: string, season?: number) {
      const show = shows.get(key);
      if (season === undefined)
        return show?.details?.poster ? store.poster(show.details.poster) : null;
      const scoped = season === 1 ? show?.details : show?.seasons?.[season];
      const url =
        (scoped?.manual && scoped.poster) ||
        show?.seasonPosters?.[season] ||
        scoped?.poster ||
        show?.details?.poster;
      return url ? store.poster(url) : null;
    },
    add(paths: string[]) {
      for (const dir of uniqueFolders([...folders, ...paths])) {
        if (folders.has(dir)) continue;
        store.addFolder(dir);
        folders.add(dir);
      }
      scan();
    },
    remove(dir: string) {
      for (const root of folders) {
        if (path.relative(root, dir) !== '') continue;
        store.removeFolder(root);
        folders.delete(root);
      }
      scan();
    },
    setOnline(value: boolean) {
      store.setOnline(value);
      status.online = value;
      scan();
    },
    close() {
      closed = true;
      clearInterval(poll);
      active?.abort();
      clearTimeout(timer);
      for (const watcher of watchers.values()) watcher.close();
      store.close();
    },
  };
}
