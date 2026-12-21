import { app, BrowserWindow, dialog, screen } from 'electron';
import path from 'node:path';
import { stat } from 'node:fs/promises';
import type { HomeAction, HomeUpdate, WebTab } from '../../home/types';
import { VIDEO_EXTENSIONS } from '../../shared/video-extensions';
import { attachHomeDock } from '../../core/services/macos-dock';
import { attachJellyfinTab } from './jellyfin';
import { attachStatsTab } from './stats';
import { createWebTab } from './web-tab';
import type { JellyfinAssembly } from '../assemblies/jellyfin';
import type { SettingsAssembly } from '../assemblies/settings';
import type { createYoutubeBrowserWindowRuntime } from '../runtime/youtube-browser-window';
import { createLibrary } from './library';
import type { createHomeLookup } from './metadata';

export function createDesktopHome(
  deps: ReturnType<typeof createHomeLookup> & {
    catalogPath: () => string;
    beforeCatalogWrite: () => void;
    play: (file: string, start?: number) => Promise<void>;
    stream: (url: string) => Promise<void>;
    youtube: Pick<
      ReturnType<typeof createYoutubeBrowserWindowRuntime>,
      'webPreferences' | 'attach'
    >;
    statsUrl: () => Promise<string | null>;
    jellyfin: () => void;
    ensurePlaybackRuntimeReady: () => Promise<void>;
    playJellyfin: JellyfinAssembly['playFromHome'];
    jellyfinWebConfig: Parameters<typeof attachJellyfinTab>[1];
    settings: () => SettingsAssembly['tab'];
  },
) {
  let window: BrowserWindow | undefined;
  let jellyfin: ReturnType<typeof attachJellyfinTab> | undefined;

  function open() {
    if (window && !window.isDestroyed()) {
      if (window.isMinimized()) window.restore();
      window.show();
      window.focus();
      return;
    }
    const root = path.join(__dirname, '../../home');
    const { workArea } = screen.getDisplayNearestPoint(screen.getCursorScreenPoint());
    const width = Math.min(workArea.width, Math.max(1080, Math.round(workArea.width * 0.9)));
    const height = Math.min(workArea.height, Math.max(800, Math.round(workArea.height * 0.9)));
    const view = new BrowserWindow({
      title: 'SubMiner',
      width,
      height,
      x: workArea.x + Math.floor((workArea.width - width) / 2),
      y: workArea.y + Math.floor((workArea.height - height) / 2),
      minWidth: Math.min(700, width),
      minHeight: Math.min(540, height),
      skipTaskbar: false,
      autoHideMenuBar: true,
      backgroundColor: '#24273a',
      webPreferences: {
        preload: path.join(root, 'preload.js'),
        sandbox: true,
        contextIsolation: true,
        nodeIntegration: false,
      },
    });
    window = view;
    if (process.platform === 'darwin') attachHomeDock(app, view, open);
    const contents = view.webContents;
    contents.setWindowOpenHandler(() => ({ action: 'deny' }));
    contents.on('will-navigate', (event) => event.preventDefault());
    function emit(event: HomeUpdate) {
      if (!contents.isDestroyed()) contents.send('home:update', event);
    }
    const jellyfinTab = attachJellyfinTab(view, deps.jellyfinWebConfig, emit);
    jellyfin = jellyfinTab;
    const statsTab = attachStatsTab(view, deps.statsUrl, emit);
    let settingsTab: ReturnType<typeof createWebTab> | undefined;
    let youtube: ReturnType<typeof createWebTab> | undefined;
    let youtubeReady = false;
    let currentTab: WebTab | null = null;
    function showTab(page: WebTab | null, jellyfinDetails?: string) {
      currentTab = page;
      jellyfinTab.show(page === 'jellyfin', jellyfinDetails);
      statsTab.show(page === 'stats');
      if (page === 'settings' && !settingsTab) {
        const settings = deps.settings();
        const tab = createWebTab(view, {
          preload: settings.preloadPath,
          sandbox: true,
          contextIsolation: true,
          nodeIntegration: false,
        });
        settingsTab = tab;
        void settings.load(tab.contents).catch(() => {
          if (view.isDestroyed()) return;
          tab.dispose();
          settingsTab = undefined;
          emit({ type: 'webFailed', tab: 'settings', message: 'Could not open Settings.' });
        });
      }
      settingsTab?.show(page === 'settings');
      if (page === 'youtube' && !youtube) {
        const videoTab = createWebTab(view, deps.youtube.webPreferences);
        youtube = videoTab;
        youtubeReady = false;
        void deps.youtube
          .attach(view, videoTab.contents, () => {
            videoTab.dispose();
            youtube = undefined;
            emit({
              type: 'webFailed',
              tab: 'youtube',
              message: 'Could not open YouTube. Check your connection.',
            });
          })
          .then(() => {
            if (youtube !== videoTab || view.isDestroyed()) return;
            youtubeReady = true;
            videoTab.show(currentTab === 'youtube');
          });
      }
      youtube?.show(page === 'youtube' && youtubeReady);
    }
    let library: ReturnType<typeof createLibrary>;
    try {
      library = createLibrary(deps.catalogPath(), {
        emit,
        lookup: deps.lookup,
        beforeWrite: deps.beforeCatalogWrite,
        tmdb: deps.tmdb,
        descriptions: deps.descriptions,
        legacyPath: path.join(app.getPath('userData'), 'home.sqlite'),
      });
    } catch (error) {
      window = undefined;
      jellyfin = undefined;
      view.destroy();
      dialog.showErrorBox(
        'Could not open Home',
        error instanceof Error ? error.message : String(error),
      );
      return;
    }
    let search: AbortController | undefined;
    view.once('closed', () => {
      search?.abort();
      library.close();
      jellyfin = undefined;
      window = undefined;
    });
    async function play(file: string, start = library.resumePosition(file)) {
      if (!(await stat(file).catch(() => null))?.isFile())
        throw new Error('Video unavailable. Check the drive or rescan your folders.');
      await deps.play(file, start);
    }
    contents.ipc.handle('home:poster', (event, key: string, season?: number) =>
      event.senderFrame === contents.mainFrame
        ? (jellyfinTab.poster(key) ?? library.poster(key, season))
        : null,
    );
    const results = new Map<
      string,
      { key: string; details: Awaited<ReturnType<typeof deps.search>>[number] }
    >();
    let request = 0;
    contents.ipc.handle('home:action', async (event, action: HomeAction) => {
      if (event.senderFrame !== contents.mainFrame) return;
      switch (action) {
        case 'cancel-search':
          search?.abort();
          results.clear();
          return;
        case 'ready':
          showTab(null);
          jellyfinTab.refresh(true);
          // Saved shows load first so Home knows what to resume before it picks a layout.
          library.scan(true);
          return;
        case 'add':
        case 'open': {
          const result = await dialog.showOpenDialog(
            view,
            action === 'add'
              ? { title: 'Add library folders', properties: ['openDirectory', 'multiSelections'] }
              : {
                  title: 'Open video',
                  properties: ['openFile'],
                  filters: [{ name: 'Videos', extensions: [...VIDEO_EXTENSIONS] }],
                },
          );
          if (view.isDestroyed() || result.canceled || !result.filePaths[0]) return;
          if (action === 'add') library.add(result.filePaths);
          else await play(result.filePaths[0]);
          return;
        }
        case 'scan':
          library.scan();
          return;
        case 'refresh-jellyfin':
          jellyfinTab.refresh();
          return;
        case 'jellyfin':
          deps.jellyfin();
          return;
      }
      if ('importDismissals' in action) return library.importDismissals(action.importDismissals);
      if ('dismiss' in action) {
        library.setDismissed(action.key, action.session, action.dismiss);
        return;
      }
      if ('match' in action) {
        const { match, provider, query } = action;
        if (
          !library.canLink(match) ||
          !['anilist', 'tmdb'].includes(provider) ||
          !query.trim() ||
          query.length > 256
        )
          throw new Error('Check the search and try again.');
        const token = ++request;
        results.clear();
        search?.abort();
        const controller = new AbortController();
        search = controller;
        const hits = await deps.search(provider, query.trim(), controller.signal);
        if (controller.signal.aborted || view.isDestroyed()) return [];
        return hits.map((hit, index) => {
          const choice = token + '-' + index;
          results.set(choice, { key: match, details: hit });
          return { choice, ...hit };
        });
      }
      if ('episodeLink' in action) {
        const { episodeLink, season, tmdbSeason, choice } = action;
        const hit = choice === null ? null : results.get(choice);
        if (
          choice !== null &&
          (!hit ||
            hit.key !== episodeLink ||
            hit.details.kind !== 'live_action' ||
            hit.details.format !== 'TV' ||
            !hit.details.providerId)
        )
          throw new Error('Search again and choose a TMDB series.');
        search?.abort();
        const controller = new AbortController();
        search = controller;
        await library.linkEpisodes(
          episodeLink,
          season,
          hit?.details.providerId ?? null,
          tmdbSeason,
          action.firstEpisode,
          controller.signal,
        );
        if (!controller.signal.aborted) results.clear();
        return;
      }
      if ('assign' in action) {
        const hit = action.choice === null ? null : results.get(action.choice);
        if (hit === undefined || (hit && hit.key !== action.assign))
          throw new Error('Search again to select this title.');
        const details = hit?.details;
        if (details?.kind === 'live_action' && details.providerId) {
          search?.abort();
          const controller = new AbortController();
          search = controller;
          const info = await deps.tmdb
            .getDetails(
              details.format === 'MOVIE' ? 'movie' : 'tv',
              details.providerId,
              controller.signal,
            )
            .catch(() => null);
          if (controller.signal.aborted || view.isDestroyed()) return;
          if (action.choice === null || results.get(action.choice) !== hit)
            throw new Error('Search again to select this title.');
          details.episodesTotal = info?.episodesTotal ?? null;
        }
        library.assign(action.assign, details ?? null, action.season);
        results.clear();
        return;
      }
      if ('webTab' in action) showTab(action.webTab, action.jellyfinDetails);
      if ('jellyfinPlay' in action) {
        const selection = await jellyfinTab.playback(
          action.jellyfinPlay,
          deps.ensurePlaybackRuntimeReady,
        );
        await deps.playJellyfin(selection);
      }
      if ('remove' in action) library.remove(action.remove);
      if ('online' in action && typeof action.online === 'boolean')
        library.setOnline(action.online);
      if ('play' in action && library.hasFile(action.play))
        await play(action.play, action.fromBeginning ? 0 : undefined);
      if ('continueWatching' in action) {
        const item = library.continuation(action.continueWatching);
        if (!item || !library.hasFile(item.path)) throw new Error('Episode unavailable.');
        await play(item.path, item.start);
      }
      if ('url' in action) {
        const url = new URL(action.url);
        if (!['https:', 'http:'].includes(url.protocol))
          throw new Error('Enter an HTTP or HTTPS video URL.');
        await deps.stream(url.href);
      }
    });
    void view.loadFile(path.join(root, 'index.html'));
  }
  return { open, refreshJellyfin: () => jellyfin?.refresh() };
}
