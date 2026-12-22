import { randomUUID } from 'node:crypto';
import path from 'node:path';
import { type BrowserWindow, session } from 'electron';
import { loadWebPage } from '../runtime/load-web-page';
import { createWebTab } from './web-tab';
import type { HomeUpdate } from '../../home/types';
import { createJellyfinShelves } from './jellyfin-shelves';
import { webTarget, webLogin, type JellyfinWebConfig, type WebSession } from './jellyfin-login';

export function attachJellyfinTab(
  window: BrowserWindow,
  getConfig: () => JellyfinWebConfig,
  emit: (update: HomeUpdate) => void,
) {
  let target: ReturnType<typeof webTarget> = null;
  let web: ReturnType<typeof createWebTab> | undefined;
  let pending: AbortController | undefined;
  let retryCast: WebSession['retryCast'];
  let castRequest: AbortController | undefined;
  let selected = false;
  let shelves: ReturnType<typeof createJellyfinShelves>;
  let loading: typeof shelves;
  let refreshedAt = 0;
  let route = '';
  let navigation = 0;
  let serverId: string | undefined;

  async function refreshShelves(force = false) {
    const source = shelves;
    if (!source || loading === source || (!force && Date.now() - refreshedAt < 10000)) return;
    loading = source;
    try {
      const cards = await source.load().catch(() => null);
      if (source !== shelves || window.isDestroyed()) return;
      // After a failure the next visit or Retry can try again right away.
      refreshedAt = cards ? Date.now() : 0;
      emit({ type: 'jellyfinCards', cards: cards ?? [], state: cards ? 'ready' : 'failed' });
    } finally {
      if (loading === source) loading = undefined;
    }
  }

  function dispose() {
    route = '';
    serverId = undefined;
    pending?.abort();
    pending = undefined;
    castRequest?.abort();
    retryCast = undefined;
    web?.dispose();
    web = undefined;
  }
  async function create(current: NonNullable<typeof target>) {
    const controller = new AbortController();
    pending = controller;
    try {
      const result = await webLogin(current, controller.signal);
      if (controller.signal.aborted) return;
      let login = result?.login ?? null;
      const lookup = result?.retryCast;
      retryCast = lookup;
      serverId = login?.server.Id;
      const partition = session.fromPartition(
        login ? 'jellyfin-web-' + randomUUID() : 'persist:jellyfin-manual-' + current.key,
        { cache: false },
      );
      partition.setPermissionRequestHandler((_, permission, respond) =>
        respond(permission === 'fullscreen'),
      );
      partition.setPermissionCheckHandler((_, permission) => permission === 'fullscreen');
      const view = createWebTab(window, {
        session: partition,
        sandbox: true,
        contextIsolation: true,
        nodeIntegration: false,
        preload: login ? path.join(__dirname, '../../home/jellyfin-preload.js') : undefined,
      });
      web = view;
      const { contents } = view;
      contents.setWindowOpenHandler(() => ({ action: 'deny' }));
      const blocked = new AbortController();
      const origin = new URL(current.url).origin;
      function restrictNavigation(event: Electron.Event<{ url: string; isMainFrame?: boolean }>) {
        if (!URL.canParse(event.url) || new URL(event.url).origin !== origin) {
          event.preventDefault();
          if (event.isMainFrame !== false) blocked.abort();
        }
      }
      contents.on('will-navigate', restrictNavigation);
      contents.on('will-redirect', restrictNavigation);
      if (route && serverId && !route.includes('&serverId='))
        route += '&serverId=' + encodeURIComponent(serverId);
      const initialRoute = route;
      // Local playback blocked this attempt. Look up a fresh session on the next visit.
      contents.ipc.on('home:jellyfin-cast-deferred', (event) => {
        if (web === view && event.senderFrame === contents.mainFrame) retryCast = lookup;
      });
      contents.ipc.on('home:jellyfin-login', (event) => {
        const frame = event.senderFrame;
        if (
          !login ||
          web !== view ||
          frame !== contents.mainFrame ||
          (frame.url !== current.url + initialRoute &&
            frame.url !== current.base + '/web/' + initialRoute)
        ) {
          event.returnValue = null;
          return;
        }
        event.returnValue = login;
        login = null;
      });
      await loadWebPage(contents, current.url + initialRoute, blocked.signal);
      let loaded = initialRoute;
      while (!controller.signal.aborted && loaded !== route) {
        loaded = route;
        await navigateDetails(view, current.url + loaded);
      }
      if (!controller.signal.aborted) view.show(selected);
    } catch {
      if (controller.signal.aborted) return;
      dispose();
      emit({
        type: 'webFailed',
        tab: 'jellyfin',
        message: 'Could not open Jellyfin. Check the server address and connection.',
      });
    } finally {
      if (pending === controller) pending = undefined;
    }
  }
  function refresh(force = false) {
    const next = webTarget(getConfig());
    const changed = next?.key !== target?.key || next?.castSession !== target?.castSession;
    if (
      next?.key !== target?.key ||
      next?.homeLibraryIds.join() !== target?.homeLibraryIds.join()
    ) {
      shelves?.dispose();
      shelves = next ? createJellyfinShelves(next) : undefined;
      refreshedAt = 0;
      emit({ type: 'jellyfinCards', cards: [], state: shelves ? 'loading' : 'ready' });
    }
    target = next;
    void refreshShelves(force);
    if (!force && !changed) return;
    if (changed) dispose();
    if (!target) selected = false;
    emit({ type: 'jellyfin', enabled: Boolean(target) });
    if (selected) show(true);
  }
  async function navigateDetails(view: ReturnType<typeof createWebTab>, url: string) {
    const request = ++navigation;
    try {
      await view.contents.loadURL(url);
    } catch (error) {
      if (web !== view || request !== navigation) return;
      if (error instanceof Error && 'code' in error && error.code === 'ERR_ABORTED') return;
      dispose();
      emit({ type: 'webFailed', tab: 'jellyfin', message: 'Could not open Jellyfin details.' });
    }
  }
  function show(visible: boolean, detailsKey?: string) {
    const returning = visible && !selected;
    selected = visible && Boolean(target);
    if (!selected) castRequest?.abort();
    const entry = detailsKey && shelves?.details(detailsKey);
    if (entry && selected && target) {
      const query = new URLSearchParams({ id: entry.id });
      const server = entry.serverId || serverId;
      if (server) query.set('serverId', server);
      route = '#/details?' + query;
      if (web && !pending) {
        const view = web;
        const url = view.contents.getURL().split('#')[0];
        const base = url === target.base + '/web/' ? url : target.url;
        void navigateDetails(view, base + route);
      }
    }
    if (selected && target && !web && !pending) void create(target);
    if (!pending) web?.show(selected);
    if (returning && web && !pending && retryCast) {
      const view = web;
      const controller = new AbortController();
      castRequest = controller;
      void retryCast(controller.signal).then((playerId) => {
        if (!playerId || controller.signal.aborted || web !== view || view.contents.isDestroyed())
          return;
        retryCast = undefined;
        view.contents.send('home:jellyfin-cast', playerId);
      });
    }
  }
  window.on('closed', () => {
    pending?.abort();
    castRequest?.abort();
    shelves?.dispose();
  });
  window.on('focus', () => refresh());
  return {
    refresh,
    show,
    poster: (key: string) => shelves?.poster(key),
    async playback(key: string, ensureReady: () => Promise<void>) {
      const source = shelves;
      const current = target;
      if (!source || !current?.userId || !current.accessToken)
        throw new Error('Sign in to Jellyfin.');
      const assertCurrent = () => {
        if (window.isDestroyed() || webTarget(getConfig())?.key !== current.key)
          throw new Error('Jellyfin account changed.');
        if (source !== shelves)
          throw new Error('Jellyfin libraries changed. Select the title again.');
      };
      const itemId = await source.playable(key);
      assertCurrent();
      await ensureReady();
      assertCurrent();
      return {
        itemId,
        assertCurrent,
        session: {
          serverUrl: current.base,
          accessToken: current.accessToken,
          userId: current.userId,
          username: '',
        },
      };
    },
  };
}
