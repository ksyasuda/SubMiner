import { randomUUID } from 'node:crypto';
import path from 'node:path';
import { type BrowserWindow, session } from 'electron';
import { loadWebPage } from '../runtime/load-web-page';
import { createWebTab } from './web-tab';
import type { HomeUpdate } from '../../home/types';
import { webTarget, webLogin, type JellyfinWebConfig } from './jellyfin-login';

export function attachJellyfinTab(
  window: BrowserWindow,
  getConfig: () => JellyfinWebConfig,
  emit: (update: HomeUpdate) => void,
) {
  let target: ReturnType<typeof webTarget> = null;
  let web: ReturnType<typeof createWebTab> | undefined;
  let pending: AbortController | undefined;
  let selected = false;
  function dispose() {
    pending?.abort();
    pending = undefined;
    web?.dispose();
    web = undefined;
  }
  async function create(current: NonNullable<typeof target>) {
    const controller = new AbortController();
    pending = controller;
    try {
      let login = await webLogin(current, controller.signal);
      if (controller.signal.aborted) return;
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
      contents.ipc.on('home:jellyfin-login', (event) => {
        const frame = event.senderFrame;
        if (
          !login ||
          web !== view ||
          frame !== contents.mainFrame ||
          (frame.url !== current.url && frame.url !== current.base + '/web/')
        ) {
          event.returnValue = null;
          return;
        }
        event.returnValue = login;
        login = null;
      });
      await loadWebPage(contents, current.url, blocked.signal);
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
    if (!force && !changed) return;
    if (changed) dispose();
    target = next;
    if (!target) selected = false;
    emit({ type: 'jellyfin', enabled: Boolean(target) });
    if (selected) show(true);
  }
  function show(visible: boolean) {
    selected = visible && Boolean(target);
    if (selected && target && !web && !pending) void create(target);
    if (!pending) web?.show(selected);
  }
  window.on('closed', () => pending?.abort());
  window.on('focus', () => refresh());
  return { refresh, show };
}
