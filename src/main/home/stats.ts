import { shell, type BrowserWindow } from 'electron';
import type { HomeUpdate } from '../../home/types';
import { createWebTab } from './web-tab';

export function attachStatsTab(
  window: BrowserWindow,
  getUrl: () => Promise<string | null>,
  emit: (event: HomeUpdate) => void,
) {
  let view: ReturnType<typeof createWebTab> | undefined;
  let selected = false;
  let loading = false;

  async function open() {
    loading = true;
    try {
      const url = await getUrl();
      if (window.isDestroyed()) return;
      if (!url) {
        emit({
          type: 'webFailed',
          tab: 'stats',
          message: 'Enable immersion tracking in Settings to use Stats.',
        });
        return;
      }
      view = createWebTab(window, {
        partition: 'persist:home-stats',
        sandbox: true,
        nodeIntegration: false,
        contextIsolation: true,
      });
      const { contents } = view;
      contents.on('will-navigate', (event) => event.preventDefault());
      contents.on('will-redirect', (event) => event.preventDefault());
      contents.setWindowOpenHandler(({ url }) => {
        if (url.startsWith('https://')) void shell.openExternal(url);
        return { action: 'deny' };
      });
      await contents.loadURL(url);
      if (!window.isDestroyed()) view.show(selected);
    } catch {
      if (window.isDestroyed()) return;
      view?.dispose();
      view = undefined;
      emit({
        type: 'webFailed',
        tab: 'stats',
        message: 'Could not open Stats. Check the Stats server port and try again.',
      });
    } finally {
      loading = false;
    }
  }

  return {
    show(visible: boolean) {
      selected = visible;
      if (selected && !view && !loading) void open();
      if (!loading) view?.show(selected);
    },
  };
}
