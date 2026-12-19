import { ipcRenderer } from 'electron';
import type { WebLogin } from '../main/home/jellyfin-login';

// Jellyfin reads its saved servers as soon as its scripts execute. Seed them
// before that first read, without exposing any Electron API to the page.
if (process.isMainFrame) {
  const login: WebLogin = ipcRenderer.sendSync('home:jellyfin-login');
  if (login) {
    localStorage.setItem('_deviceId2', login.deviceId);
    if (login.castPlayerId) localStorage.setItem('autocastPlayerId', login.castPlayerId);
    localStorage.setItem('enableAutoLogin', 'true');
    localStorage.setItem('jellyfin_credentials', JSON.stringify({ Servers: [login.server] }));
  }
}
