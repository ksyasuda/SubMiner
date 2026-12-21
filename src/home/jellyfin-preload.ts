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
    // Jellyfin Web reads the default player on sign-in or reload. Leave an
    // existing cast or local playback alone if discovery finished late.
    ipcRenderer.on('home:jellyfin-cast', (_, playerId: string) => {
      if (
        localStorage.getItem('autocastPlayerId') ||
        document.querySelector('.castButton-active, [aria-controls="app-remote-play-active-menu"]')
      )
        return;
      if (
        Array.from(document.querySelectorAll<HTMLMediaElement>('video, audio')).some(
          (media) =>
            !media.ended && (!media.paused || media.readyState >= HTMLMediaElement.HAVE_METADATA),
        )
      ) {
        ipcRenderer.send('home:jellyfin-cast-deferred');
        return;
      }
      localStorage.setItem('autocastPlayerId', playerId);
      location.reload();
    });
  }
}
