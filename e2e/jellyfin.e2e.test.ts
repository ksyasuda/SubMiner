import assert from 'node:assert/strict';
import fs from 'node:fs';
import os from 'node:os';
import path from 'node:path';
import test, { after } from 'node:test';
import { startFakeJellyfin, type FakeJellyfin } from './harness/fake-jellyfin';
import { generateFixtureClip } from './harness/fixtures';
import { startE2eSession, type E2eSession } from './harness/session';
import { waitUntil } from './harness/wait';

const TEST_TIMEOUT_MS = 180_000;
const EPISODE_IDS = ['ep1', 'ep2', 'ep3'];

let clipsDir: string | undefined;
let jellyfin: FakeJellyfin | undefined;
let session: E2eSession | undefined;

after(async () => {
  await session?.dispose();
  await jellyfin?.stop();
  if (clipsDir) fs.rmSync(clipsDir, { recursive: true, force: true });
});

type PlaylistEntry = { filename: string; current?: boolean; title?: string };

// The episode ids in mpv's playlist, the current one marked with `*`.
async function playlistIds(mpv: E2eSession['mpv']): Promise<string[]> {
  const playlist = (await mpv.command('get_property', 'playlist')) as PlaylistEntry[];
  return playlist.map((entry) => {
    const id = /\/Videos\/([^/]+)\/stream/.exec(entry.filename)?.[1] ?? entry.filename;
    return entry.current ? `${id}*` : id;
  });
}

// `playlist/N/title` is writable from mpv 0.42.
async function supportsPlaylistTitles(mpv: E2eSession['mpv']): Promise<boolean> {
  const version = String(await mpv.command('get_property', 'mpv-version'));
  const [major = 0, minor = 0] = (/v?(\d+)\.(\d+)/.exec(version) ?? []).slice(1).map(Number);
  return major > 0 || minor >= 42;
}

async function mainPid(started: E2eSession): Promise<number> {
  const main = await started.mainProcess();
  try {
    return await main.evaluate<number>('process.pid');
  } finally {
    main.close();
  }
}

test(
  'Jellyfin playback moves through queued series episodes in the same session',
  { timeout: TEST_TIMEOUT_MS },
  async () => {
    clipsDir = fs.mkdtempSync(path.join(os.tmpdir(), 'subminer-e2e-jellyfin-'));
    const episodes = EPISODE_IDS.map((id, index) => ({
      id,
      name: `Episode ${index + 1}`,
      mediaPath: path.join(clipsDir!, `${id}.mkv`),
    }));
    await generateFixtureClip(episodes[0]!.mediaPath);
    for (const episode of episodes.slice(1)) {
      fs.copyFileSync(episodes[0]!.mediaPath, episode.mediaPath);
    }
    jellyfin = await startFakeJellyfin(episodes);
    session = await startE2eSession({
      config: {
        jellyfin: {
          enabled: true,
          serverUrl: jellyfin.url,
          remoteControlEnabled: false,
          episodePlaylist: { enabled: true, maxEpisodes: 3 },
        },
      },
      env: {
        SUBMINER_JELLYFIN_ACCESS_TOKEN: jellyfin.accessToken,
        SUBMINER_JELLYFIN_USER_ID: jellyfin.userId,
      },
    });
    const { mpv } = session;
    const pid = await mainPid(session);
    const reports = jellyfin.reports;
    const reported = (kind: string, itemId: string) =>
      reports.findIndex((report) => report.kind === kind && report.itemId === itemId);

    await session.runAppCommand('--jellyfin-play', '--jellyfin-item-id=ep2');
    await waitUntil(async () => (await playlistIds(mpv)).join() === 'ep1,ep2*,ep3', {
      description: 'the episodes around ep2 queued in the mpv playlist',
      timeoutMs: 30_000,
    });
    // The start report is fire-and-forget, so it can land after the playlist fills.
    await waitUntil(() => reported('playing', 'ep2') >= 0, {
      description: 'Jellyfin to hear ep2 start',
      timeoutMs: 30_000,
    });
    // mpv's playlist lists entry titles, not stream URLs carrying the API key. Entry titles
    // became writable in mpv 0.42. Older players need the SubMiner plugin's loadlist path,
    // which this plugin-less mpv does not load, so they keep listing URLs here.
    const titles = [
      'E2E Show S01E01 Episode 1',
      'E2E Show S01E02 Episode 2',
      'E2E Show S01E03 Episode 3',
    ];
    if (await supportsPlaylistTitles(mpv)) {
      await waitUntil(
        async () => {
          const playlist = (await mpv.command('get_property', 'playlist')) as PlaylistEntry[];
          return playlist.map((entry) => entry.title).join('|') === titles.join('|');
        },
        {
          description: 'queued playlist entries titled like the playing episode',
          timeoutMs: 10_000,
        },
      );
    }

    await mpv.command('playlist-next');
    await waitUntil(() => reported('playing', 'ep3') >= 0 && reported('stopped', 'ep2') >= 0, {
      description: 'Jellyfin to hear ep2 stop and ep3 start after playlist-next',
      timeoutMs: 30_000,
    });
    const stoppedEp2 = reported('stopped', 'ep2');
    assert.ok(stoppedEp2 >= 0, 'Jellyfin hears ep2 stop');
    assert.ok(stoppedEp2 < reported('playing', 'ep3'), 'ep2 stops before ep3 starts');
    await waitUntil(
      async () =>
        (await mpv.command('get_property', 'media-title')) === 'E2E Show S01E03 Episode 3',
      { description: 'mpv media-title to reflect ep3', timeoutMs: 10_000 },
    );
    // At the end of the series the window shifts back so it stays full.
    await waitUntil(async () => (await playlistIds(mpv)).join() === 'ep1,ep2,ep3*', {
      description: 'the playlist window re-centered on ep3',
      timeoutMs: 30_000,
    });

    await mpv.command('playlist-prev');
    await waitUntil(
      () =>
        reports.filter((report) => report.kind === 'playing' && report.itemId === 'ep2').length ===
        2,
      { description: 'Jellyfin to hear ep2 start again after playlist-prev', timeoutMs: 30_000 },
    );
    await waitUntil(async () => (await playlistIds(mpv)).join() === 'ep1,ep2*,ep3', {
      description: 'the playlist window re-centered on ep2',
      timeoutMs: 30_000,
    });

    assert.equal(await mainPid(session), pid, 'the app keeps running across episode switches');

    await session.runAppCommand('--start', '--background');
    const home = await session.openPage('home/index.html');
    await home.waitFor(
      `hero.innerText.includes('E2E Show') && hero.innerText.includes('0:03') &&
      watchList.childElementCount === 1 && watchList.innerText.includes('Another Show') &&
      picks.childElementCount === 1 && picks.innerText.includes('First Film')`,
      {
        description: 'Home merges resume, next up and new titles without repeating a series',
      },
    );
    await home.evaluate('hero.querySelector(".heroCover").click()');
    const web = await session.openPage(jellyfin.url + '/web/');
    await web.waitFor(
      `location.hash === '#/details?id=e2e-series&serverId=server' &&
      JSON.parse(localStorage.jellyfin_credentials).Servers[0].UserId === 'e2e-user'`,
      {
        description: 'the poster opens the signed-in series page',
      },
    );
    // A second details request can supersede the first before Chromium finishes it.
    await home.evaluate(`homeTab.click(); watchList.querySelector(".poster").click();
      homeTab.click(); picks.querySelector(".poster").click()`);
    await web.waitFor("location.hash === '#/details?id=film&serverId=server'", {
      description: 'the latest poster opens in the same signed-in Jellyfin tab',
    });
    await home.evaluate('homeTab.click(); hero.querySelector(".primary").click()');
    await waitUntil(() => reported('playing', 'ep1') >= 0, {
      description: 'Home plays the episode directly in mpv with casting disabled',
      timeoutMs: 30000,
    });
    assert.equal(await home.evaluate('home.hidden'), false);
    const library = path.join(session.root, 'library');
    for (const title of ['E2E Show (2024)', 'Another Show']) {
      const folder = path.join(library, title, 'Season 1');
      fs.mkdirSync(folder, { recursive: true });
      fs.copyFileSync(episodes[0]!.mediaPath, path.join(folder, '01.mkv'));
    }
    const main = await session.mainProcess();
    await main.evaluate(`process.mainModule.require('electron').dialog.showOpenDialog = async () => ({
      canceled: false, filePaths: [${JSON.stringify(library)}]
    })`);
    await home.evaluate('libraryTab.click(); add.click()');
    await home.waitFor('grid.childElementCount === 2', {
      description: 'only local titles in Library',
    });
    await home.evaluate('homeTab.click()');
    await home.waitFor(
      `picks.childElementCount === 2 && picks.innerText.includes('Another Show') &&
      picks.innerText.includes('First Film') && !picks.innerText.includes('E2E Show')`,
      {
        description: 'only the confirmed same-year local copy is excluded from suggestions',
      },
    );
    await home.evaluate('settingsTab.click()');
    const settings = await session.openPage('settings/index.html');
    await settings.waitFor("document.querySelector('.category-button')", {
      description: 'Settings loaded',
    });
    await settings.evaluate(`searchInput.value = 'Libraries shown on Home';
      searchInput.dispatchEvent(new Event('input'))`);
    const field = `document.querySelector('[data-config-path="jellyfin.homeLibraryIds"]')`;
    await settings.waitFor(`${field}?.querySelectorAll('input:checked').length === 2`, {
      description: 'both video libraries selected by default',
    });
    const saveFilter = async (selector: string, checked: number) => {
      await settings.evaluate(`${field}.querySelector('${selector}').click(); saveButton.click()`);
      await settings.waitFor(
        `statusBanner.textContent === 'Saved. Live settings applied.' &&
        ${field}?.querySelectorAll('input').length === 2 &&
        ${field}.querySelectorAll('input:checked').length === ${checked}`,
        {
          description: 'saved Home library choices restored from settings',
        },
      );
      await home.evaluate('homeTab.click()');
    };
    await saveFilter('input[value=movies]', 1);
    await home.waitFor(
      `hero.innerText.includes('E2E Show') && watchList.innerText.includes('Another Show') &&
      picks.childElementCount === 1 && picks.innerText.includes('Another Show')`,
      {
        description: 'filtering out movies preserves episodes and local suggestions',
      },
    );
    await home.evaluate('settingsTab.click()');
    await saveFilter('input[value=shows]', 0);
    await home.waitFor(
      `!hero.innerText.includes('E2E Show') && !watchList.innerText.includes('Another Show') &&
      picks.childElementCount === 2 && picks.innerText.includes('Another Show') && picks.innerText.includes('E2E Show')`,
      {
        description: 'unchecking all libraries leaves local titles only',
      },
    );
    assert.equal(await web.evaluate('location.hash'), '#/details?id=film&serverId=server');
    await home.evaluate('settingsTab.click()');
    await saveFilter('.reset-button', 2);
    await home.waitFor(
      `hero.innerText.includes('E2E Show') && picks.innerText.includes('First Film')`,
      {
        description: 'reset restores all Jellyfin libraries',
      },
    );
    settings.close();
    main.close();
    web.close();
    home.close();
  },
);
