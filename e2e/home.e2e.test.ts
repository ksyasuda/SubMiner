import assert from 'node:assert/strict';
import fs from 'node:fs';
import { once } from 'node:events';
import { createServer } from 'node:http';
import { execFileSync } from 'node:child_process';
import path from 'node:path';
import test from 'node:test';
import { WebSocketServer } from 'ws';
import { Database } from '../src/core/services/immersion-tracker/sqlite';
import { listCdpTargets } from './harness/cdp';
import { startE2eSession } from './harness/session';
import { waitUntil } from './harness/wait';

const homeWindow =
  "process.mainModule.require('electron').BrowserWindow.getAllWindows().find(w=>w.webContents.getURL().includes('home/index.html'))";

test(
  'a background launch opens Home, watches local episodes and plays them in mpv',
  { timeout: 120000 },
  async () => {
    let authorizations = 0;
    let redirectOffServer = true;
    let deviceId = '';
    let advertised = false;
    let missNextLookup = false;
    const server = createServer((request, response) => {
      const auth = request.headers.authorization ?? '';
      if (request.url?.startsWith('/media/Sessions?') && auth.includes('Token="fixture-web"')) {
        if (missNextLookup) {
          missNextLookup = false;
          response.writeHead(503).end();
          return;
        }
        response.end(
          JSON.stringify(
            advertised
              ? [
                  {
                    Id: 'fixture-player',
                    DeviceId: deviceId,
                    Client: 'SubMiner',
                    UserId: 'fixture-user',
                    SupportsRemoteControl: true,
                  },
                ]
              : [],
          ),
        );
        return;
      }
      if (request.url === '/media/broken/web/index.html') {
        response.writeHead(302, { location: 'http://127.0.0.1:1/login' }).end();
        return;
      }
      if (request.url === '/media/recovered/web/index.html') {
        response
          .writeHead(200, { 'content-type': 'text/html' })
          .end('<title>Recovered Jellyfin</title>');
        return;
      }
      if (
        request.url?.startsWith('/media/broken/') ||
        request.url?.startsWith('/media/recovered/')
      ) {
        response.writeHead(401).end();
        return;
      }
      if (request.method === 'POST') {
        response.setHeader('content-type', 'application/json');
        if (
          request.url === '/media/Sessions/Capabilities/Full' &&
          auth.includes('Token="fixture-app"')
        ) {
          advertised = true;
          response.writeHead(204).end();
          return;
        }
        if (request.url === '/media/QuickConnect/Initiate' && !auth.includes('Token=')) {
          response.end(JSON.stringify({ Code: '123456', Secret: 'private-challenge' }));
          return;
        }
        if (
          request.url === '/media/QuickConnect/Authorize?code=123456' &&
          auth.includes('Token="fixture-app"')
        ) {
          authorizations++;
          response.end('true');
          return;
        }
        if (
          request.url === '/media/Users/AuthenticateWithQuickConnect' &&
          !auth.includes('Token=')
        ) {
          let body = '';
          request.on('data', (chunk) => {
            body += chunk;
          });
          request.on('end', () => {
            if (JSON.parse(body).Secret !== 'private-challenge' || authorizations === 0)
              response.statusCode = 403;
            response.end(
              JSON.stringify({
                User: { Id: 'fixture-user' },
                ServerId: 'fixture-server',
                AccessToken: 'fixture-web',
              }),
            );
          });
          return;
        }
      }
      if (request.url === '/media/web/index.html') {
        response.writeHead(302, {
          location: redirectOffServer ? 'http://127.0.0.1:1/login' : '/media/web/',
        });
        response.end();
        return;
      }
      response.writeHead(request.url === '/media/web/' ? 200 : 404, {
        'content-type': 'text/html',
      });
      response.end(`<title>Sign in</title><script>
        const server=JSON.parse(localStorage.jellyfin_credentials).Servers[0];
        if(server.UserId==='fixture-user' && server.AccessToken==='fixture-web' &&
          server.Id==='fixture-server' && server.ManualAddress===location.origin+'/media'
          && localStorage._deviceId2 && localStorage.autocastPlayerId==='fixture-player')
          document.title='Jellyfin fixture';
      </script>`);
    });
    const sockets = new WebSocketServer({ server, path: '/media/socket' });
    sockets.on('connection', (_, request) => {
      deviceId = new URL(request.url!, 'http://fixture').searchParams.get('deviceId') ?? '';
    });
    server.listen(0, '127.0.0.1');
    await once(server, 'listening');
    const address = server.address();
    assert.ok(address && typeof address !== 'string');
    const serverUrl = 'http://127.0.0.1:' + address.port + '/media/';
    const session = await startE2eSession({
      // Keep this web login independent of OS keychain prompts and profile migration.
      env: {
        SUBMINER_JELLYFIN_USER_ID: 'fixture-user',
        SUBMINER_JELLYFIN_ACCESS_TOKEN: 'fixture-app',
      },
      config: {
        tmdb: { apiKey: 'fixture-tmdb' },
        jellyfin: {
          enabled: true,
          serverUrl,
        },
      },
    }).catch((error) => {
      server.close();
      throw error;
    });
    try {
      // mpv briefly has no current file while loadfile replaces the playlist.
      const mpvProperty = (name: string) =>
        session.mpv.command('get_property', name).catch((error) => {
          if (String(error).includes('property unavailable')) return undefined;
          throw error;
        });
      const homePage = 'home/index.html';
      const targets = await listCdpTargets(session.cdpPort);
      assert.ok(!targets.some((target) => target.url.includes(homePage)));
      await waitUntil(() => advertised && deviceId.length > 0, {
        description: 'signed-in startup advertises the local cast target before Home opens',
      });
      await session.runAppCommand('--start', '--background');
      const home = await session.openPage(homePage);
      const main = await session.mainProcess();
      const folder = path.join(session.root, 'Show', 'Season 1');
      fs.mkdirSync(folder, { recursive: true });
      fs.copyFileSync(path.join(session.root, 'clip.mkv'), path.join(folder, '01.mkv'));
      const later = path.join(session.root, 'Show', 'Season-02');
      fs.mkdirSync(later);
      fs.copyFileSync(path.join(session.root, 'clip.mkv'), path.join(later, 'S02E01-Pilot.mkv'));
      fs.writeFileSync(
        path.join(later, 'S02E01-Pilot.nfo'),
        '<episodedetails><title>A new beginning</title><episode>1</episode></episodedetails>',
      );
      const poster = path.join(session.root, 'fixture.png');
      execFileSync('ffmpeg', [
        '-v',
        'error',
        '-f',
        'lavfi',
        '-i',
        'testsrc2=size=640x896',
        '-frames:v',
        '1',
        poster,
      ]);
      assert.ok(fs.statSync(poster).size > 12 * 1024);
      // Some FFmpeg builds (including standard Homebrew) omit libwebp.
      // Home must still display the original image when it cannot encode it.
      const encoders = execFileSync('ffmpeg', ['-hide_banner', '-encoders'], { encoding: 'utf8' });
      const hasWebp = /\slibwebp\s/.test(encoders);
      await main.evaluate(`process.mainModule.require('electron').dialog.showOpenDialog = async () => ({
      canceled:false,filePaths:[${JSON.stringify(path.dirname(folder))}]
    });
    globalThis.homeRequests = [];
    const originalFetch=globalThis.fetch;
    globalThis.fetch = async (url, init) => {
      if(String(url).startsWith(${JSON.stringify(serverUrl)})) return originalFetch(url,init);
      globalThis.homeRequests.push(String(url));
      if (String(url).startsWith('https://api.themoviedb.org/3/tv/65?')) {
        return Response.json({id:65,name:'Manual drama',number_of_episodes:12,original_language:'ja'});
      }
      if (String(url).startsWith('https://api.themoviedb.org/3/tv/65/season/0?')) {
        return Response.json({season_number:0,episodes:[
          {episode_number:5,season_number:0,name:'A hidden pilot'},
          {episode_number:6,season_number:0,name:'Remote second title'}
        ]});
      }
      if (String(url).startsWith('https://api.themoviedb.org/3/search/multi?')) {
        return Response.json({results:[{id:65,media_type:'tv',name:'Manual drama',overview:'TMDB entry',original_language:'ja'}]});
      }
      if (String(url) === 'https://s4.anilist.co/fixture.png') {
        return new Response(process.mainModule.require('node:fs').readFileSync(${JSON.stringify(poster)}));
      }
      if (String(url) !== 'https://graphql.anilist.co' || !JSON.parse(init.body).query.includes('description')) throw new Error('Unexpected request');
      if(JSON.parse(init.body).variables.id===42) return Response.json({data:{Media:{id:42,format:'TV',title:{english:'Manual title'},description:'Corrected entry'}}});
      return Response.json({data:{Page:{media:[{
        id:1,format:'TV', title:{english:'Show'},description:'Fixture synopsis<br><br>More &amp; more',
        coverImage:{large:'https://s4.anilist.co/fixture.png'}
      }]}}});
    }; true`);
      await home.waitFor("document.getElementById('status').textContent.length > 0", {
        description: 'Home ready',
      });
      assert.equal(await home.evaluate('jellyfinTab.hidden'), false);
      assert.equal(await home.evaluate('jellyfin.hidden'), true);
      assert.ok(
        !(await listCdpTargets(session.cdpPort)).some((target) => target.url.startsWith(serverUrl)),
      );
      assert.equal(authorizations, 0);
      await home.evaluate('settingsTab.click()');
      const settings = await session.openPage('settings/index.html');
      const changeJellyfin = async (key: 'serverUrl' | 'castingMode', value: string) => {
        const saved = await settings.evaluate<boolean>(`window.configSettingsAPI.savePatch({
          operations: [{op:'set', path:'jellyfin.${key}', value:${JSON.stringify(value)}}]
        }).then(result => result.ok)`);
        assert.equal(saved, true);
      };
      await home.evaluate('statsTab.click()');
      await home.waitFor("webStatus.innerText.includes('Enable immersion tracking')", {
        description: 'Stats explains disabled tracking',
      });
      await home.evaluate('jellyfinTab.click()');
      await home.waitFor(
        "!retry.hidden && webStatus.textContent.includes('Could not open Jellyfin')",
        {
          description: 'blocked cross-origin Jellyfin redirect offers Retry',
        },
      );
      assert.equal(authorizations, 1);
      redirectOffServer = false;
      await home.evaluate('retry.click()');
      const web = await session.openPage(serverUrl + 'web/');
      assert.equal(authorizations, 2);
      await web.waitFor("document.title === 'Jellyfin fixture'", {
        description: 'Jellyfin reads the Quick Connect session and local player on initial load',
      });
      assert.equal(await web.evaluate('typeof window.require'), 'undefined');
      const views = homeWindow + '.contentView.children';
      const jellyfinView = `${views}.find(view => view.webContents.getURL().startsWith(${JSON.stringify(serverUrl)}))`;
      const youtubeView = `${views}.find(view => view.webContents.session === process.mainModule.require('electron').session.fromPartition('persist:youtube-browser'))`;
      const webVisible = () => main.evaluate(`${jellyfinView}.getVisible()`);
      await waitUntil(webVisible, { description: 'Jellyfin visible' });
      const headerHeight = await main.evaluate(`${jellyfinView}.getBounds().y`);
      assert.ok(Number(headerHeight) > 0);
      // macOS can still be entering native fullscreen when the page and view
      // already report fullscreen. Subscribe before the request to catch both transitions.
      if (process.platform === 'darwin') {
        await main.evaluate(`${homeWindow}
          .once('enter-full-screen', () => { globalThis.homeFullscreen = true; })
          .once('leave-full-screen', () => { globalThis.homeFullscreen = false; });
          true`);
      }
      await web.send('Runtime.evaluate', {
        expression: 'void document.documentElement.requestFullscreen()',
        userGesture: true,
        awaitPromise: true,
      });
      await main.waitFor(`${jellyfinView}.getBounds().y === 0`, {
        description: 'fullscreen covers the Home header',
      });
      await web.waitFor('Boolean(document.fullscreenElement)', {
        description: 'Jellyfin entered fullscreen',
      });
      if (process.platform === 'darwin') {
        await main.waitFor('globalThis.homeFullscreen === true', {
          description: 'Home finished entering native fullscreen',
        });
      }
      await web.evaluate('void document.exitFullscreen()');
      await web.waitFor('!document.fullscreenElement', {
        description: 'Jellyfin exited fullscreen',
      });
      if (process.platform === 'darwin') {
        await main.waitFor('globalThis.homeFullscreen === false', {
          description: 'Home finished leaving native fullscreen',
        });
      }
      await main.waitFor(`${jellyfinView}.getBounds().y === ${headerHeight}`, {
        description: 'header restored after fullscreen',
      });

      await home.evaluate('settingsTab.click()');
      await changeJellyfin('castingMode', 'off');
      await waitUntil(() => sockets.clients.size === 0, { description: 'Off stops discovery' });
      await changeJellyfin('castingMode', 'discovery');
      await waitUntil(() => sockets.clients.size === 1, { description: 'Discovery only connects' });
      await home.evaluate('jellyfinTab.click()');
      const manual = await session.openPage(serverUrl + 'web/');
      await manual.waitFor('Boolean(localStorage.jellyfin_credentials)', {
        description: 'Discovery only signs into Jellyfin Web',
      });
      assert.equal(await manual.evaluate("localStorage.getItem('autocastPlayerId')"), null);
      assert.equal(authorizations, 3);

      // Miss the initial lookup, then find the player while local audio is paused.
      missNextLookup = true;
      await changeJellyfin('castingMode', 'auto');
      await waitUntil(() => !missNextLookup, { description: 'initial cast lookup missed' });
      const late = await session.openPage(serverUrl + 'web/');
      assert.equal(authorizations, 4);
      const wav = path.join(session.root, 'local.wav');
      execFileSync('ffmpeg', ['-v', 'error', '-f', 'lavfi', '-i', 'sine=duration=0.1', wav]);
      const audio = fs.readFileSync(wav).toString('base64');
      await late.evaluate(`document.body.append(new Audio('data:audio/wav;base64,${audio}'))`);
      await late.waitFor("document.querySelector('audio')?.readyState >= 1", {
        description: 'local audio loaded and paused',
      });
      await main.evaluate(`${jellyfinView}.webContents.ipc.once('home:jellyfin-cast-deferred',
        () => { globalThis.castDeferred = true; }); true`);
      await home.evaluate('libraryTab.click(); jellyfinTab.click()');
      await main.waitFor('globalThis.castDeferred', { description: 'paused audio defers casting' });
      assert.equal(await late.evaluate("localStorage.getItem('autocastPlayerId')"), null);
      await late.evaluate(
        "document.querySelector('audio').currentTime = document.querySelector('audio').duration",
      );
      await late.waitFor("document.querySelector('audio').ended", {
        description: 'local playback ended with the audio element still loaded',
      });
      await home.evaluate('libraryTab.click(); jellyfinTab.click()');
      await main.waitFor(`${jellyfinView}.webContents.getTitle() === 'Jellyfin fixture'`, {
        description: 'returning after local playback selects this computer',
      });

      // A settings change can reconnect a failed tab without clicking Retry.
      await changeJellyfin('serverUrl', serverUrl + 'broken/');
      await home.waitFor(
        "!retry.hidden && webStatus.textContent.includes('Could not open Jellyfin')",
        {
          description: 'failed Jellyfin server after changing Settings',
        },
      );
      await changeJellyfin('serverUrl', serverUrl + 'recovered/');
      const recovered = await session.openPage(serverUrl + 'recovered/web/index.html');
      await recovered.waitFor("document.title === 'Recovered Jellyfin'", {
        description: 'the new Jellyfin server loaded without Retry',
      });
      await waitUntil(webVisible, { description: 'reconnected Jellyfin visible' });
      await home.waitFor('retry.hidden', { description: 'new Jellyfin connection clears failure' });
      await home.evaluate('document.querySelector("header [data-action=paste]").click()');
      await waitUntil(async () => (await webVisible()) === false, {
        description: 'Paste URL above Jellyfin',
      });
      await home.evaluate("document.getElementById('link').close()");
      await waitUntil(async () => (await webVisible()) === true, {
        description: 'Jellyfin restored',
      });
      // Serve a local document in the real YouTube partition without contacting YouTube.
      await main.evaluate(`process.mainModule.require('electron').session
        .fromPartition('persist:youtube-browser').protocol.handle('https', async (request) => {
          if (!globalThis.releaseYoutube) {
            await new Promise(resolve=>{ globalThis.releaseYoutube = resolve; });
            return Response.redirect('https://www.google.com/sorry/index');
          }
          if (request.url === 'https://www.google.com/sorry/index') {
            globalThis.youtubeChallenge = true;
            return Response.redirect('https://www.youtube.com/');
          }
          return new Response('<title>YouTube fixture</title><a href="/watch?v=abcdefghijk">Queue</a>',
            {headers:{'content-type':'text/html'}}); }); true`);
      await home.evaluate('youtubeTab.click()');
      await main.waitFor('Boolean(globalThis.releaseYoutube)', {
        description: 'YouTube request started',
      });
      assert.equal(await main.evaluate(`${youtubeView}.getVisible()`), false);
      await main.evaluate('globalThis.releaseYoutube(); true');
      const youtube = await session.openPage('https://www.youtube.com/');
      await youtube.waitFor("document.title === 'YouTube fixture'", {
        description: 'embedded YouTube',
      });
      await main.waitFor(`${youtubeView}.getVisible()`, {
        description: 'YouTube visible after loading',
      });
      assert.equal(await webVisible(), false);
      assert.equal(await main.evaluate('globalThis.youtubeChallenge'), true);
      assert.equal(
        await main.evaluate(`${youtubeView}.webContents.getURL()`),
        'https://www.youtube.com/',
      );
      // Shift-click the link directly. Keyboard focus can still be moving between embedded tabs.
      const link = await youtube.evaluate<{ x: number; y: number }>(`(() => {
        const box = document.querySelector('a').getBoundingClientRect();
        return { x: box.x + box.width / 2, y: box.y + box.height / 2 };
      })()`);
      // A newly visible child view can drop the press before its first hit test.
      await waitUntil(
        async () => {
          await youtube.send('Input.dispatchMouseEvent', { type: 'mouseMoved', ...link });
          return youtube.evaluate<boolean>("document.querySelector('a').matches(':hover')");
        },
        { description: 'YouTube link under the pointer' },
      );
      for (const type of ['mousePressed', 'mouseReleased'])
        await youtube.send('Input.dispatchMouseEvent', {
          type,
          ...link,
          button: 'left',
          clickCount: 1,
          modifiers: 8,
        });
      await youtube.waitFor(
        "document.getElementById('subminer-youtube-toast')?.textContent === 'Queued in mpv'",
        { description: 'YouTube queue confirmation in the same tab' },
      );
      await session.mpv.command('playlist-clear');
      const standalone = `process.mainModule.require('electron').BrowserWindow.getAllWindows()
        .find(w=>w.webContents.getURL() === 'https://www.youtube.com/')`;
      assert.equal(await main.evaluate(`Boolean(${standalone})`), false);
      await session.runAppCommand('--youtube-browser');
      await main.waitFor(`Boolean(${standalone})`, { description: 'standalone YouTube from CLI' });
      // During teardown macOS can still list the window after its webContents is destroyed.
      await main.evaluate(`new Promise(resolve => {
        const window = ${standalone};
        window.once('closed', () => resolve(true));
        window.close();
      })`);
      // Closing a second window can leave Home occluded on macOS. Bring it
      // forward so Chromium delivers layout and intersection notifications.
      await main.evaluate(`${homeWindow}.show(); ${homeWindow}.focus()`);
      await home.evaluate('jellyfinTab.click()');
      await waitUntil(webVisible, {
        description: 'Jellyfin visible after switching back from YouTube',
      });
      await home.evaluate(
        'libraryTab.click(); jellyfinTab.click(); libraryTab.click(); add.click()',
      );
      await home.waitFor('grid.childElementCount === 1', { description: 'one local show' });
      assert.ok(
        await home.evaluate(`(() => {
        const small = grid.firstChild.offsetWidth;
        posterSize.querySelector('[value=large]').click();
        return grid.firstChild.offsetWidth > small;
      })()`),
      );
      await home.waitFor('!discover.hidden', {
        description: 'library reports an unstarted title',
      });
      await home.evaluate("homeBrand.querySelector('img').click()");
      assert.ok(
        await home.evaluate("homeTab.ariaCurrent === 'page' && !home.hidden && library.hidden"),
      );
      assert.equal(await home.evaluate('picks.childElementCount'), 1);
      await home.evaluate('picks.firstChild.click()');
      assert.ok(
        await home.evaluate("!details.hidden && playShow.innerText.includes('Play S1 E1')"),
      );
      await home.evaluate('detailsBack.click();libraryTab.click()');
      await home.evaluate(
        "search.value='Show';search.dispatchEvent(new Event('input'));grid.firstChild.click()",
      );
      assert.ok(
        await home.evaluate(
          "!details.hidden && library.hidden && detailsBack.innerText.includes('Library')",
        ),
      );
      await home.waitFor(
        "info.querySelector('p')?.textContent === 'Fixture synopsis\\n\\nMore & more'",
        { description: 'cached description' },
      );
      const cover = await home.waitFor(
        "((img) => img?.naturalWidth && [img.naturalWidth, img.naturalHeight, img.src.split(';')[0]])(info.querySelector('img'))",
        { description: 'decoded cached cover' },
      );
      assert.deepEqual(
        cover,
        hasWebp ? [320, 448, 'data:image/webp'] : [640, 896, 'data:image/png'],
      );
      assert.equal(await home.evaluate('grid.childElementCount'), 1);
      assert.ok(await home.evaluate("playShow.innerText.includes('Play S1 E1')"));
      await home.evaluate("season.value='2';season.dispatchEvent(new Event('change'))");
      await home.waitFor("episodes.innerText.includes('A new beginning')", {
        description: 'second season with a local episode title',
      });
      await home.evaluate("season.value='1';season.dispatchEvent(new Event('change'))");
      const second = path.join(folder, 'Show - S01E02 - 002 - Second chance [1080p].mkv');
      fs.copyFileSync(path.join(session.root, 'clip.mkv'), second);
      await home.waitFor('episodes.childElementCount === 2', {
        description: 'live episode update',
      });
      const firstEpisodeButton = 'episodes.firstChild.firstChild';
      const secondEpisodeButton = 'episodes.lastChild.firstChild';
      assert.equal(await home.evaluate(firstEpisodeButton + '.textContent'), '▶Episode 1');
      assert.equal(await home.evaluate(firstEpisodeButton + '.title'), path.join(folder, '01.mkv'));
      assert.equal(
        await home.evaluate(secondEpisodeButton + '.lastChild.textContent'),
        'Second chance',
      );
      assert.equal(await home.evaluate(secondEpisodeButton + '.title'), second);
      assert.ok(await home.evaluate("!episodes.querySelector('.restart:not([hidden])')"));
      assert.equal(authorizations, 4);
      await home.waitFor(
        "!scan.disabled && !document.querySelector('footer progress:not([hidden])')",
        { description: 'episode lookup finished' },
      );
      assert.equal(
        await main.evaluate(
          "globalThis.homeRequests.filter(url => url === 'https://s4.anilist.co/fixture.png').length",
        ),
        1,
      );
      await home.evaluate("chooseMatch.click();matchQuery.value='#42';findMatch.click()");
      await home.waitFor("matches.innerText.includes('Manual title')", {
        description: 'manual AniList ID search',
      });
      await home.evaluate('matches.firstChild.click()');
      await home.waitFor(
        "!picker.open && info.innerText.includes('Corrected entry') && !resetMatch.hidden && !chooseMatch.disabled",
        { description: 'manual metadata link' },
      );
      // Saving a show link triggers a rescan that can temporarily disable the episode picker.
      await home.waitFor('!linkEpisodes.disabled && (linkEpisodes.click(), picker.open)', {
        description: 'episode picker available after the metadata rescan',
      });
      await home.evaluate(
        "tmdbSeason.value='0';firstEpisode.value='5';matchQuery.value='Drama';findMatch.click()",
      );
      await home.waitFor("matches.innerText.includes('Manual drama')", {
        description: 'independent TMDB title search',
      });
      await home.evaluate('matches.firstChild.click()');
      await home.waitFor(
        "!picker.open && episodes.innerText.includes('A hidden pilot') && episodes.innerText.includes('Second chance') && chooseMatch.innerText.includes('AniList #42')",
        { description: 'TMDB episode link keeps the AniList match and local title' },
      );
      await home.evaluate(
        "chooseMatch.click();provider.value='tmdb';matchQuery.value='Drama';findMatch.click()",
      );
      await home.waitFor("matches.innerText.includes('Manual drama')", {
        description: 'manual TMDB title search',
      });
      await home.evaluate('matches.firstChild.click()');
      await home.waitFor(
        "!picker.open && info.innerText.includes('TMDB entry') && chooseMatch.innerText.includes('TMDB #65') && !chooseMatch.disabled && episodes.childElementCount === 2",
        { description: 'replace AniList link with TMDB' },
      );
      assert.ok(await home.evaluate("episodes.innerText.includes('A hidden pilot')"));
      await home.evaluate(secondEpisodeButton + '.click()');
      await waitUntil(async () => (await mpvProperty('path')) === second, {
        description: 'second episode playing in mpv',
      });
      await session.mpv.command('set_property', 'pause', true);
      await home.evaluate('detailsBack.click()');
      assert.ok(
        await home.evaluate(
          "details.hidden && !library.hidden && search.value === 'Show' && document.activeElement === grid.firstChild",
        ),
      );
      await home.evaluate('homeTab.click()');
      const db = new Database(path.join(session.root, 'config', 'SubMiner', 'immersion.sqlite'));
      try {
        // The app can still be committing a rescan when the fixture writes a checkpoint.
        db.exec('PRAGMA busy_timeout = 2500');
        db.prepare(
          `INSERT INTO imm_videos(video_key,canonical_title,source_type,source_path,duration_ms)
          VALUES ('fixture','Show',1,?,15000)`,
        ).run(second);
        const record =
          db.prepare(`INSERT INTO imm_sessions(session_uuid,video_id,started_at_ms,status,ended_media_ms)
          SELECT ?,video_id,?,2,? FROM imm_videos WHERE video_key='fixture'`);
        record.run('legacy', 50, 2000);
        await home.evaluate("localStorage.setItem('home.dismissed.show','legacy')");
        await home.send('Page.reload');
        await waitUntil(
          async () =>
            db
              .prepare(
                "SELECT 1 FROM imm_watching_dismissals WHERE show_key='show' AND session_uuid='legacy' AND dismissed=1",
              )
              .get(),
          { description: 'importing the previous Home dismissal' },
        );
        await home.waitFor(
          "!localStorage.getItem('home.dismissed.show') && !hero.childElementCount && !start.hidden && discover.hidden && grid.childElementCount === 1",
          { description: 'legacy dismissal stays hidden after migration' },
        );
        assert.equal(
          await home.evaluate("posterSize.querySelector('[aria-pressed=true]').value"),
          'large',
        );
        await home.evaluate('libraryTab.click();grid.firstChild.click()');
        assert.ok(await home.evaluate("playShow.innerText.includes('Resume S1 E2 at 0:02')"));
        await home.evaluate(secondEpisodeButton + '.focus()');
        record.run('partial', 100, 5000);
        await home.waitFor(
          `episodes.lastChild.innerText.includes('In progress · 0:05') &&
           episodes.querySelector('progress')?.position === 5 / 15 &&
           document.activeElement === ${secondEpisodeButton} && !episodes.firstChild.querySelector('small')`,
          {
            description:
              'live episode progress preserves focus and leaves skipped episodes unmarked',
          },
        );
        await home.evaluate('homeTab.click()');
        await home.waitFor("hero.innerText.includes('0:05') && hero.innerText.includes('Resume')", {
          description: 'live resume checkpoint',
        });
        await home.evaluate('allEpisodes.click()');
        assert.ok(
          await home.evaluate(
            "!details.hidden && home.hidden && detailsBack.innerText.includes('Home')",
          ),
        );
        await home.send('Input.dispatchKeyEvent', {
          type: 'keyDown',
          key: 'Escape',
          code: 'Escape',
          windowsVirtualKeyCode: 27,
        });
        await home.waitFor(
          'details.hidden && !home.hidden && document.activeElement === allEpisodes',
          {
            description: 'Escape returns to the Home playback card',
          },
        );
        // Slow playback so a load at zero cannot reach the checkpoint during the poll.
        await session.mpv.command('set_property', 'speed', 0.1);
        await home.evaluate('allEpisodes.click()');
        for (const [button, expected] of [
          ['playShow', 5],
          ["episodes.querySelector('.restart:not([hidden])')", 0],
          [secondEpisodeButton, 5],
        ] as const) {
          const previousEntry = await mpvProperty('playlist/0/id');
          await home.evaluate(button + '.click()');
          await home.waitFor('feedback.hidden', { description: 'Home sent playback request' });
          const position = await waitUntil(
            async () => {
              const entry = await mpvProperty('playlist/0/id');
              if (
                entry == null ||
                entry === previousEntry ||
                (await mpvProperty('path')) !== second
              )
                return;
              const seconds = await mpvProperty('time-pos');
              if (typeof seconds === 'number') return { seconds };
            },
            { description: 'newly loaded episode in mpv', timeoutMs: 10000 },
          );
          assert.ok(
            Math.abs(position.seconds - expected) < 0.5,
            button + ' started at ' + position.seconds,
          );
        }
        await home.evaluate('detailsBack.click()');
        await session.mpv.command('set_property', 'speed', 1);
        await home.evaluate("hero.querySelector('.dismiss').click()");
        await home.waitFor(
          "!hero.childElementCount && !start.hidden && feedback.querySelector('button') !== null",
          {
            description: 'dismissal saved with Undo available',
          },
        );
        await home.evaluate("feedback.querySelector('button').click()");
        await home.waitFor('hero.childElementCount === 1 && start.hidden', {
          description: 'undo restores the show',
        });
        await home.evaluate("hero.querySelector('.dismiss').click();scan.click()");
        await home.waitFor(
          '!scan.disabled && !hero.childElementCount && grid.childElementCount === 1',
          {
            description: 'removing a card leaves its library entry intact',
          },
        );
        assert.ok(
          db
            .prepare(
              "SELECT 1 FROM imm_sessions WHERE session_uuid='partial' AND ended_media_ms=5000",
            )
            .get(),
        );
        record.run('finished', 200, 15000);
        db.exec("UPDATE imm_videos SET watched=1 WHERE video_key='fixture'");
        await home.waitFor(
          "hero.innerText.includes('Season 2, episode 1') && hero.innerText.includes('Up next')",
          {
            description: 'watching again restores the show at the next season',
          },
        );
        await home.evaluate('allEpisodes.click()');
        assert.ok(await home.evaluate("playShow.innerText.includes('Play S2 E1')"));
        assert.ok(await home.evaluate("!episodes.querySelector('small')"));
        await home.evaluate("season.value='1';season.dispatchEvent(new Event('change'))");
        assert.ok(
          await home.evaluate(
            "episodes.lastChild.innerText.includes('Watched') && !episodes.querySelector('progress, .restart:not([hidden])')",
          ),
        );
        await home.evaluate('playShow.click();detailsBack.click()');
        await waitUntil(
          async () => (await mpvProperty('path')) === path.join(later, 'S02E01-Pilot.mkv'),
          {
            description: 'playing the next season from the show page',
          },
        );
        await session.mpv.command('set_property', 'pause', true);
        const other = path.join(path.dirname(folder), 'Other S01E01.mkv');
        fs.copyFileSync(path.join(session.root, 'clip.mkv'), other);
        db.prepare(
          `INSERT INTO imm_videos(video_key,canonical_title,source_type,source_path,duration_ms)
          VALUES ('other','Other',1,?,15000)`,
        ).run(other);
        db.exec(`INSERT INTO imm_sessions(session_uuid,video_id,started_at_ms,status,ended_media_ms)
          SELECT 'other',video_id,150,2,3000 FROM imm_videos WHERE video_key='other'`);
        await home.waitFor('watchList.childElementCount === 1', {
          description: 'second show on Home',
        });
        await home.evaluate('watchList.querySelector("b").click()');
        assert.ok(
          await home.evaluate(
            "!details.hidden && playShow.innerText.includes('Resume S1 E1 at 0:03')",
          ),
        );
        await home.evaluate('detailsBack.click();watchList.querySelector(".watchPlay").click()');
        await waitUntil(async () => (await mpvProperty('path')) === other, {
          description: 'direct playback from the Currently Watching play icon',
        });
        assert.ok(await home.evaluate('details.hidden && !home.hidden'));
      } finally {
        db.close();
      }
    } finally {
      sockets.close();
      server.close();
      server.closeAllConnections();
      await session.dispose();
    }
  },
);

test(
  'Home preserves unsaved Settings edits and the selected Stats view across tab switches',
  { timeout: 90000 },
  async () => {
    const probe = createServer();
    probe.listen(0, '127.0.0.1');
    await once(probe, 'listening');
    const address = probe.address();
    assert.ok(address && typeof address !== 'string');
    probe.close();
    await once(probe, 'close');
    const session = await startE2eSession({
      config: {
        stats: { serverPort: address.port, autoStartServer: false },
        immersionTracking: { enabled: true },
        jellyfin: { enabled: true, serverUrl: '' },
      },
    });
    try {
      await session.runAppCommand('--start', '--background');
      const home = await session.openPage('home/index.html');
      await home.waitFor('!start.hidden', { description: 'Home ready without a library' });
      assert.equal(await home.evaluate('jellyfinTab.hidden'), true);
      assert.ok(await home.evaluate('jellyfin.checkVisibility()'));
      await home.evaluate('jellyfin.click()');
      const setup = await session.openPage('data:text/html');
      assert.equal(await setup.evaluate('document.title'), 'Jellyfin Setup');
      // Let CDP acknowledge the command before Done closes its own target.
      await setup.evaluate("setTimeout(() => document.getElementById('done').click(), 0)");
      await waitUntil(
        async () =>
          !(await listCdpTargets(session.cdpPort)).some(
            (target) => target.title === 'Jellyfin Setup',
          ),
        { description: 'Jellyfin Setup closed' },
      );
      const url = 'http://127.0.0.1:' + address.port;
      assert.ok(
        !(await listCdpTargets(session.cdpPort)).some((target) => target.url.startsWith(url)),
      );
      const main = await session.mainProcess();
      const visibleTab = `process.mainModule.require('electron').BrowserWindow.getAllWindows()
        .find(w=>w.webContents.getURL().includes('home/index.html'))
        .contentView.children.filter(view=>view.getVisible()).map(view=>view.webContents.getURL()).join()`;
      await home.evaluate('settingsTab.click()');
      const settings = await session.openPage('settings/index.html');
      await settings.waitFor("document.querySelectorAll('.category-button').length > 0", {
        description: 'Settings loaded the configuration',
      });
      assert.equal(await main.evaluate(visibleTab), await settings.evaluate('location.href'));
      assert.equal(await home.evaluate('settingsTab.ariaCurrent'), 'page');
      await main.evaluate(`process.mainModule.require('electron').webContents.getAllWebContents()
        .find(contents => contents.getURL().endsWith('/settings/index.html'))
        .ipc.handleOnce('config:get-settings-snapshot', () => { throw new Error('fixture failure'); })`);
      await settings.evaluate("window.dispatchEvent(new Event('focus'))");
      await settings.waitFor("statusBanner.textContent === 'Could not refresh settings.'", {
        description: 'Settings reports a failed refresh',
      });
      await settings.evaluate("window.dispatchEvent(new Event('focus'))");
      await settings.waitFor("statusBanner.classList.contains('hidden')", {
        description: 'an unchanged snapshot clears the refresh warning',
      });
      assert.equal(
        await settings.evaluate(
          "window.configSettingsAPI.ankiSetup({ action: 'discover' }).then(result => result.ok)",
        ),
        true,
      );
      await settings.evaluate(`searchInput.value = 'Jellyfin';
        searchInput.dispatchEvent(new Event('input'))`);
      assert.deepEqual(
        await settings.evaluate(`(() => {
          const field = name => document.querySelector('[data-config-path="jellyfin.' + name + '"] input');
          const cast = document.querySelector('[data-config-path="jellyfin.castingMode"] select');
          const enabled = field('enabled');
          const server = field('serverUrl');
          const state = () => [cast.disabled, cast.value, Boolean(cast.title)];
          const initial = state();
          server.focus();
          const changeServer = value => {
            server.value = value;
            server.dispatchEvent(new Event('input'));
            return state();
          };
          const invalid = changeServer('localhost:8096');
          const credentials = changeServer('https://user:pass@media.example/');
          const configured = changeServer('http://localhost:8096/media/');
          const keptFocus = document.activeElement === server;
          cast.value = 'discovery';
          cast.dispatchEvent(new Event('change'));
          enabled.click();
          const disabled = state();
          enabled.click();
          const restored = state();
          cast.value = 'auto';
          cast.dispatchEvent(new Event('change'));
          server.value = '';
          server.dispatchEvent(new Event('input'));
          return { initial, invalid, credentials, configured, keptFocus, disabled, restored, cleared: state() };
        })()`),
        {
          initial: [true, 'auto', true],
          invalid: [true, 'auto', true],
          credentials: [true, 'auto', true],
          configured: [false, 'auto', false],
          keptFocus: true,
          disabled: [true, 'discovery', true],
          restored: [false, 'discovery', false],
          cleared: [true, 'auto', true],
        },
      );
      await settings.evaluate(`searchInput.value = 'Pause Video On Hover - Subtitles';
        searchInput.dispatchEvent(new Event('input'));
        document.querySelector('.field-row input').click()`);
      await home.evaluate('statsTab.click()');
      const dashboard = await session.openPage(url);
      await dashboard.waitFor(
        "document.getElementById('tab-overview')?.getAttribute('aria-selected') === 'true'",
        { description: 'Stats overview' },
      );
      assert.equal(
        await dashboard.evaluate("fetch('/api/stats/overview').then(response => response.status)"),
        200,
      );
      await dashboard.evaluate("document.getElementById('tab-sessions').click()");
      await home.evaluate('settingsTab.click()');
      await main.waitFor(`${visibleTab}.endsWith('/settings/index.html')`, {
        description: 'Settings back in view',
      });
      assert.equal(await settings.evaluate('saveButton.textContent'), 'Save 1');
      await home.evaluate('statsTab.click()');
      await dashboard.waitFor(
        "document.getElementById('tab-sessions')?.getAttribute('aria-selected') === 'true'",
        { description: 'Stats retained its selection' },
      );
      await main.waitFor(`${visibleTab} === '${url}/'`, { description: 'Stats back in view' });
      await home.evaluate("homeBrand.querySelector('span').click()");
      await main.waitFor(`${visibleTab} === ''`, { description: 'Home hides embedded tabs' });
      assert.ok(await home.evaluate("homeTab.ariaCurrent === 'page' && !home.hidden"));

      // macOS sends `activate` when a running app is opened again from Finder or the Dock.
      await main.evaluate(`${homeWindow}.close()`);
      await main.waitFor(`!${homeWindow}`, { description: 'Home closes' });
      await main.evaluate("process.mainModule.require('electron').app.emit('activate')");
      await main.waitFor(`${homeWindow}?.isVisible() === true`, {
        description: 'opening the running app again reopens Home',
      });
    } finally {
      await session.dispose();
    }
  },
);
