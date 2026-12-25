import assert from 'node:assert/strict';
import { chmod, mkdtemp, mkdir, writeFile, rm, rename } from 'node:fs/promises';
import os from 'node:os';
import path from 'node:path';
import test from 'node:test';
import { Database } from '../../core/services/immersion-tracker/sqlite';
import { publishStats } from '../../core/services/immersion-tracker/library-catalog';
import { catalogVersion } from '../../core/services/immersion-tracker/library-schema';
import { ensureSchema } from '../../core/services/immersion-tracker/storage';
import { upsertCoverArt } from '../../core/services/immersion-tracker/query-maintenance';
import { createLibrary } from './library-test-support';
import { readNfo } from './sidecars';
import { libraryDescription } from '../../shared/library-media';
import type { FileRow } from './library-store';
import { scanFolders, type SidecarCache } from './scan';
import { embeddedLabel, folderEpisodes, parseVideos } from './parse';
import type { HomeUpdate, Show } from '../../home/types';

test('numeric series names do not replace episode numbers', async () => {
  for (const name of [
    '3-gatsu no Lion',
    '7 Seeds',
    '100-man no Inochi',
    '91 Days',
    '86 Eighty-Six',
  ]) {
    const files = [1, 2, 3].map((n) => name + ' - 0' + n + ' [1080p].mkv');
    const parsed = await parseVideos(files, name, null);
    assert.deepEqual(
      files.map((file) => parsed.get(file)?.episode),
      [1, 2, 3],
      name,
    );
  }
  const files = ['86 - 01.mkv', '86 - 02.mkv', '01 - Pilot.mkv'];
  const parsed = await parseVideos(files, '86', 1);
  assert.deepEqual(
    files.map((file) => parsed.get(file)?.episode),
    [1, 2, 1],
  );
});

test('bracketed ratios stay out of episode markers and numeric folders allow longer names', async () => {
  const names = ['86 Eighty-Six 01 [4x3].mkv', '86 Eighty-Six 02 [16x9].mkv', '86 1x03.mkv'];
  const result = await parseVideos(names, '86', null);
  assert.deepEqual(
    [...result.values()].map((item) => [item.season, item.episode]),
    [
      [null, 1],
      [null, 2],
      [1, 3],
    ],
  );
});

test('equivalent roots retain one copy and a failed commit cannot publish new shows', async () => {
  const dir = await mkdtemp(path.join(os.tmpdir(), 'home-roots-'));
  const file = path.join(dir, 'catalog.sqlite');
  const db = new Database(file);
  const folder = path.join(dir, 'Videos');
  await mkdir(folder);
  await writeFile(path.join(folder, 'Alpha S01E01.mkv'), '');
  ensureSchema(db);
  for (const name of [folder, folder + path.sep])
    db.prepare('INSERT INTO home_folders VALUES(?)').run(name);
  let finish: () => void;
  let latest: Show[] = [];
  let warnings: string[] = [];
  const home = createLibrary(file, {
    lookup: async () => null,
    emit(event) {
      if (event.type === 'shows' && event.reset) latest = event.shows;
      if (event.type === 'status' && !event.status.scanning && !event.status.pending) {
        warnings = event.status.warnings;
        finish();
      }
    },
  });
  function run(action: () => void) {
    return new Promise<void>((resolve) => {
      finish = resolve;
      action();
    });
  }
  try {
    await run(() => home.add([folder + path.sep + '.']));
    assert.deepEqual(
      latest.map((show) => show.title),
      ['Alpha'],
    );
    assert.equal(latest[0]?.episodes.length, 1);
    assert.equal(db.prepare('SELECT path FROM home_folders').all().length, 1);
    await writeFile(path.join(folder, 'Beta S01E01.mkv'), '');
    db.exec(
      "CREATE TRIGGER reject_new BEFORE INSERT ON home_files BEGIN SELECT RAISE(ABORT, 'failed'); END",
    );
    await run(home.scan);
    assert.ok(warnings.some((message) => message.includes('Scan failed')));
    assert.deepEqual(
      latest.map((show) => show.title),
      ['Alpha'],
    );
    await run(() => home.remove(folder + path.sep));
    assert.deepEqual(latest, []);
  } finally {
    home.close();
    db.close();
    await rm(dir, { recursive: true, force: true });
  }
});

test('Home retries a scan after a Stats correction without publishing removed or incomplete shows', async () => {
  const dir = await mkdtemp(path.join(os.tmpdir(), 'home-concurrent-'));
  const file = path.join(dir, 'catalog.sqlite');
  const folder = path.join(dir, 'Videos');
  await mkdir(folder);
  await writeFile(path.join(folder, 'Alpha S01E01 - Real Pilot.mkv'), '');
  const db = new Database(file);
  ensureSchema(db);
  db.exec(`INSERT INTO imm_anime(anime_id,normalized_title_key,canonical_title,anilist_id)
    VALUES(1,'alpha','Alpha',10);
    INSERT INTO imm_videos(video_id,video_key,source_type,source_path,canonical_title,parsed_title,parsed_season,parsed_episode,duration_ms,anime_id)
    VALUES(1,'local:/alpha.mkv',1,'/alpha.mkv','Alpha','Alpha',1,1,1200000,1);`);
  publishStats(db, 1);
  const initial = catalogVersion(db);
  publishStats(db, 1);
  assert.equal(catalogVersion(db), initial);
  db.prepare(
    "INSERT INTO home_files(path,title,key,season,episode) VALUES(?,'Beta','beta',1,1)",
  ).run(path.join(folder, 'Beta S01E01.mkv'));
  db.exec(`INSERT INTO library_titles(key,local,data) VALUES('beta','{}','null');
    INSERT INTO library_episode_titles(key,season,data) VALUES('alpha',1,'{"titles":{"1":"Old Pilot"}}')`);
  const batches: Show[][] = [];
  let parses = 0;
  let selected: number | undefined;
  let done!: () => void;
  const ready = new Promise<void>((resolve) => {
    done = resolve;
  });
  const home = createLibrary(file, {
    lookup: async () => null,
    async parse(...args) {
      if (++parses === 1) {
        db.exec('UPDATE imm_anime SET anilist_id=22 WHERE anime_id=1');
        publishStats(db, 1, true);
      }
      return parseVideos(...args);
    },
    emit(event) {
      if (event.type === 'shows') {
        batches.push(structuredClone(event.shows));
        selected = event.shows[0]?.details?.providerId;
      }
      if (event.type === 'status' && !event.status.scanning && !event.status.pending) done();
    },
  });
  try {
    home.add([folder]);
    await ready;
    assert.equal(parses, 1);
    assert.equal(selected, 22);
    assert.equal(batches[0]?.[0]?.key, 'beta');
    for (const batch of batches.slice(1)) {
      assert.deepEqual(
        batch.map((show) => show.key),
        ['alpha'],
      );
      assert.equal(batch[0]?.details?.providerId, 22);
      assert.deepEqual(batch[0]?.episodeTitles?.[1]?.titles, {});
    }
  } finally {
    home.close();
    db.close();
    await rm(dir, { recursive: true, force: true });
  }
});

test(
  'a rescan recovers an unreadable episode NFO after only its permissions change',
  { skip: process.platform === 'win32' || process.getuid?.() === 0 },
  async () => {
    const dir = await mkdtemp(path.join(os.tmpdir(), 'home-nfo-retry-'));
    const file = path.join(dir, 'Show S01E01.mp4');
    const nfo = path.join(dir, 'Show S01E01.nfo');
    const previous = new Map<string, FileRow>();
    const sidecars: SidecarCache = new Map();
    const scan = () =>
      scanFolders({
        folders: new Set([dir]),
        previous,
        sidecars,
        parse: parseVideos,
        cancelled: () => false,
        mounted: () => true,
        observe: () => {},
        offline: () => assert.fail('folder must be readable'),
        add: (row) => previous.set(row.path, row),
      });
    try {
      await writeFile(file, '');
      await writeFile(
        nfo,
        '<episodedetails><title>Pilot</title><episode>4</episode></episodedetails>',
        { mode: 0o000 },
      );
      await scan();
      assert.equal(previous.get(file)?.episode, 1);
      assert.equal(sidecars.has(file), false);
      await chmod(nfo, 0o600);
      await scan();
      assert.equal(previous.get(file)?.episode, 4);
      assert.equal(previous.get(file)?.label, 'Pilot');
      assert.equal(sidecars.has(file), true);
    } finally {
      await rm(dir, { recursive: true, force: true });
    }
  },
);

test('NFO text is bounded and malformed line breaks stay plain text', async () => {
  const dir = await mkdtemp(path.join(os.tmpdir(), 'home-nfo-'));
  const file = path.join(dir, 'tvshow.nfo');
  try {
    await writeFile(
      file,
      '<tvshow><title>' +
        'x'.repeat(2000) +
        '</title><plot>First&lt;br / &gt;Second&lt;br' +
        ' '.repeat(100000) +
        'end</plot></tvshow>',
    );
    const { details } = await readNfo(file);
    assert.equal(details.name?.length, 512);
    assert.equal(details.description?.length, 16384);
    assert.equal(libraryDescription(details.description), 'First\nSecond<br');
  } finally {
    await rm(dir, { recursive: true, force: true });
  }
});

test('cancelling a scan during the second batch discards the partial directory', async () => {
  const dir = await mkdtemp(path.join(os.tmpdir(), 'home-cancel-'));
  try {
    await Promise.all(
      Array.from({ length: 65 }, (_, i) =>
        writeFile(path.join(dir, 'Show S01E' + (i + 1) + '.mkv'), ''),
      ),
    );
    let batches = 0;
    let added = 0;
    await scanFolders({
      folders: new Set([dir]),
      previous: new Map(),
      mounted: () => true,
      observe: () => {},
      offline: () => assert.fail('directory must be available'),
      parse: (...args) => {
        batches++;
        return parseVideos(...args);
      },
      cancelled: () => batches === 2,
      add: () => added++,
    });
    assert.equal(batches, 2);
    assert.equal(added, 0);
  } finally {
    await rm(dir, { recursive: true, force: true });
  }
});

test('Home waits a week after a missed match and retries saved titles quietly', async () => {
  const dir = await mkdtemp(path.join(os.tmpdir(), 'home-match-retry-'));
  const dbPath = path.join(dir, 'catalog.sqlite');
  const folder = path.join(dir, 'Videos');
  const db = new Database(dbPath);
  let lookups = 0;
  async function scan() {
    const progress: boolean[] = [];
    let idle: () => void;
    const done = new Promise<void>((resolve) => {
      idle = resolve;
    });
    const home = createLibrary(dbPath, {
      lookup: async () => {
        lookups++;
        return null;
      },
      emit(event) {
        if (event.type !== 'status' || event.status.scanning) return;
        if (event.status.pending) progress.push(event.status.showMetadataProgress);
        else idle();
      },
    });
    try {
      home.scan(true);
      await done;
      return progress;
    } finally {
      home.close();
    }
  }
  try {
    await mkdir(folder);
    await writeFile(path.join(folder, 'Alpha S01E01.mkv'), '');
    ensureSchema(db);
    db.prepare('INSERT INTO home_folders VALUES(?)').run(folder);
    const week = 7 * 86400000;
    const start = Date.now();
    assert.deepEqual(await scan(), [true]);
    const { retryAt } = db.prepare('SELECT retryAt FROM library_titles').get() as {
      retryAt: number;
    };
    assert.ok(retryAt >= start + week && retryAt <= Date.now() + week);
    assert.deepEqual(await scan(), []);
    assert.equal(lookups, 1);
    db.exec('UPDATE library_titles SET retryAt=1');
    assert.deepEqual(await scan(), [false]);
    assert.equal(lookups, 2);
  } finally {
    db.close();
    await rm(dir, { recursive: true, force: true });
  }
});

test('successful season artwork does not clear a failed series poster retry deadline', async () => {
  const dir = await mkdtemp(path.join(os.tmpdir(), 'home-poster-retry-'));
  const dbPath = path.join(dir, 'catalog.sqlite');
  const folder = path.join(dir, 'Series');
  const db = new Database(dbPath);
  try {
    await mkdir(folder);
    await writeFile(path.join(folder, 'Series S02E01.mkv'), '');
    ensureSchema(db);
    db.exec(`INSERT INTO library_titles(key,data,local) VALUES('series','{"providerId":1,"poster":"https://s4.anilist.co/series.jpg"}','{}');
      INSERT INTO library_seasons VALUES('series',2,'{"providerId":2,"poster":"https://s4.anilist.co/season.jpg"}');`);
    const requests: string[] = [];
    let idle: () => void;
    const home = createLibrary(dbPath, {
      lookup: async () => null,
      download: async (url) => {
        requests.push(url);
        return url.endsWith('series.jpg') ? null : Buffer.from([255, 216, 255]);
      },
      emit(event) {
        if (event.type === 'status' && !event.status.pending && !event.status.scanning) idle();
      },
    });
    try {
      for (let i = 0; i < 2; i++) {
        const ready = new Promise<void>((resolve) => {
          idle = resolve;
        });
        if (i === 0) home.add([folder]);
        else home.scan();
        await ready;
      }
      assert.deepEqual(requests, [
        'https://s4.anilist.co/series.jpg',
        'https://s4.anilist.co/season.jpg',
      ]);
    } finally {
      home.close();
    }
  } finally {
    db.close();
    await rm(dir, { recursive: true, force: true });
  }
});

test('mixed folders, numeric roots and fractional recaps preserve distinct playback identities', async () => {
  const dir = await mkdtemp(path.join(os.tmpdir(), 'home-mixed-'));
  const root = path.join(dir, 'Videos');
  const shows = new Map<string, Show>();
  let finish: () => void;
  const scanned = new Promise<void>((resolve) => {
    finish = resolve;
  });
  const home = createLibrary(path.join(dir, 'catalog.sqlite'), {
    lookup: async () => null,
    emit(event) {
      if (event.type === 'shows' && event.reset) {
        shows.clear();
        for (const show of event.shows) shows.set(show.title, show);
      }
      if (event.type === 'status' && event.status.total && !event.status.scanning) finish();
    },
  });
  try {
    for (const name of [
      'Movies/Ghost in the Shell SAC_2045',
      'Movies/Apollo 13',
      'Movies/Mobile Suit Gundam 00',
      'Movies/1917',
      'Movies/2012',
      'Films/Room 237',
      'Shows/Frieren 12',
      'Shows/Dandadan 11',
      'Solo/Season 1/S01E01',
      'Solo/Specials/OVA',
      'Movies/Mob Psycho 100',
      'Movies/Interviews/Cast talk',
      'Movies/NCOP1',
      'Spirited Away (2001)/Movie',
      'Princess Mononoke (1997)/Movie',
      'Bonus/Specials/Feature',
      'Movies/Your Name (2016)',
      'Movies/Your Name (2016) - Trailer',
      'Movies/extras/Production',
      'Frieren/[SubsPlease] Sousou no Frieren - 01',
      'Frieren/NCOP01',
      'Frieren/Special 01',
      'Monogatari/Bakemonogatari 01',
      'Monogatari/Bakemonogatari 02',
      'Monogatari/Nisemonogatari 01',
      'Flat/Flat S01E01',
      'Flat/Flat S02E01',
      'Movies/Perfect Blue 1997 1080p BluRay',
      'Movies/Kimi.no.Na.wa.2016.1080p.BluRay.x264',
      'Urusei.Yatsura.2022/Urusei.Yatsura.2022.S01E01.1080p.WEB',
      'Shows/Apple S01E01',
      'Shows/Apple S01E02 - Interview',
      'Shows/86 - 03 - Trailer',
      'Shows/Orange S01E02',
      'Overlord/Season 3/Overlord III - Episode 05',
      'Overlord/Season 3/Overlord III - Episode 06',
      'Movie Night/Movie Night - 01',
      'Movie Night/Movie Night - 02',
      '91 Days/91 Days 05 (BD 1080p)',
      '3-gatsu no Lion/3-gatsu no Lion 05',
      '1917/1917 (2019)',
    ]) {
      const file = path.join(root, name + '.mkv');
      await mkdir(path.dirname(file), { recursive: true });
      await writeFile(file, '');
    }
    await writeFile(path.join(root, 'Movies/Apollo 13.nfo'), '<movie><plot>Mission</plot></movie>');
    for (const [name, id] of [
      ['Solo/season01-poster', 2],
      ['Bonus/Specials/poster', 4],
      ['Flat/Flat S01E01-poster', 5],
      ['Flat/poster', 1],
      ['Flat/season01-poster', 2],
      ['Shows/folder', 3],
    ] as const)
      await writeFile(path.join(root, name + '.jpg'), Buffer.from([255, 216, 255, id]));
    const numeric = path.join(dir, '86');
    await mkdir(numeric);
    for (const file of ['86 - 01', '86 Ep 02', '[Group] 86 - 05.5 (1080p)'])
      await writeFile(path.join(numeric, file + '.mkv'), '');
    home.setOnline(false);
    home.add([root, numeric]);
    await scanned;
    const numbers = (name: string) =>
      shows
        .get(name)
        ?.episodes.map((ep) => ep.episode)
        .sort();
    for (const title of [
      'Ghost in the Shell SAC 2045',
      'Apollo 13',
      'Mobile Suit Gundam 00',
      '1917',
      '2012',
      'Room 237',
      'Mob Psycho 100',
      'Spirited Away (2001)',
      'Princess Mononoke (1997)',
    ])
      assert.deepEqual(numbers(title), [null], title);
    assert.equal(shows.has('Interviews'), false);
    assert.equal(shows.has('Movies'), false);
    assert.equal(home.poster('bonus'), 'data:image/jpeg;base64,/9j/BA==');
    assert.equal(home.poster('solo'), 'data:image/jpeg;base64,/9j/Ag==');
    assert.deepEqual(numbers('Frieren'), [12]);
    assert.deepEqual(numbers('Dandadan'), [11]);
    assert.equal(home.poster('flat'), 'data:image/jpeg;base64,/9j/AQ==');
    assert.equal(shows.has('Your Name'), false);
    assert.equal(shows.has('Production'), false);
    assert.equal(shows.get('Sousou no Frieren')?.episodes.length, 3);
    assert.deepEqual(numbers('Bakemonogatari'), [1, 2]);
    assert.deepEqual(numbers('Nisemonogatari'), [1]);
    assert.equal(home.poster('apple'), null);
    assert.equal(home.poster('orange'), null);
    assert.equal(home.poster('flat', 1), 'data:image/jpeg;base64,/9j/Ag==');
    assert.equal(home.poster('flat', 2), 'data:image/jpeg;base64,/9j/AQ==');
    assert.deepEqual(numbers('Apple'), [1, 2]);
    assert.deepEqual(numbers('Orange'), [2]);
    assert.deepEqual(numbers('Urusei Yatsura (2022)'), [1]);
    assert.equal(shows.get('Kimi no Na wa (2016)')?.episodes[0]?.category, 'movie');
    assert.deepEqual(numbers('Overlord'), [5, 6]);
    assert.deepEqual(numbers('Movie Night'), [1, 2]);
    assert.deepEqual(numbers('91 Days'), [5]);
    assert.deepEqual(numbers('3-gatsu no Lion'), [5]);
    assert.deepEqual(numbers('86'), [1, 2, 3, null]);
    assert.equal(
      shows.get('86')?.episodes.find((ep) => ep.label === 'Episode 5.5')?.category,
      'special',
    );
    const movies = [...shows.values()].filter((show) => show.episodes[0]?.category === 'movie');
    assert.equal(movies.length, 9);
    assert.ok(
      movies.every((show) => show.episodes.length === 1 && show.episodes[0]?.episode === null),
    );
  } finally {
    home.close();
    await rm(dir, { recursive: true, force: true });
  }
});

test('overlapping folders share one lookup per show, cache results and respect local-only mode', async () => {
  const root = await mkdtemp(path.join(os.tmpdir(), 'subminer-library-'));
  const folder = path.join(root, 'Videos');
  const season = path.join(folder, 'Show', 'Season 2');
  await mkdir(season, { recursive: true });
  for (const file of ['02.mkv', '01.mp4', '01.srt']) await writeFile(path.join(season, file), '');
  const firstSeason = path.join(folder, 'Show', 'Season-01');
  await mkdir(firstSeason);
  await writeFile(path.join(firstSeason, 'S01E01-Pilot.mkv'), '');
  await writeFile(path.join(firstSeason, 'S01E02-A.Different.Title.mkv'), '');
  let lookups = 0;
  let parses = 0;
  let downloads = 0;
  const shows = new Map<string, Show>();
  let done: () => void;
  function idle() {
    return new Promise<void>((resolve) => {
      done = resolve;
    });
  }
  const deps = {
    parse: async (...args: Parameters<typeof parseVideos>) => {
      parses += args[0].length;
      return parseVideos(...args);
    },
    download: async () => {
      downloads++;
      return Buffer.from([0xff, 0xd8, 0xff]);
    },
    lookup: async () => {
      lookups++;
      return {
        name: 'Show',
        kind: 'anime' as const,
        description: 'Season two',
        format: 'TV',
        poster: 'https://s4.anilist.co/show.jpg',
      };
    },
    emit: (event: HomeUpdate) => {
      if (event.type === 'shows') {
        if (event.reset) shows.clear();
        for (const show of event.shows) shows.set(show.key, show);
      }
      if (event.type === 'status' && !event.status.scanning && !event.status.pending) done();
    },
  };
  const db = path.join(root, 'library.sqlite');
  let library = createLibrary(db, deps);
  try {
    const first = idle();
    library.add([folder, season]);
    await first;
    assert.equal(shows.size, 1);
    const show = [...shows.values()][0]!;
    assert.equal(show.title, 'Show');
    assert.deepEqual(show.episodes.map((ep) => ep.season).sort(), [1, 1, 2, 2]);
    assert.deepEqual(show.episodes.map((ep) => ep.episode).sort(), [1, 1, 2, 2]);
    assert.equal(show.details?.description, 'Season two');
    library.close();
    library = createLibrary(db, deps);
    const second = idle();
    library.scan();
    await second;
    assert.equal([...shows.values()][0]?.details?.description, 'Season two');
    assert.equal(lookups, 1);
    assert.equal(parses, 4);
    const disabled = idle();
    library.setOnline(false);
    await disabled;
    const other = path.join(folder, 'Other');
    await mkdir(other);
    await writeFile(path.join(other, '01.mkv'), '');
    const third = idle();
    library.scan();
    await third;
    assert.equal(lookups, 1);
    assert.equal(shows.size, 2);
    const enabled = idle();
    library.setOnline(true);
    await enabled;
    assert.equal(lookups, 2);
    assert.equal(downloads, 1);
    for (const item of shows.values())
      assert.equal(library.poster(item.key), 'data:image/jpeg;base64,/9j/');
    const removed = idle();
    library.remove(folder);
    await removed;
    const empty = idle();
    library.remove(season);
    await empty;
    assert.equal(shows.size, 0);
    library.close();
    // A pre-catalog Stats entry might have a different title for the exact same file.
    const stats = new Database(db);
    try {
      ensureSchema(stats);
      stats.exec(`INSERT INTO imm_anime(anime_id,normalized_title_key,canonical_title,anilist_id,description)
        VALUES(1,'original','Original',42,'From Stats')`);
      stats
        .prepare(
          `INSERT INTO imm_videos(video_id,video_key,anime_id,canonical_title,source_type,source_path,duration_ms)
        VALUES(1,'original',1,'Original',1,?,0)`,
        )
        .run(path.join(firstSeason, 'S01E01-Pilot.mkv'));
      upsertCoverArt(stats, 1, {
        anilistId: 42,
        coverUrl: 'https://s4.anilist.co/show.jpg',
        coverBlob: Buffer.from([0xff, 0xd8, 0xff, 1]),
        titleEnglish: 'Original',
        titleRomaji: null,
        episodesTotal: null,
      });
    } finally {
      stats.close();
    }
    library = createLibrary(db, deps);
    const restored = idle();
    library.add([folder]);
    await restored;
    assert.equal(shows.get(show.key)?.details?.providerId, 42);
    assert.equal(shows.get(show.key)?.details?.description, 'From Stats');
    assert.equal(lookups, 3); // Only the other, unwatched show needed another lookup.
    assert.equal(library.poster(show.key), 'data:image/jpeg;base64,/9j/AQ==');
    assert.equal(downloads, 1);
  } finally {
    library.close();
    await rm(root, { recursive: true, force: true });
  }
});

test('an offline season keeps its cached poster while another season is online', async () => {
  const root = await mkdtemp(path.join(os.tmpdir(), 'home-split-'));
  const mounts = ['first', 'second'].map((name) => path.join(root, name));
  let finish: () => void;
  let show: Show | undefined;
  const home = createLibrary(path.join(root, 'library.sqlite'), {
    lookup: async () => null,
    emit(event) {
      if (event.type === 'shows') show = event.shows[0];
      if (event.type === 'status' && !event.status.scanning && !event.status.pending) finish();
    },
  });
  function scan() {
    return new Promise<void>((resolve) => {
      finish = resolve;
      home.add(mounts);
    });
  }
  try {
    for (const [i, mount] of mounts.entries()) {
      const dir = path.join(mount, 'Show', 'Season ' + (i + 1));
      await mkdir(dir, { recursive: true });
      await writeFile(path.join(dir, '01.mkv'), '');
      await writeFile(path.join(dir, 'poster.jpg'), Buffer.from([255, 216, 255, i]));
    }
    await scan();
    const poster = home.poster('show', 2);
    assert.ok(poster);
    assert.notEqual(home.poster('show', 1), poster);
    await rename(mounts[1]!, path.join(root, 'disconnected'));
    await scan();
    assert.ok(show?.episodes.find((ep) => ep.season === 2)?.offline);
    assert.equal(home.poster('show', 2), poster);
  } finally {
    home.close();
    await rm(root, { recursive: true, force: true });
  }
});

test('local posters and NFO details survive a missing share, update after reconnection and need no requests', async () => {
  const root = await mkdtemp(path.join(os.tmpdir(), 'subminer-offline-'));
  const mount = path.join(root, 'library');
  const folder = path.join(mount, 'Show');
  const specials = path.join(folder, 'Specials');
  await mkdir(specials, { recursive: true });
  await writeFile(
    path.join(folder, 'tvshow.nfo'),
    '<tvshow><title>Show &amp; Co</title><plot><![CDATA[Local summary]]></plot><genre>Anime</genre></tvshow>',
  );
  await writeFile(path.join(folder, 'folder.jpg'), Buffer.from([255, 216, 255]));
  await writeFile(path.join(specials, 'Bonus.mkv'), '');
  await writeFile(
    path.join(specials, 'Bonus.nfo'),
    '<episodedetails><title>Bonus feature</title><season>0</season><episode>7</episode></episodedetails>',
  );
  const db = path.join(root, 'library.sqlite');
  let requests = 0;
  async function scan(expectedPoster: string | null = 'data:image/jpeg;base64,/9j/') {
    const shows = new Map<string, Show>();
    let finish: () => void;
    const done = new Promise<void>((resolve) => {
      finish = resolve;
    });
    const library = createLibrary(db, {
      lookup: async () => {
        requests++;
        return null;
      },
      emit: (event) => {
        if (event.type === 'shows') {
          if (event.reset) shows.clear();
          for (const show of event.shows) shows.set(show.key, show);
        }
        if (event.type === 'status' && !event.status.scanning && !event.status.pending) finish();
      },
    });
    try {
      library.add([mount]);
      await done;
      assert.equal(shows.size, 1);
      const show = [...shows.values()][0]!;
      assert.equal(show.details?.name, 'Show & Co');
      assert.equal(show.details?.kind, 'anime');
      assert.equal(show.episodes[0]?.season, 0);
      assert.equal(show.episodes[0]?.episode, 7);
      assert.equal(show.episodes[0]?.label, 'Bonus feature');
      assert.equal(library.poster(show.key), expectedPoster);
      assert.equal(requests, expectedPoster ? 0 : 1);
      return show;
    } finally {
      library.close();
    }
  }
  try {
    assert.equal((await scan()).details?.description, 'Local summary');
    const missing = path.join(root, 'disconnected');
    await rename(mount, missing);
    const offline = await scan();
    assert.ok(offline.episodes[0]?.offline);
    assert.equal(offline.details?.description, 'Local summary');
    await rename(missing, mount);
    await writeFile(
      path.join(folder, 'tvshow.nfo'),
      '<tvshow><title>Show &amp; Co</title><plot>Revised</plot><genre>Anime</genre></tvshow>',
    );
    const back = await scan();
    assert.equal(back.details?.description, 'Revised');
    assert.equal(back.episodes[0]?.offline, false);
    await writeFile(path.join(folder, 'folder.jpg'), '');
    await scan(null);
  } finally {
    await rm(root, { recursive: true, force: true });
  }
});

test('legacy successful matches remain on disk past their old expiry and a mixed folder keeps distinct shows', async () => {
  const root = await mkdtemp(path.join(os.tmpdir(), 'subminer-match-'));
  const file = path.join(root, 'home.sqlite');
  const db = new Database(file);
  db.exec('CREATE TABLE metadata(key TEXT PRIMARY KEY,data TEXT,expires INTEGER);');
  db.prepare('INSERT INTO metadata VALUES(?,?,?)').run(
    JSON.stringify(['alpha', 1]),
    JSON.stringify({
      name: 'Alpha',
      description: 'Saved plot',
      format: 'TV',
      kind: 'anime',
      poster: null,
    }),
    1,
  );
  db.close();
  await writeFile(path.join(root, 'Alpha S01E01.mkv'), '');
  await writeFile(path.join(root, 'Beta S01E01.mkv'), '');
  const requests: string[] = [];
  const shows = new Map<string, Show>();
  let finish: () => void;
  const done = new Promise<void>((resolve) => {
    finish = resolve;
  });
  const library = createLibrary(file, {
    lookup: async ({ title }) => {
      requests.push(title);
      return null;
    },
    emit: (event) => {
      if (event.type === 'shows') for (const show of event.shows) shows.set(show.title, show);
      if (event.type === 'status' && !event.status.scanning && !event.status.pending) finish();
    },
  });
  try {
    library.add([root]);
    await done;
    assert.deepEqual(requests, ['Beta']);
    assert.equal(shows.get('Alpha')?.details?.description, 'Saved plot');
  } finally {
    library.close();
    await rm(root, { recursive: true, force: true });
  }
});

test('Home keeps a manual TMDB choice across restarts and restores NFO ID lookup on reset', async () => {
  const root = await mkdtemp(path.join(os.tmpdir(), 'home-match-'));
  const db = path.join(root, 'home.sqlite');
  await writeFile(path.join(root, '01.mkv'), '');
  const sidecar = path.join(root, 'tvshow.nfo');
  await writeFile(sidecar, '<tvshow><title>Show</title><anilistid>42</anilistid></tvshow>');
  let show: Show | undefined;
  const ids: (number | undefined)[] = [];
  let finish: () => void;
  async function run(action: () => void) {
    const done = new Promise<void>((resolve) => {
      finish = resolve;
    });
    action();
    await done;
    return show!;
  }
  function open() {
    return createLibrary(db, {
      lookup: async ({ anilistId }) => {
        ids.push(anilistId);
        return {
          providerId: anilistId,
          name: 'Anime',
          format: 'TV',
          kind: 'anime',
          poster: null,
          description: null,
        };
      },
      emit(event) {
        if (event.type === 'shows') show = event.shows[0];
        if (event.type === 'status' && !event.status.scanning && !event.status.pending) finish();
      },
    });
  }
  let library = open();
  try {
    const first = await run(() => library.add([root]));
    assert.deepEqual(ids, [42]);
    const assigned = await run(() =>
      library.assign(first.key, {
        name: 'Drama',
        providerId: 25,
        kind: 'live_action',
        format: 'TV',
        description: 'Plot',
        poster: null,
      }),
    );
    assert.equal(assigned.details?.name, 'Drama');
    library.close();
    await writeFile(
      sidecar,
      '<tvshow><title>Revised title</title><anilistid>43</anilistid></tvshow>',
    );
    library = open();
    const restored = await run(library.scan);
    assert.equal(restored.details?.manual, true);
    assert.equal(restored.details?.providerId, 25);
    assert.deepEqual(ids, [42]);
    const reset = await run(() => library.assign(restored.key, null));
    assert.equal(reset.details?.providerId, 43);
    assert.deepEqual(ids, [42, 43]);
  } finally {
    library.close();
    await rm(root, { force: true, recursive: true });
  }
});

test('only unpaired numbers in overlapping releases need an embedded title', () => {
  const files = ['Show - 01.mkv', 'Show - 02.mkv'];
  assert.equal(folderEpisodes(files).unpaired.size, 0);
  assert.deepEqual(
    [...folderEpisodes([...files, 'S01E01 - Pilot.mkv']).unpaired],
    ['Show - 02.mkv'],
  );
  assert.equal(embeddedLabel(files[1]!, '[Group] Show - Bonus (BD 1080p FLAC)'), 'Bonus');
  assert.equal(embeddedLabel(files[1]!, '[Group] Show - 02 (BD 1080p FLAC)'), null);
  assert.equal(embeddedLabel(files[1]!, 'Koimonogatari 04'), 'Koimonogatari 04');
});

test('a named season separates from a numbered sibling on rescan while explicit seasons stay grouped', async () => {
  const root = await mkdtemp(path.join(os.tmpdir(), 'subminer-named-season-'));
  const folder = path.join(root, 'Videos');
  const show = path.join(folder, 'Story');
  const named = path.join(show, 'Second-Season');
  const numbered = path.join(show, 'Season 2');
  const shows = new Map<string, Show>();
  let done: () => void;
  const home = createLibrary(path.join(root, 'library.sqlite'), {
    lookup: async () => null,
    emit(event) {
      if (event.type === 'shows' && event.reset) {
        shows.clear();
        for (const item of event.shows) shows.set(item.key, item);
      }
      if (event.type === 'status' && !event.status.scanning) done();
    },
  });
  async function scan() {
    const idle = new Promise<void>((resolve) => {
      done = resolve;
    });
    home.add([folder]);
    await idle;
  }
  try {
    await mkdir(named, { recursive: true });
    await writeFile(path.join(named, '01.mp4'), '');
    await scan();
    assert.equal(shows.get('story')?.episodes[0]?.season, 2);
    await mkdir(numbered);
    await writeFile(path.join(numbered, 'S02E01 - Original.mp4'), '');
    await scan();
    assert.equal(shows.get('story')?.episodes.length, 1);
    assert.equal(shows.get('story second season')?.episodes[0]?.season, null);
    await rename(path.join(named, '01.mp4'), path.join(named, 'S04E01.mp4'));
    await scan();
    assert.equal(shows.size, 1);
    assert.ok(shows.get('story')?.episodes.some((ep) => ep.season === 4));
    await writeFile(
      path.join(named, 'season.nfo'),
      '<season><seasonnumber>3</seasonnumber></season>',
    );
    await scan();
    assert.equal(shows.size, 1);
    assert.deepEqual(
      shows
        .get('story')
        ?.episodes.map((ep) => ep.season)
        .sort(),
      [2, 3],
    );
  } finally {
    home.close();
    await rm(root, { recursive: true, force: true });
  }
});
