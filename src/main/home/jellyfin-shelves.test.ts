import assert from 'node:assert/strict';
import test from 'node:test';
import { webTarget } from './jellyfin-login';
import { createJellyfinShelves } from './jellyfin-shelves';

const target = webTarget({
  config: {
    enabled: true,
    serverUrl: 'https://example.org/media',
    userId: 'one',
    accessToken: 'secret',
  },
  client: { clientName: 'SubMiner', clientVersion: '1', deviceId: 'desktop' },
})!;

test('Jellyfin suggestions survive a failed shelf and resolve series playback only on demand', async () => {
  let available = true;
  const paths: string[] = [];
  const request: typeof fetch = async (url, init) => {
    const { pathname } = new URL(String(url));
    paths.push(pathname);
    if (
      init?.redirect !== 'error' ||
      !new Headers(init.headers).get('Authorization')?.includes('Token="secret"')
    )
      return new Response(null, { status: 401 });
    if (pathname === '/media/Shows/show/Episodes')
      return Response.json({
        Items: [
          { Id: 'special', ParentIndexNumber: 0 },
          { Id: 'missing', LocationType: 'Virtual' },
          { Id: 'pilot', ParentIndexNumber: 1 },
        ],
      });
    if (pathname === '/media/Items' && available)
      return Response.json({
        Items: [
          { Id: 'show', Type: 'Series', Name: 'New Show' },
          { Id: 'started', Type: 'Series', Name: 'Started', UserData: { PlayedPercentage: 20 } },
          {
            Id: 'partial',
            Type: 'Movie',
            Name: 'Partial',
            UserData: { PlaybackPositionTicks: 90000000 },
          },
          { Id: '../bad', Type: 'Movie', Name: 'Invalid' },
        ],
      });
    return new Response(null, { status: 503 });
  };
  const shelves = createJellyfinShelves(target, request)!;
  const cards = await shelves.load();
  assert.deepEqual(
    cards.map((item) => item.title),
    ['New Show'],
  );
  assert.equal(paths.length, 3);
  const key = cards[0]!.key;
  assert.equal(await shelves.playable(key), 'pilot');
  assert.equal(shelves.details(key)?.id, 'show');
  available = false;
  await assert.rejects(shelves.load(), /unavailable/);
  assert.equal(shelves.details(key), undefined);
  await assert.rejects(shelves.playable(key), /unavailable/);
});

test('Jellyfin resume uses series artwork, a playable episode and a private account-scoped key', async () => {
  let images = 0;
  const request: typeof fetch = async (url) => {
    const { pathname } = new URL(String(url));
    if (pathname === '/media/Items/show/Images/Primary') {
      images++;
      if (images === 1) return new Response(null, { status: 503 });
      return new Response(Uint8Array.of(255, 216, 255), {
        headers: { 'Content-Type': 'image/jpeg' },
      });
    }
    if (new URL(String(url)).searchParams.get('Ids') === 'show') {
      return Response.json({ Items: [{ Type: 'Series', Id: 'show', ProductionYear: 2020 }] });
    }
    const item = { Type: 'Episode', SeriesName: 'Show', SeriesId: 'show', ServerId: 'server' };
    if (pathname === '/media/UserItems/Resume')
      return Response.json({
        Items: [
          {
            ...item,
            Id: 'current',
            ProductionYear: 2024,
            RunTimeTicks: 900000000,
            UserData: { LastPlayedDate: '2026-01-01T00:00:00Z', PlaybackPositionTicks: 120000000 },
          },
        ],
      });
    return Response.json({ Items: [{ ...item, Id: 'next' }] });
  };
  const shelves = createJellyfinShelves(target, request)!;
  const cards = await shelves.load();
  assert.equal(cards.length, 1);
  const { key, progress } = cards[0]!;
  assert.equal(cards[0]!.year, 2020);
  assert.equal(progress?.started, Date.UTC(2026, 0, 1));
  assert.equal(progress?.start, 12);
  assert.equal(progress?.duration, 90);
  assert.equal(JSON.stringify(cards).includes('secret'), false);
  assert.equal(await shelves.playable(key), 'current');
  assert.equal(shelves.details(key)?.id, 'show');
  assert.deepEqual(await Promise.all([shelves.poster(key), shelves.poster(key)]), [null, null]);
  assert.equal(images, 1);
  const [cover, backdrop] = await Promise.all([shelves.poster(key), shelves.poster(key)]);
  assert.ok(cover?.startsWith('data:image/jpeg;base64,'));
  assert.equal(cover, backdrop);
  assert.equal(await shelves.poster(key), cover);
  assert.equal(images, 2);
  const other = createJellyfinShelves({ ...target, userId: 'other' }, request)!;
  await other.load();
  assert.equal(other.poster(key), null);
  await assert.rejects(other.playable(key), /unavailable/);
});

test('Next Up uses the series or latest played episode date without resuming the prior episode', async () => {
  const next = ['alpha', 'beta'].map((id) => ({
    Id: id + '3',
    Type: 'Episode',
    SeriesId: id,
    SeriesName: id,
    IndexNumber: 3,
  }));
  const request: typeof fetch = async (url) => {
    const { pathname, searchParams } = new URL(String(url));
    if (pathname.endsWith('/NextUp')) return Response.json({ Items: next });
    if (searchParams.has('Ids'))
      return Response.json({
        Items: [{ Id: 'alpha', Type: 'Series', UserData: { LastPlayedDate: '2026-01-02' } }],
      });
    if (searchParams.get('Filters') === 'IsPlayed') {
      assert.equal(searchParams.get('ParentId'), 'shows');
      assert.equal(searchParams.get('SortBy'), 'DatePlayed');
      return Response.json({
        Items: [
          {
            Id: 'beta2',
            SeriesId: 'beta',
            Type: 'Episode',
            UserData: { LastPlayedDate: '2026-01-03' },
          },
          {
            Id: 'beta1',
            SeriesId: 'beta',
            Type: 'Episode',
            UserData: { LastPlayedDate: '2026-01-01' },
          },
        ],
      });
    }
    return Response.json({ Items: [] });
  };
  const shelves = createJellyfinShelves({ ...target, homeLibraryIds: ['shows'] }, request)!;
  const cards = await shelves.load();
  assert.deepEqual(
    cards.map((c) => c.progress?.started),
    [Date.UTC(2026, 0, 2), Date.UTC(2026, 0, 3)],
  );
  assert.equal(cards[1]?.progress?.start, 0);
  assert.equal(await shelves.playable(cards[1]!.key), 'beta3');
});

test('Home scopes all three Jellyfin queries to each chosen library and skips empty selections', async () => {
  const queries: string[] = [];
  const request: typeof fetch = async (url) => {
    const { pathname, searchParams } = new URL(String(url));
    const id = searchParams.get('ParentId');
    queries.push(pathname + ':' + id);
    return Response.json({
      Items:
        pathname === '/media/Items'
          ? [
              { Id: id, Name: id, Type: 'Movie' },
              { Id: 'shared', Name: 'Shared', Type: 'Movie' },
            ]
          : [],
    });
  };
  const shelves = createJellyfinShelves(
    { ...target, homeLibraryIds: ['anime', 'films'] },
    request,
  )!;
  assert.deepEqual(
    (await shelves.load()).map((card) => card.title),
    ['anime', 'films', 'Shared'],
  );
  const hidden = createJellyfinShelves({ ...target, homeLibraryIds: [] }, request)!;
  assert.deepEqual(await hidden.load(), []);
  assert.deepEqual(
    queries,
    ['UserItems/Resume', 'Shows/NextUp', 'Items'].flatMap((path) => [
      '/media/' + path + ':anime',
      '/media/' + path + ':films',
    ]),
  );
});
