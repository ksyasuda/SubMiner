import assert from 'node:assert/strict';
import test from 'node:test';
import { libraryAnchor } from './library-match';
import { resolveAnilistSeasonMedia } from './season-resolver';
import {
  cleanReleaseTitle,
  libraryCategory,
  libraryDescription,
  lookupTitle,
} from '../../../shared/library-media';

test('library matching rejects unrelated hits, ambiguous aliases and close fuzzy ties', async () => {
  const tv = {
    id: 1,
    format: 'TV',
    title: { english: 'Little Witch Academia' },
    synonyms: ['魔女の学校'],
  };
  const film = { ...tv, id: 2, format: 'MOVIE' };
  assert.equal(libraryAnchor('Example Show', [tv], {}), null);
  assert.equal(libraryAnchor('魔女の学校', [tv, film], {}), null);
  assert.equal(libraryAnchor('魔女の学校', [tv, film], { format: 'movie' }), film);
  assert.equal(libraryAnchor('Little Witch Academya', [tv], {}), tv);
  assert.equal(libraryAnchor('Little Witch Academia 2', [tv], {}), null);
  assert.equal(
    libraryAnchor(
      'Little Witch Academya',
      [tv, { id: 3, title: { english: 'Little Witch Academye' } }],
      {},
    ),
    null,
  );
  assert.equal(libraryAnchor('Littl', [tv], {}), null);
  const series = { id: 3, format: 'TV', title: { english: "Frieren: Beyond Journey's End" } };
  const sequel = { id: 4, format: 'TV', title: { english: 'Frieren: Season 2' } };
  assert.equal(libraryAnchor('Frieren', [tv, series], { allowSubtitle: true }), series);
  assert.equal(libraryAnchor('Frieren', [series], {}), null);
  assert.equal(libraryAnchor('Frieren', [series], { allowSubtitle: true }), series);
  assert.equal(libraryAnchor('Frieren', [series, sequel], { allowSubtitle: true }), null);
  assert.equal(libraryAnchor('Frieren', [sequel], { allowSubtitle: true }), null);
  const nested = { ...series, title: { english: 'Frieren: Beyond: Season 2' } };
  assert.equal(libraryAnchor('Frieren', [nested], { allowSubtitle: true }), null);
  const dated = { ...series, title: { english: 'Frieren (2023): Beyond Journey’s End' } };
  assert.equal(libraryAnchor('Frieren', [dated], { allowSubtitle: true }), dated);
  const match = await resolveAnilistSeasonMedia(
    { title: '[DB] Little Witch Academia [HEVC-x265]' },
    {
      library: { format: 'series' },
      execute: async <T>(_query: string, variables: Record<string, unknown>) => {
        assert.equal(variables.search, 'Little Witch Academia');
        return { Page: { media: [film, tv] } } as T;
      },
    },
  );
  assert.equal(match?.id, 1);
  assert.equal(match?.exactTitleMatch, true);
  const remake = await resolveAnilistSeasonMedia(
    { title: 'Little Witch Academia (2017)' },
    {
      library: { format: 'series' },
      execute: async <T>(_query: string, variables: Record<string, unknown>) => {
        assert.equal(variables.search, 'Little Witch Academia');
        return {
          Page: {
            media: [
              { ...tv, seasonYear: 2013 },
              { ...tv, id: 22, seasonYear: 2017 },
            ],
          },
        } as T;
      },
    },
  );
  assert.equal(remake?.id, 22);
  for (const [title, search, year] of [
    ['Urusei Yatsura (2022)', 'Urusei Yatsura', 2022],
    ['Bubblegum Crisis Tokyo 2040', 'Bubblegum Crisis Tokyo 2040', 1998],
  ] as const) {
    const result = await resolveAnilistSeasonMedia(
      { title },
      {
        library: { format: 'series' },
        execute: async <T>(_query: string, variables: Record<string, unknown>) => {
          assert.equal(variables.search, search);
          return {
            Page: {
              media: [{ id: 44, format: 'TV', title: { english: title }, seasonYear: year }],
            },
          } as T;
        },
      },
    );
    assert.equal(result?.id, 44);
  }
});
test('release tags, numbered films, TV episode titles and credits are distinguished', () => {
  for (const separator of ['.', '_', ' ']) {
    const file =
      ['Perfect', 'Blue', '1997', '1080p', 'BluRay', 'x264-GRP'].join(separator) + '.mkv';
    assert.equal(libraryCategory(file), 'movie');
    assert.deepEqual(lookupTitle(cleanReleaseTitle(file)), { title: 'Perfect Blue', year: 1997 });
  }
  for (const file of [
    'Perfect.Blue.1997.[1080p].mkv',
    'Perfect Blue 1997 1080p[x265].mkv',
    'Perfect.Blue.1997.1080p(x265).mkv',
  ]) {
    assert.equal(libraryCategory(file), 'movie');
    assert.deepEqual(lookupTitle(cleanReleaseTitle(file)), { title: 'Perfect Blue', year: 1997 });
  }
  assert.equal(libraryCategory('Perfect Blue 1997 1080px265.mkv'), 'episode');
  for (const tag of [
    'WEB-DL',
    'BDRip',
    '4K',
    '480p',
    'HEVC',
    'x264',
    'x265',
    'AV1',
    'Blu.Ray',
    '1920x1080',
  ]) {
    const file = 'Spirited.Away.2001.' + tag + '.mkv';
    assert.equal(libraryCategory(file), 'movie', tag);
    assert.deepEqual(lookupTitle(cleanReleaseTitle(file)), { title: 'Spirited Away', year: 2001 });
  }
  assert.equal(libraryCategory('Show.S01E01.2020.1080p[x265].mkv'), 'episode');
  assert.equal(libraryCategory('Show.S01E01.2020.1080p.mkv'), 'episode');
  assert.equal(cleanReleaseTitle('Show - 1080p Bluray 10bit x265 AAC'), 'Show');
  assert.equal(libraryCategory('Show_S01E01 - Invite Me to a Movie.mkv'), 'episode');
  assert.equal(libraryCategory('Show - 05 - Movie Night.mkv'), 'episode');
  assert.equal(libraryCategory('05 - Opening Credits.mkv'), 'episode');
  assert.equal(libraryCategory('Show - Episode 05 - Opening Credits.mkv'), 'episode');
  assert.equal(libraryCategory('Show - NCOP.mkv'), 'credits');
  assert.equal(libraryCategory('Show - Movie Part 1.mkv', 0), 'movie');
  assert.equal(libraryCategory('Test [S01E01] Movie.mkv'), 'episode');
  assert.equal(libraryDescription('<p>Hello</p><p>World</p>'), 'Hello\n\nWorld');
  assert.equal(libraryCategory('Show_ED02a_(1920x1080).mkv'), 'credits');
  assert.equal(libraryCategory('Bonus.mkv', 0), 'special');
  assert.equal(libraryCategory('Show Special 01.mkv'), 'special');
  assert.equal(libraryCategory('Special A - 01.mkv'), 'episode');
  assert.equal(libraryCategory('[HS] Overlord II - 05 [1080p].mkv'), 'episode');
  assert.equal(libraryCategory('Date A Live III - 01.mkv'), 'episode');
  assert.equal(libraryCategory('Film II - Story.mkv'), 'movie');
  assert.equal(libraryCategory('Raise wa Tanin ga Ii - Story.mkv'), 'episode');
});
