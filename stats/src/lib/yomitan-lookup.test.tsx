import assert from 'node:assert/strict';
import test from 'node:test';
import { renderToStaticMarkup } from 'react-dom/server';
import { MediaHeader } from '../components/library/MediaHeader';
import { EpisodeList } from '../components/anime/EpisodeList';
import { SessionRow } from '../components/sessions/SessionRow';
import { EventType, type SessionEvent } from '../types/stats';
import { buildLookupRateDisplay, getYomitanLookupEvents } from './yomitan-lookup';

test('buildLookupRateDisplay formats lookups per 100 words in short and long forms', () => {
  assert.deepEqual(buildLookupRateDisplay(23, 1000), {
    shortValue: '2.3 / 100 vocab',
    longValue: '2.3 lookups per 100 vocabulary words',
  });
  assert.equal(buildLookupRateDisplay(0, 0), null);
});

test('getYomitanLookupEvents keeps only Yomitan lookup events', () => {
  const events: SessionEvent[] = [
    { eventType: EventType.LOOKUP, tsMs: 1, payload: null },
    { eventType: EventType.YOMITAN_LOOKUP, tsMs: 2, payload: null },
    { eventType: EventType.CARD_MINED, tsMs: 3, payload: null },
  ];

  assert.deepEqual(
    getYomitanLookupEvents(events).map((event) => event.tsMs),
    [2],
  );
});

test('MediaHeader shows every word but bases its rates on vocabulary words', () => {
  const markup = renderToStaticMarkup(
    <MediaHeader
      detail={{
        videoId: 7,
        canonicalTitle: 'Episode 7',
        animeId: null,
        totalSessions: 4,
        totalActiveMs: 90_000,
        totalCards: 12,
        totalTokensSeen: 230,
        totalWordsSeen: 100,
        totalLinesSeen: 120,
        totalLookupCount: 30,
        totalLookupHits: 21,
        totalYomitanLookupCount: 4,
      }}
      initialKnownWordsSummary={{
        knownWordCount: 17,
        totalUniqueWords: 34,
        totalWordsSeen: 100,
        knownWordsSeen: 62,
      }}
    />,
  );

  assert.match(markup, />230<\/div><div[^>]*>words seen/);
  assert.match(markup, /4\.0 lookups per 100 vocabulary words/);
  assert.match(markup, /known unique words \(50%\)/);
  assert.match(markup, /17 \/ 34/);
  assert.match(markup, /62%<\/div><div[^>]*>of vocabulary seen is known \(62 of 100\)/);
});

test('EpisodeList renders per-episode Yomitan lookup rate', () => {
  const markup = renderToStaticMarkup(
    <EpisodeList
      episodes={[
        {
          videoId: 9,
          episode: 9,
          season: 1,
          durationMs: 100,
          endedMediaMs: 6,
          watched: 0,
          canonicalTitle: 'Episode 9',
          totalSessions: 1,
          totalActiveMs: 90,
          totalCards: 1,
          totalTokensSeen: 900,
          totalWordsSeen: 350,
          totalYomitanLookupCount: 7,
          lastWatchedMs: 0,
        },
      ]}
    />,
  );

  assert.match(markup, /Lookup Rate/);
  assert.match(markup, /2\.0 \/ 100 vocab/);
  assert.match(markup, /6%/);
  assert.doesNotMatch(markup, /90%/);
});

test('SessionRow shows every word and the share of vocabulary known', () => {
  const markup = renderToStaticMarkup(
    <SessionRow
      session={{
        sessionId: 7,
        canonicalTitle: 'Episode 7',
        videoId: 7,
        animeId: null,
        animeTitle: null,
        startedAtMs: 0,
        endedAtMs: null,
        totalWatchedMs: 0,
        activeWatchedMs: 0,
        linesSeen: 12,
        tokensSeen: 90,
        wordsSeen: 42,
        cardsMined: 0,
        lookupCount: 0,
        lookupHits: 0,
        yomitanLookupCount: 0,
        knownWordsSeen: 21,
        knownWordRate: 50,
      }}
      isExpanded={false}
      detailsId="session-7"
      onToggle={() => {}}
      onDelete={() => {}}
    />,
  );

  assert.match(markup, />90<\/div><div[^>]*>words</);
  assert.match(markup, />50%<\/div><div[^>]*>vocab known</);
});
