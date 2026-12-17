import { detectImageContentType } from './cover-thumbnail';
import { createHash } from 'node:crypto';
import type { Hono } from 'hono';
import type { ImmersionTrackerService } from './immersion-tracker-service.js';
import { statsJson, type StatsCoverImagesRequest } from '../../types/stats-http-contract.js';
import type { StatsCoverImage } from '../../types/stats-wire.js';
import { parsePositiveId, parsePositiveIdList } from './stats-server/route-support.js';

type StatsCoverImagePayload = StatsCoverImage | null;
type StatsCoverBatchBody = Partial<Record<keyof StatsCoverImagesRequest, unknown>>;

const MAX_BACKGROUND_ANIME_COVER_FETCHES = 3;

function coverImagePayload(
  art: { coverBlob?: Uint8Array | null } | null | undefined,
): StatsCoverImagePayload {
  if (!art?.coverBlob) return null;
  const bytes = new Uint8Array(art.coverBlob);
  const contentType = detectImageContentType(bytes);
  return {
    contentType,
    dataUrl: `data:${contentType};base64,${Buffer.from(bytes).toString('base64')}`,
  };
}

function ifNoneMatchHits(header: string | undefined, etag: string): boolean {
  if (!header) return false;
  if (header.trim() === '*') return true;
  return header
    .split(',')
    .map((candidate) => candidate.trim().replace(/^W\//, ''))
    .some((candidate) => candidate === etag);
}

// Cover URLs are stable per anime/video, so relinking an AniList entry swaps the
// bytes behind an unchanged URL. Long max-age would keep serving the old art from
// the browser cache; revalidate instead and let the ETag skip the transfer.
function coverResponse(bytes: Uint8Array<ArrayBuffer>, ifNoneMatch: string | undefined): Response {
  const etag = `"${createHash('sha256').update(bytes).digest('hex')}"`;
  const headers: Record<string, string> = {
    'Content-Type': detectImageContentType(bytes),
    'Cache-Control': 'no-cache',
    'X-Content-Type-Options': 'nosniff',
    ETag: etag,
  };
  if (ifNoneMatchHits(ifNoneMatch, etag)) {
    return new Response(null, { status: 304, headers });
  }
  return new Response(bytes, { headers });
}

function createLimitedTaskRunner(maxConcurrentTasks: number) {
  const pending = new Set<string>();
  const queue: Array<() => Promise<void>> = [];
  let activeTasks = 0;

  const drain = (): void => {
    while (activeTasks < maxConcurrentTasks && queue.length > 0) {
      const task = queue.shift();
      if (!task) return;
      activeTasks += 1;
      void task()
        .catch(() => {})
        .finally(() => {
          activeTasks -= 1;
          drain();
        });
    }
  };

  return (key: string, task: () => Promise<void>): void => {
    if (pending.has(key)) return;
    pending.add(key);
    queue.push(() => task().finally(() => pending.delete(key)));
    drain();
  };
}

export function registerStatsCoverRoutes(app: Hono, tracker: ImmersionTrackerService): void {
  const enqueueAnimeCoverBackfill = createLimitedTaskRunner(MAX_BACKGROUND_ANIME_COVER_FETCHES);

  app.post('/api/stats/covers', async (c) => {
    const body = (await c.req.json().catch(() => null)) as StatsCoverBatchBody | null;
    const animeIds = body?.animeIds === undefined ? [] : parsePositiveIdList(body.animeIds, 100);
    const videoIds = body?.videoIds === undefined ? [] : parsePositiveIdList(body.videoIds, 100);
    if (!animeIds || !videoIds) return c.body(null, 400);
    animeIds.sort((a, b) => a - b);
    videoIds.sort((a, b) => a - b);
    const anime: Record<number, StatsCoverImagePayload> = {};
    const media: Record<number, StatsCoverImagePayload> = {};

    await Promise.all(
      animeIds.map(async (animeId) => {
        const art = await tracker.getAnimeCoverArt(animeId);
        if (!art?.coverBlob || art.coverUrl?.startsWith('local:')) {
          enqueueAnimeCoverBackfill('anime:' + animeId, async () => {
            await tracker.ensureAnimeCoverArt(animeId);
          });
        }
        anime[animeId] = coverImagePayload(art);
      }),
    );
    await Promise.all(
      videoIds.map(async (videoId) => {
        const art = await tracker.getCoverArt(videoId);
        if (art?.coverUrl?.startsWith('local:'))
          enqueueAnimeCoverBackfill('video:' + videoId, async () => {
            await tracker.ensureCoverArt(videoId);
          });
        media[videoId] = coverImagePayload(art);
      }),
    );

    return c.json(statsJson('coverImages', { anime, media }));
  });

  app.get('/api/stats/anime/:animeId/cover', async (c) => {
    const animeId = parsePositiveId(c.req.param('animeId'));
    if (animeId === null) return c.body(null, 400);
    let art = await tracker.getAnimeCoverArt(animeId);
    if (art?.coverBlob && art.coverUrl?.startsWith('local:')) {
      enqueueAnimeCoverBackfill('anime:' + animeId, async () => {
        await tracker.ensureAnimeCoverArt(animeId);
      });
    } else if (!art?.coverBlob) {
      await tracker.ensureAnimeCoverArt(animeId);
      art = await tracker.getAnimeCoverArt(animeId);
    }
    if (!art?.coverBlob) return c.body(null, 404);
    return coverResponse(new Uint8Array(art.coverBlob), c.req.header('if-none-match'));
  });

  app.get('/api/stats/media/:videoId/cover', async (c) => {
    const videoId = parsePositiveId(c.req.param('videoId'));
    if (videoId === null) return c.body(null, 400);
    let art = await tracker.getCoverArt(videoId);
    if (art?.coverBlob && art.coverUrl?.startsWith('local:')) {
      enqueueAnimeCoverBackfill('video:' + videoId, async () => {
        await tracker.ensureCoverArt(videoId);
      });
    } else if (!art?.coverBlob) {
      await tracker.ensureCoverArt(videoId);
      art = await tracker.getCoverArt(videoId);
    }
    if (!art?.coverBlob) return c.body(null, 404);
    return coverResponse(new Uint8Array(art.coverBlob), c.req.header('if-none-match'));
  });
}
