import { lstat, readFile } from 'node:fs/promises';
import { DOMParser } from '@xmldom/xmldom';
type Nfo = {
  readFailed?: true;
  details: {
    name?: string;
    format?: string;
    description?: string;
    kind?: 'anime';
    anilistId?: number;
  };
  series?: string;
  season?: number;
  episode?: number;
  label?: string;
  thumb?: string;
};

export async function readNfo(file: string | undefined): Promise<Nfo> {
  if (!file) return { details: {} };
  try {
    const info = await lstat(file);
    if (!info.isFile() || info.size > 1024 * 1024) return { details: {} };
    const xml = await readFile(file, 'utf8');
    if (/<!DOCTYPE|<!ENTITY/i.test(xml)) return { details: {} };
    const root = new DOMParser({ errorHandler: () => {} }).parseFromString(
      xml,
      'application/xml',
    ).documentElement;
    const text = (name: string, limit = 512) =>
      root.getElementsByTagName(name)[0]?.textContent?.trim().slice(0, limit) || undefined;
    function number(tag: string) {
      const value = text(tag);
      return value && /^\d{1,5}$/.test(value) ? Number(value) : undefined;
    }
    const title = text('title');
    const series = text('showtitle');
    switch (root.nodeName.toLowerCase()) {
      case 'episodedetails':
        return {
          details: {},
          series,
          season: number('season'),
          episode: number('episode'),
          label: title,
        };
      case 'season':
        return { details: {}, series, season: number('seasonnumber') };
      case 'tvshow':
      case 'movie': {
        const name = title || series || text('originaltitle');
        const details: Nfo['details'] = {
          format: root.nodeName.toLowerCase() === 'movie' ? 'MOVIE' : 'TV',
        };
        if (name) details.name = name;
        const plot = text('plot', 16384) || text('outline', 16384);
        if (plot) details.description = plot;
        const id = Number(
          text('anilistid') ??
            Array.from(root.getElementsByTagName('uniqueid')).find(
              (node) => node.getAttribute('type')?.toLowerCase() === 'anilist',
            )?.textContent,
        );
        if (Number.isSafeInteger(id) && id > 0 && id <= 2147483647) details.anilistId = id;
        if (
          details.anilistId ||
          text('anidbid') ||
          Array.from(root.getElementsByTagName('genre')).some(
            (tag) => tag.textContent?.trim().toLowerCase() === 'anime',
          )
        )
          details.kind = 'anime';
        return { details, series: name, thumb: text('thumb') };
      }
    }
  } catch {
    // Leave unreadable sidecars eligible for retry even if their timestamps stay the same.
    return { details: {}, readFailed: true };
  }
  return { details: {} };
}
