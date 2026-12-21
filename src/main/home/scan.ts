import { createHash } from 'node:crypto';
import { readdir, stat } from 'node:fs/promises';
import path from 'node:path';
import { normalizeTitleIdentity } from '../../core/utils/title-normalization';
import {
  libraryCategory,
  cleanReleaseTitle,
  localEpisodeLabel,
  seasonNumber,
  numberedRelease,
  lookupTitle,
} from '../../shared/library-media';
import { hasVideoExtension } from '../../shared/video-extensions';
import { embeddedTitle, folderEpisodes, folderName, isVideoExtra, parseVideos } from './parse';
import { findPoster, readNfo, type LocalDetails } from './sidecars';
import type { FileRow } from './library-store';

export function uniqueFolders(paths: Iterable<string>) {
  const roots = new Set<string>();
  for (const dir of paths) {
    const resolved = path.resolve(dir);
    if (![...roots].some((root) => path.relative(root, resolved) === '')) roots.add(resolved);
  }
  return roots;
}

export function inside(dir: string, file: string) {
  const relative = path.relative(dir, file);
  return (
    relative !== '' &&
    !path.isAbsolute(relative) &&
    relative !== '..' &&
    !relative.startsWith('..' + path.sep)
  );
}

type SeriesDirectory = {
  files: Map<string, string>;
  numbered: Set<number>;
  nfo: Awaited<ReturnType<typeof readNfo>>;
  poster?: string;
};

export type SidecarCache = Map<
  string,
  { stamp: string; entry: Awaited<ReturnType<typeof readNfo>> }
>;

export async function scanFolders(options: {
  folders: Set<string>;
  previous: Map<string, FileRow>;
  parse: typeof parseVideos;
  cancelled: () => boolean;
  observe: (dir: string, root: string) => void;
  sidecars?: SidecarCache;
  offline: (dir: string) => void;
  mounted: (dir: string, device: string, empty: boolean) => boolean;
  add: (row: FileRow, local: LocalDetails, poster?: string, seasonPoster?: string) => void;
}) {
  const visited = new Set<string>();
  // Prefer the outermost root when a collection and its subfolder were both selected.
  const folders = [...uniqueFolders(options.folders)];
  const roots = folders.filter((dir) => !folders.some((other) => inside(other, dir)));
  const dirs: { dir: string; root: string; parent?: SeriesDirectory }[] = roots.map((dir) => ({
    dir,
    root: dir,
  }));
  while (dirs.length && !options.cancelled()) {
    const { dir, root, parent } = dirs.pop()!;
    if (visited.has(dir)) continue;
    const entries = await readdir(dir, { withFileTypes: true }).catch(() => null);
    if (options.cancelled()) break;
    if (!entries) {
      options.offline(dir);
      continue;
    }
    if (!parent) {
      const device = await stat(dir).then(
        (info) => String(info.dev),
        () => null,
      );
      if (options.cancelled()) break;
      if (
        !device ||
        !options.mounted(dir, device, !entries.some((entry) => !entry.name.startsWith('.')))
      ) {
        options.offline(dir);
        continue;
      }
    }
    visited.add(dir);
    options.observe(dir, root);
    const files = new Map<string, string>();
    const videos: string[] = [];
    const children: string[] = [];
    for (const entry of entries) {
      if (entry.name.startsWith('.')) continue;
      const file = path.join(dir, entry.name);
      if (
        entry.isDirectory() &&
        !/^(extras|trailers|featurettes|deleted scenes|behind the scenes|interviews)$/i.test(
          entry.name,
        )
      )
        children.push(file);
      if (!entry.isFile()) continue;
      files.set(entry.name.toLowerCase(), file);
      if (hasVideoExtension(path.extname(file)) && !isVideoExtra(path.parse(file).name))
        videos.push(file);
    }
    const nfo = await readNfo(files.get('tvshow.nfo') ?? files.get('movie.nfo'));
    const poster = findPoster(files, ['poster', 'folder'], nfo.thumb);
    const numbered = new Set<number>();
    for (const child of children) {
      const name = path.basename(child);
      const number = seasonNumber(name);
      if (number && /\d/.test(name)) numbered.add(number);
    }
    const current = { files, nfo, poster, numbered };
    for (const child of children) {
      // These names are also common top-level collection folders.
      if (
        (videos.length || nfo.series || numbered.size) &&
        /^(scenes|samples|shorts|clips|other)$/i.test(path.basename(child))
      )
        continue;
      dirs.push({ dir: child, root, parent: current });
    }
    if (!videos.length) continue;
    const seasonInfo = await readNfo(files.get('season.nfo'));
    const folder = path.basename(dir);
    const ordinal = seasonNumber(folder);
    const { hasSeason, unpaired } = folderEpisodes(videos);
    // "Second Season" can be a release title when "Season 2" already exists.
    // Keep its numbering independent unless the files explicitly identify a season.
    const conflict = ordinal !== null && !/\d/.test(folder) && parent?.numbered.has(ordinal);
    const separate = conflict && seasonInfo.season == null && !hasSeason;
    const season = seasonInfo.season ?? (conflict ? null : ordinal);
    const grouped = !separate && (season !== null || conflict);
    const showDir = grouped ? path.dirname(dir) : dir;
    const show = grouped && parent ? parent : current;
    const declaredSeries = show.nfo.series || nfo.series || seasonInfo.series;
    const movieFolder = !declaredSeries && !grouped && /^(movies|films)$/i.test(folder);
    const episodeFolder = /^(?:tv|shows|episodes|series)$/i.test(folder);
    // In a film collection, 1917 and 2012 are separate titles. Elsewhere a
    // sequence of bare numbers can be episodes of a long-running series.
    const allowYearTitles =
      movieFolder || videos.filter((file) => /^\d{1,4}$/.test(path.parse(file).name)).length === 1;
    const collection =
      !declaredSeries &&
      !grouped &&
      !separate &&
      (videos.length > 1 || movieFolder || episodeFolder);
    const series =
      declaredSeries ||
      (separate
        ? folderName(path.dirname(dir)) + ' ' + folder.replace(/[._-]+/g, ' ')
        : grouped || parent
          ? folderName(showDir)
          : null);
    const art = show.poster ?? (separate ? parent?.poster : undefined);
    function seasonArt(number: number | null) {
      if (grouped && poster) return poster;
      if (number === null) return;
      return findPoster(show.files, [
        'season' + String(number).padStart(2, '0') + '-poster',
        'season' + number + '-poster',
        ...(number === 0 ? ['season-specials-poster'] : []),
      ]);
    }
    // A lone unpadded number in a collection can belong to the title (Apollo 13).
    // Treat it as an episode only with evidence from another release of that series.
    const numberedTitles = new Map<string, number>();
    if (collection)
      for (const file of videos) {
        const name = cleanReleaseTitle(path.parse(file).name);
        const prefix = numberedRelease(name)?.title ?? /^(.+?)\s+\d{1,3}$/i.exec(name)?.[1];
        if (prefix) numberedTitles.set(prefix, (numberedTitles.get(prefix) ?? 0) + 1);
      }
    const rows: { row: FileRow; local: LocalDetails; poster?: string; companion: boolean }[] = [];
    const context = createHash('sha256')
      .update(
        JSON.stringify([
          series,
          season,
          collection,
          allowYearTitles,
          nfo.details.format,
          [...numberedTitles.keys()].filter((title) => numberedTitles.get(title)! > 1).sort(),
          14,
        ]),
      )
      .digest('hex')
      .slice(0, 16);
    for (let offset = 0; offset < videos.length; offset += 64) {
      if (options.cancelled()) break;
      const batch = await Promise.all(
        videos.slice(offset, offset + 64).map(async (file) => {
          const stem = path.parse(file).name.toLowerCase();
          const sidecar = files.get(stem + '.nfo');
          let stamp = sidecar
            ? await stat(sidecar).then(
                (s) => context + ':' + s.size + ':' + s.mtimeMs,
                () => context,
              )
            : context;
          const probe =
            (separate || unpaired.has(file)) &&
            /\.mkv$/i.test(file) &&
            libraryCategory(path.basename(file)) === 'episode';
          if (probe) {
            const info = await stat(file).catch(() => null);
            if (info) stamp += ':' + info.size + ':' + info.mtimeMs;
          }
          const old = options.previous.get(file);
          const prior = sidecar && options.sidecars?.get(file);
          const entry = sidecar
            ? prior && prior.stamp === stamp
              ? prior.entry
              : await readNfo(sidecar)
            : null;
          // The persisted file row also caches the episode number and label.
          if (entry?.readFailed) stamp += ':unreadable';
          if (sidecar && entry && !entry.readFailed) options.sidecars?.set(file, { stamp, entry });
          else options.sidecars?.delete(file);
          return {
            file,
            stem,
            entry,
            stamp,
            probe,
            cached: old?.stamp === stamp ? old : undefined,
          };
        }),
      );
      const missing = batch.filter((item) => !item.cached).map((item) => item.file);
      const guesses = missing.length ? await options.parse(missing, series, season) : null;
      for (const { file, stem, entry, stamp, probe, cached } of batch) {
        if (options.cancelled()) break;
        const kind = libraryCategory(path.basename(file), season);
        const film = entry?.details.format === 'MOVIE' || nfo.details.format === 'MOVIE';
        const numericTitle =
          allowYearTitles &&
          !declaredSeries &&
          !grouped &&
          entry?.episode == null &&
          entry?.season == null &&
          /^(19|20)\d\d$/.test(stem) &&
          (collection || folder === stem || !parent);
        const release = collection ? numberedRelease(path.parse(file).name) : null;
        const companion =
          collection &&
          !film &&
          !numericTitle &&
          !release &&
          !entry?.series &&
          !entry?.details.name &&
          (kind === 'special' ||
            kind === 'credits' ||
            /^(?:s\d+e|e(?:p(?:isode)?)?[ ._-]*)?\d{1,4}(?:$|\s+-\s+)/i.test(stem));
        let row = cached;
        if (!row) {
          const parsed = guesses!.get(file)!;
          const movie =
            film ||
            numericTitle ||
            (kind === 'movie' &&
              !declaredSeries &&
              !entry?.label &&
              !(season && parsed.episode !== null));
          const cleaned = cleanReleaseTitle(path.parse(file).name);
          const standalone =
            collection &&
            !entry &&
            !release &&
            kind === 'episode' &&
            parsed.season === null &&
            /^.+\s+(?:00|[1-9]\d{1,2})$/.test(cleaned) &&
            numberedTitles.get(parsed.title) === 1 &&
            series !== parsed.title &&
            !episodeFolder;
          const datedEpisode =
            !declaredSeries &&
            series &&
            kind === 'episode' &&
            parsed.episode !== null &&
            lookupTitle(parsed.title).year &&
            normalizeTitleIdentity(series) === normalizeTitleIdentity(parsed.title);
          const fileTitle =
            release && parsed.season === null
              ? release.title
              : collection && kind === 'episode'
                ? parsed.title
                : null;
          const movieTitle = movie
            ? nfo.details.name ||
              (/^movie$/i.test(stem)
                ? (series ?? folderName(dir))
                : cleanReleaseTitle(path.parse(file).name.replace(/^.*[\t\x00-\x1f]/, '')).replace(
                    /\s*[-–]\s*$/,
                    '',
                  ))
            : null;
          const title =
            entry?.details.name ||
            movieTitle ||
            (standalone && cleaned) ||
            (separate && entry?.season != null
              ? entry.series || parent?.nfo.series || folderName(path.dirname(dir))
              : null) ||
            entry?.series ||
            (datedEpisode && parsed.title) ||
            (fileTitle &&
            series &&
            normalizeTitleIdentity(lookupTitle(series).title) === normalizeTitleIdentity(fileTitle)
              ? series
              : fileTitle) ||
            series ||
            cleanReleaseTitle(parsed.title);
          const key = normalizeTitleIdentity(title) || title;
          row = {
            path: file,
            stamp,
            key,
            title,
            season: entry?.season ?? parsed.season,
            episode:
              entry?.episode ??
              (standalone || movie || libraryCategory(path.basename(file), season) === 'credits'
                ? null
                : parsed.episode),
            label: entry?.label ?? parsed.label ?? null,
          };
          if (probe && row.episode && !localEpisodeLabel(row))
            row.label = await embeddedTitle(file);
        }
        const local = { ...show.nfo.details, ...entry?.details };
        if (numericTitle) local.format ??= 'MOVIE';
        rows.push({
          row,
          local,
          poster: findPoster(files, [stem + '-poster'], entry?.thumb),
          companion,
        });
      }
    }
    if (options.cancelled()) break;
    // Decide ownership across the whole directory, including other parse batches.
    const titles = new Map(
      rows.filter((item) => !item.companion).map(({ row }) => [row.key, row.title]),
    );
    const [only] = titles.values();
    const mixed = titles.size > 1;
    for (const item of rows) {
      if (options.cancelled()) break;
      if (mixed && item.companion && libraryCategory(path.basename(item.row.path)) === 'credits')
        continue;
      const title = item.companion ? (!mixed && only) || series : null;
      const row =
        title && title !== item.row.title
          ? { ...item.row, title, key: normalizeTitleIdentity(title) || title }
          : item.row;
      options.add(
        row,
        item.local,
        (row.episode === null ? item.poster : undefined) ?? (mixed ? undefined : art),
        mixed ? undefined : seasonArt(row.season),
      );
    }
  }
  return visited;
}
