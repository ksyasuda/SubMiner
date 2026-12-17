import { normalizeCoverBlobBytes } from './storage';
import { createHash } from 'node:crypto';
import type { Details } from '../../../home/types';
import { normalizeTitleIdentity } from '../../utils/title-normalization';
import { cleanupUnusedCoverArtBlobHash } from './query-shared';
import { recomputeLifetimeAnimeCompleted } from './lifetime';
import { catalogChanged, libraryFileMatch, libraryPathMatch } from './library-schema';
import type { DatabaseSync } from './sqlite';
import type { MediaArtRow } from './types';
import { clearAnimeCoverArt, upsertCoverArt } from './query-maintenance';

export type LocalDetails = Partial<Details> & {
  anilistId?: number;
  seasonPosters?: Record<number, string>;
};
export type Info = { local: LocalDetails; remote: Details | null; retryAt: number | null };

export function displayDetails(title: string, { remote, local }: Info): Details {
  if (remote?.manual) return { ...remote, poster: remote.poster || local.poster || null };
  return {
    providerId: remote?.providerId ?? local.anilistId,
    year: remote?.year,
    episodesTotal: remote?.episodesTotal,
    name: local.name || remote?.name || title,
    description: local.description || remote?.description || null,
    poster: local.poster || remote?.poster || null,
    format: local.format || remote?.format || null,
    kind: remote?.kind || local.kind || null,
  };
}

function putPosterHash(db: DatabaseSync, url: string, hash: string) {
  return db
    .prepare(
      `INSERT INTO library_posters VALUES(?,?)
    ON CONFLICT(url) DO UPDATE SET hash=excluded.hash WHERE hash IS NOT excluded.hash`,
    )
    .run(url, hash).changes;
}

export function storePoster(db: DatabaseSync, url: string, image: Buffer) {
  const hash = createHash('sha256').update(image).digest('hex');
  db.prepare('INSERT OR IGNORE INTO imm_cover_art_blobs(blob_hash,cover_blob) VALUES(?,?)').run(
    hash,
    image,
  );
  putPosterHash(db, url, hash);
}

export function readPoster(db: DatabaseSync, url: string) {
  const row = db
    .prepare(
      'SELECT cover_blob AS image FROM library_posters JOIN imm_cover_art_blobs ON blob_hash=hash WHERE url=?',
    )
    .get(url) as { image: Buffer | ArrayBuffer } | undefined;
  return normalizeCoverBlobBytes(row?.image);
}

export function findLibraryFile(db: DatabaseSync, path: string) {
  return db
    .prepare(`SELECT key,title,season,episode FROM home_files f WHERE ${libraryPathMatch('?')}`)
    .get(path) as
    | { key: string; title: string; season: number | null; episode: number | null }
    | undefined;
}
export function existingLibraryAnime(db: DatabaseSync, key: string, season: number | null) {
  const candidates = db
    .prepare(
      `SELECT b.anime_id FROM library_bindings b JOIN imm_anime a ON a.anime_id=b.anime_id
    WHERE b.key=? AND b.season=? AND a.media_kind!='youtube' LIMIT 2`,
    )
    .all(key, season && season > 1 ? season : 1) as { anime_id: number }[];
  return candidates.length === 1 ? candidates[0]!.anime_id : null;
}

type Binding = { anime_id: number; key: string; season: number; manual: number };
type Watched = {
  id: number;
  title: string;
  name: string;
  anilist: number | null;
  tmdb: number | null;
  format: string | null;
  total: number | null;
  description: string | null;
  poster: string | null;
  hash: string | null;
  season: number | null;
  parsed: string | null;
  key: string | null;
};

function watched(db: DatabaseSync, animeId: number) {
  return db
    .prepare(
      `SELECT a.anime_id id,a.canonical_title title,COALESCE(a.title_english,a.title_romaji,a.title_native,a.canonical_title) name,
    a.anilist_id anilist,a.tmdb_id tmdb,upper(a.tmdb_type) format,a.episodes_total total,a.description,
    m.cover_url poster,m.cover_blob_hash hash,CASE WHEN f.path IS NULL THEN v.parsed_season ELSE f.season END season,v.parsed_title parsed,f.key
    FROM imm_anime a JOIN imm_videos v ON v.anime_id=a.anime_id
    LEFT JOIN library_bindings b ON b.anime_id=a.anime_id
    LEFT JOIN home_files f ON ${libraryFileMatch} AND v.anime_assignment_locked=0
    LEFT JOIN imm_media_art m ON m.video_id=(
      SELECT art.video_id FROM imm_media_art art JOIN imm_videos av USING(video_id)
      JOIN imm_anime owner ON owner.anime_id=av.anime_id
      WHERE av.anime_id=a.anime_id AND art.cover_url IS NOT NULL
        AND (owner.anilist_id IS NULL OR art.anilist_id IS NULL OR art.anilist_id=owner.anilist_id)
      ORDER BY art.cover_blob_hash IS NOT NULL DESC, art.anilist_id IS owner.anilist_id DESC, art.video_id LIMIT 1)
    WHERE a.anime_id=? AND a.media_kind!='youtube'
    ORDER BY v.anime_assignment_locked, (f.key=b.key AND MAX(1,COALESCE(f.season,1))=b.season) IS TRUE DESC,
      f.key IS NOT NULL DESC,v.video_id LIMIT 1`,
    )
    .get(animeId) as Watched | undefined;
}

function getBinding(db: DatabaseSync, id: number) {
  return db.prepare('SELECT * FROM library_bindings WHERE anime_id=?').get(id) as
    | Binding
    | undefined;
}

function bind(db: DatabaseSync, row: Watched, manual = false, reindex = false) {
  const old = getBinding(db, row.id);
  // A merge or episode move must not let a source file reassign the survivor.
  // Only indexed files can vote on the new identity. Synced paths may be remote.
  const season = row.season && row.season > 1 ? row.season : 1;
  if (old) {
    const moved = reindex && row.key && (row.key !== old.key || season !== old.season);
    if (
      !moved ||
      db
        .prepare(
          `SELECT 1 FROM imm_videos v JOIN home_files f ON ${libraryFileMatch}
      WHERE v.anime_id=? AND v.anime_assignment_locked=0 AND f.key IS NOT NULL AND
        (f.key IS NOT ? OR MAX(1,COALESCE(f.season,1))<>?) LIMIT 1`,
        )
        .get(row.id, row.key, season)
    ) {
      if (manual && !old.manual)
        db.prepare('UPDATE library_bindings SET manual=1 WHERE anime_id=?').run(row.id);
      return {
        ...old,
        manual: manual ? 1 : old.manual,
        seasonChanged: false,
        changed: manual && !old.manual,
      };
    }
  }
  let key =
    row.key ||
    old?.key ||
    normalizeTitleIdentity(row.parsed || row.title.replace(/ Season \d+$/i, ''));
  // Normalized titles can collide across remakes, specials and synced entries.
  // Never merge two Stats identities just because their titles look alike.
  if (
    !key ||
    db
      .prepare(
        'SELECT 1 FROM library_bindings JOIN imm_anime USING(anime_id) WHERE key=? AND season=? AND anime_id<>?',
      )
      .get(key, season, row.id)
  ) {
    key = 'stats:' + row.id;
  }
  const seasonChanged = !!old && old.season !== season;
  if (old && !seasonChanged && old.key !== key) {
    const prior =
      old.season > 1 ? getSeason(db, old.key, old.season) : getInfo(db, old.key)?.remote;
    if (prior && !row.description) row.description = prior.description;
    if (row.description)
      db.prepare('UPDATE imm_anime SET description=COALESCE(description,?) WHERE anime_id=?').run(
        row.description,
        row.id,
      );
  }
  const binding = { anime_id: row.id, key, season, manual: Number(manual || !!old?.manual) };
  db.prepare('INSERT OR REPLACE INTO library_bindings VALUES(?,?,?,?)').run(
    row.id,
    key,
    season,
    binding.manual,
  );
  return { ...binding, seasonChanged, changed: true };
}

// Capture a newly created target's own key before it gains the source's videos.
export function preserveLibraryBinding(db: DatabaseSync, animeId: number) {
  if (getBinding(db, animeId)) return;
  const row = watched(db, animeId);
  if (row) bind(db, row);
}

function getInfo(db: DatabaseSync, key: string) {
  const row = db.prepare('SELECT data,local,retryAt FROM library_titles WHERE key=?').get(key) as
    | { data: string; local: string; retryAt: number | null }
    | undefined;
  if (!row) return null;
  return {
    remote: JSON.parse(row.data || 'null') as Details | null,
    local: JSON.parse(row.local || '{}') as LocalDetails,
    retryAt: row.retryAt,
  };
}
export function getSeason(db: DatabaseSync, key: string, season: number): Details | null {
  const row = db
    .prepare('SELECT data FROM library_seasons WHERE key=? AND season=?')
    .get(key, season) as { data: string } | undefined;
  return row ? JSON.parse(row.data) : null;
}

export function setSeason(db: DatabaseSync, key: string, season: number, details: Details | null) {
  if (!details)
    return db.prepare('DELETE FROM library_seasons WHERE key=? AND season=?').run(key, season)
      .changes;
  return db
    .prepare(
      `INSERT INTO library_seasons VALUES(?,?,?)
    ON CONFLICT(key,season) DO UPDATE SET data=excluded.data WHERE data IS NOT excluded.data`,
    )
    .run(key, season, JSON.stringify(details)).changes;
}

// Keep Stats' identity columns for grouping and sync. Descriptions and cover
// bytes are read from the catalog, with one hash shared by every episode.
function apply(db: DatabaseSync, b: Binding, info: Info, reset = false, interactive = false) {
  const row = watched(db, b.anime_id);
  if (!row) return;
  const scoped = b.season > 1 ? getSeason(db, b.key, b.season) : null;
  const details = scoped ?? displayDetails(row.title, info);
  const localPoster = info.local.seasonPosters?.[b.season];
  const inherited = b.season > 1 && !scoped;
  if (inherited) details.poster = localPoster ?? null;
  else if (localPoster && !details.manual) details.poster = localPoster;
  const id = inherited ? null : details.providerId;
  const anime = id && details.kind === 'anime' ? id : null;
  const tmdb = id && details.kind === 'live_action' ? id : null;
  if (inherited && (row.anilist || row.tmdb) && !reset) return;
  if (
    !reset &&
    !details.manual &&
    (row.anilist || row.tmdb) &&
    (anime !== row.anilist || tmdb !== row.tmdb)
  )
    return;
  if (
    anime &&
    db.prepare('SELECT 1 FROM imm_anime WHERE anilist_id=? AND anime_id<>?').get(anime, row.id)
  ) {
    if (interactive)
      throw new Error(
        'This AniList ID belongs to another Stats entry. Merge or correct it in Stats first.',
      );
    return;
  }
  const changed =
    row.anilist !== anime || row.tmdb !== tmdb || row.format !== (tmdb ? details.format : null);
  const total = (inherited ? null : details.episodesTotal) ?? (changed ? null : row.total);
  const name = inherited ? row.title : details.name;
  db.prepare(
    `UPDATE imm_anime SET anilist_id=?,tmdb_id=?,tmdb_type=?,media_kind=?,title_english=?,
    description=CASE WHEN ? THEN NULL ELSE description END,title_native=CASE WHEN ? THEN NULL ELSE title_native END,
    title_romaji=CASE WHEN ? THEN NULL ELSE title_romaji END,
    episodes_total=? WHERE anime_id=?`,
  ).run(
    anime,
    tmdb,
    tmdb ? details.format?.toLowerCase() : null,
    tmdb ? 'live_action' : 'anime',
    name,
    Number(changed || reset || (!inherited && !!details.description)),
    Number(changed),
    Number(changed),
    total,
    row.id,
  );
  if (total !== row.total) recomputeLifetimeAnimeCompleted(db);
  db.prepare('UPDATE library_bindings SET manual=? WHERE anime_id=?').run(
    Number(!inherited && !!details.manual),
    row.id,
  );
  // A series can contain episode-specific matches, even without an entry-level
  // provider ID. Only a deliberate relink may replace those assignments.
  const replace = reset || (!inherited && !!details.manual);
  if (replace && (changed || row.poster !== details.poster)) clearAnimeCoverArt(db, row.id);
  // If a sidecar was removed, allow the provider fallback to replace its cached bytes.
  if (row.poster?.startsWith('local:') && !details.poster?.startsWith('local:')) {
    db.prepare(
      `DELETE FROM imm_media_art WHERE cover_url LIKE 'local:%'
      AND video_id IN (SELECT video_id FROM imm_videos WHERE anime_id=?)`,
    ).run(row.id);
    if (row.hash) cleanupUnusedCoverArtBlobHash(db, row.hash);
  }
  const image = details.poster ? readPoster(db, details.poster) : null;
  if (image || anime || (tmdb && details.poster)) {
    const videos = db
      .prepare(
        `SELECT v.video_id id, m.title_romaji romaji, m.title_english english, m.episodes_total total
      FROM imm_videos v LEFT JOIN imm_media_art m ON m.video_id=v.video_id
      WHERE v.anime_id=? AND (? OR m.anilist_id IS NULL OR m.anilist_id IS ?)
        AND (? OR m.cover_blob_hash IS NULL)
        AND (m.video_id IS NULL OR m.anilist_id IS NOT ? OR m.cover_url IS NOT ?
        OR (? AND m.cover_blob_hash IS NULL))`,
      )
      .all(
        row.id,
        Number(replace),
        anime,
        Number(!!image),
        anime,
        details.poster,
        Number(!!image),
      ) as {
      id: number;
      romaji: string | null;
      english: string | null;
      total: number | null;
    }[];
    for (const video of videos)
      upsertCoverArt(db, video.id, {
        anilistId: anime,
        coverUrl: details.poster,
        coverBlob: image,
        titleEnglish: video.english ?? name,
        titleRomaji: video.romaji,
        episodesTotal: total ?? video.total,
      });
  }
}

export function publishHome(
  db: DatabaseSync,
  key: string,
  info: Info,
  resetSeason?: number,
  selectedSeason?: number,
) {
  const bindings = db.prepare('SELECT * FROM library_bindings WHERE key=?').all(key) as Binding[];
  for (const b of bindings)
    apply(db, b, info, resetSeason === b.season, selectedSeason === b.season);
  catalogChanged(db);
}

// Called inside the Stats reassignment transaction, or after a completed
// automatic lookup. A late automatic result cannot displace a manual choice.
export function publishStats(
  db: DatabaseSync,
  id: number,
  manual = false,
  format?: string | null,
  providerPoster?: string | null,
) {
  const row = watched(db, id);
  if (!row || !(row.anilist || row.tmdb || row.description || row.poster)) return;
  const b = bind(db, row, manual);
  const info = getInfo(db, b.key);
  const old = b.season === 1 ? info?.remote : getSeason(db, b.key, b.season);
  if (!manual && old?.manual && info) {
    apply(db, b, info);
    if (b.changed) catalogChanged(db);
    return;
  }
  let changes = Number(b.changed);
  const kind = row.tmdb ? 'live_action' : row.anilist ? 'anime' : null;
  // Legacy AniList matches predate the provider discriminator. Upgrade them
  // without dropping details, but never transfer them to a same-numbered TMDB ID.
  const sameMatch =
    old &&
    (old.kind === kind || (old.kind == null && kind === 'anime')) &&
    old.providerId === (row.anilist ?? row.tmdb ?? undefined);
  const fallback = sameMatch ? old : null;
  // A synced episode can supply a remote fallback while local artwork stays visible.
  if (row.poster?.startsWith('local:') && !providerPoster) {
    const remote = db
      .prepare(
        `SELECT m.cover_url url, m.cover_blob_hash hash FROM imm_media_art m
      JOIN imm_videos v USING(video_id) WHERE v.anime_id=? AND m.anilist_id IS ?
      AND m.cover_url LIKE 'https://%' ORDER BY m.cover_blob_hash IS NOT NULL DESC, m.video_id LIMIT 1`,
      )
      .get(row.id, row.anilist) as { url: string; hash: string | null } | undefined;
    if (remote) {
      providerPoster = remote.url;
      if (remote.hash) changes += putPosterHash(db, remote.url, remote.hash);
    }
  }
  const details: Details = {
    name: row.name,
    providerId: row.anilist ?? row.tmdb ?? undefined,
    kind,
    year: fallback?.year,
    format: row.format ?? format ?? fallback?.format ?? null,
    episodesTotal: row.total,
    description: row.description ?? fallback?.description ?? null,
    poster: row.poster?.startsWith('local:')
      ? (providerPoster ?? fallback?.poster ?? null)
      : (row.poster ?? fallback?.poster ?? null),
    manual: manual || !!b.manual,
  };
  if (row.poster && row.hash) changes += putPosterHash(db, row.poster, row.hash);
  if (b.season === 1) {
    changes += db
      .prepare(
        `INSERT INTO library_titles(key,data,local) VALUES(?,?,'{}')
       ON CONFLICT(key) DO UPDATE SET data=excluded.data,retryAt=NULL
       WHERE data IS NOT excluded.data OR retryAt IS NOT NULL`,
      )
      .run(b.key, JSON.stringify(details)).changes;
  } else {
    changes += db
      .prepare("INSERT OR IGNORE INTO library_titles(key,data,local) VALUES(?,'null','{}')")
      .run(b.key).changes;
    changes += setSeason(db, b.key, b.season, details);
  }
  if (old?.poster && old.poster !== details.poster) {
    const previous = db.prepare('SELECT hash FROM library_posters WHERE url=?').get(old.poster) as
      | { hash: string }
      | undefined;
    if (previous) {
      db.prepare(
        `DELETE FROM library_posters WHERE url=? AND NOT EXISTS(
        SELECT 1 FROM library_titles WHERE json_extract(data,'$.poster')=? OR json_extract(local,'$.poster')=?
        UNION ALL SELECT 1 FROM library_seasons WHERE json_extract(data,'$.poster')=?
        UNION ALL SELECT 1 FROM library_titles,json_each(local,'$.seasonPosters') WHERE value=?)`,
      ).run(old.poster, old.poster, old.poster, old.poster, old.poster);
      cleanupUnusedCoverArtBlobHash(db, previous.hash);
    }
  }
  if (row.description !== null)
    db.prepare('UPDATE imm_anime SET description=NULL WHERE anime_id=?').run(id);
  if (changes) catalogChanged(db);
}

export function bindWatched(db: DatabaseSync, id: number) {
  const row = watched(db, id);
  if (!row) return;
  const b = bind(db, row, false, true);
  const info = getInfo(db, b.key);
  const saved = b.season > 1 ? getSeason(db, b.key, b.season) : info?.remote;
  if (
    b.season === 1 &&
    info?.local.anilistId &&
    !saved?.manual &&
    !b.manual &&
    !row.tmdb &&
    row.anilist !== info.local.anilistId
  ) {
    apply(db, b, info, true);
    return;
  }
  if (b.seasonChanged) {
    // A corrected season uses its own match, never the previous season's ID.
    apply(db, b, info ?? { local: {}, remote: null, retryAt: null }, true);
    catalogChanged(db);
    return;
  }
  if (
    b.season > 1 &&
    !saved &&
    !row.anilist &&
    !row.tmdb &&
    row.poster &&
    info &&
    row.poster === displayDetails(row.title, info).poster
  ) {
    // Older Home builds cached the series fallback as unresolved episode art.
    db.prepare(
      `DELETE FROM imm_media_art WHERE anilist_id IS NULL AND cover_url=?
      AND video_id IN (SELECT video_id FROM imm_videos WHERE anime_id=?)`,
    ).run(row.poster, id);
    if (row.hash) cleanupUnusedCoverArtBlobHash(db, row.hash);
    return;
  }
  if (
    !saved?.manual &&
    ((!saved && (row.description || (row.poster && !row.poster.startsWith('local:')))) ||
      ((row.anilist || row.tmdb) &&
        (b.manual ||
          saved?.kind !== (row.tmdb ? 'live_action' : 'anime') ||
          saved?.providerId !== (row.anilist ?? row.tmdb))))
  ) {
    publishStats(db, id, !!b.manual);
  } else if (
    info &&
    (saved ||
      info.remote ||
      info.local.poster ||
      info.local.seasonPosters?.[b.season] ||
      info.local.anilistId ||
      info.local.description)
  ) {
    apply(db, b, info);
  }
}

export function reconcileLibrary(db: DatabaseSync) {
  if (!db.prepare("SELECT 1 FROM sqlite_master WHERE name='imm_anime'").get()) return;
  db.exec('DELETE FROM library_bindings WHERE anime_id NOT IN (SELECT anime_id FROM imm_anime)');
  const ids = db
    .prepare(
      `SELECT DISTINCT v.anime_id id FROM imm_videos v JOIN imm_anime a ON a.anime_id=v.anime_id
    LEFT JOIN library_bindings b ON b.anime_id=v.anime_id
    LEFT JOIN home_files f ON ${libraryFileMatch} WHERE a.media_kind!='youtube' AND (b.anime_id IS NULL OR
      (v.anime_assignment_locked=0 AND f.key IS NOT NULL AND (f.key<>b.key OR MAX(1,COALESCE(f.season,1))<>b.season) AND NOT EXISTS (
        SELECT 1 FROM library_bindings other WHERE other.key=f.key AND other.season=MAX(1,COALESCE(f.season,1)) AND other.anime_id<>v.anime_id)))
    ORDER BY v.anime_id`,
    )
    .all() as { id: number }[];
  for (const { id } of ids) bindWatched(db, id);
}

// Sidecar artwork is available before a provider has identified the show.
export function hasResolvedCover(db: DatabaseSync, art: MediaArtRow | null) {
  return (
    !!art?.coverBlob && (!art.coverUrl?.startsWith('local:') || hasSharedMatch(db, art.videoId))
  );
}

export function hasSharedMatch(db: DatabaseSync, videoId: number) {
  const b = db
    .prepare(
      'SELECT b.* FROM library_bindings b JOIN imm_videos v ON v.anime_id=b.anime_id WHERE video_id=?',
    )
    .get(videoId) as Binding | undefined;
  if (!b) return false;
  const info = getInfo(db, b.key);
  const match = b.season > 1 ? getSeason(db, b.key, b.season) : info?.remote;
  // Older records may have a provider ID but no artwork or episode count.
  return (
    !!match?.providerId &&
    match.episodesTotal !== undefined &&
    !!(match.poster || match.manual || info?.local.poster || info?.local.seasonPosters?.[b.season])
  );
}
