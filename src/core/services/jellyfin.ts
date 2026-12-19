import { JellyfinConfig } from '../../types';

const JELLYFIN_TICKS_PER_SECOND = 10_000_000;
const JELLYFIN_LOGIN_TIMEOUT_MS = 15_000;

export interface JellyfinAuthSession {
  serverUrl: string;
  accessToken: string;
  userId: string;
  username: string;
}

export interface JellyfinLibrary {
  id: string;
  name: string;
  collectionType: string;
  type: string;
}

export interface JellyfinPlaybackSelection {
  itemId: string;
  audioStreamIndex?: number;
  subtitleStreamIndex?: number;
}

export interface JellyfinPlaybackPlan {
  mode: 'direct' | 'transcode';
  url: string;
  title: string;
  itemTitle: string;
  seriesTitle: string | null;
  /** Set for episodes; lets playback queue the series' neighboring episodes. */
  seriesId: string | null;
  seasonNumber: number | null;
  episodeNumber: number | null;
  startTimeTicks: number;
  audioStreamIndex: number | null;
  subtitleStreamIndex: number | null;
}

export interface JellyfinSubtitleTrack {
  index: number;
  language: string;
  title: string;
  codec: string;
  isDefault: boolean;
  isForced: boolean;
  isExternal: boolean;
  deliveryMethod: string;
  deliveryUrl: string | null;
}

interface JellyfinAuthResponse {
  AccessToken?: string;
  User?: { Id?: string; Name?: string };
}

interface JellyfinMediaStream {
  Index?: number;
  Type?: string;
  IsExternal?: boolean;
  IsDefault?: boolean;
  IsForced?: boolean;
  Language?: string;
  DisplayTitle?: string;
  Title?: string;
  Codec?: string;
  DeliveryMethod?: string;
  DeliveryUrl?: string;
  IsExternalUrl?: boolean;
}

interface JellyfinMediaSource {
  Id?: string;
  Container?: string;
  SupportsDirectStream?: boolean;
  SupportsTranscoding?: boolean;
  TranscodingUrl?: string;
  DefaultAudioStreamIndex?: number;
  DefaultSubtitleStreamIndex?: number;
  MediaStreams?: JellyfinMediaStream[];
  LiveStreamId?: string;
}

interface JellyfinItemUserData {
  PlaybackPositionTicks?: number;
}

interface JellyfinItem {
  Id?: string;
  Name?: string;
  Type?: string;
  SeriesName?: string;
  SeriesId?: string;
  LocationType?: string;
  ParentIndexNumber?: number;
  IndexNumber?: number;
  UserData?: JellyfinItemUserData;
  MediaSources?: JellyfinMediaSource[];
}

interface JellyfinItemsResponse {
  Items?: JellyfinItem[];
}

interface JellyfinPlaybackInfoResponse {
  MediaSources?: JellyfinMediaSource[];
}

export interface JellyfinClientInfo {
  deviceId: string;
  clientName: string;
  clientVersion: string;
}

function normalizeBaseUrl(value: string): string {
  return value.trim().replace(/\/+$/, '');
}

function ensureString(value: unknown, fallback = ''): string {
  return typeof value === 'string' ? value : fallback;
}

function asIntegerOrNull(value: unknown): number | null {
  return typeof value === 'number' && Number.isInteger(value) ? value : null;
}

function isRecord(value: unknown): value is Record<string, unknown> {
  return typeof value === 'object' && value !== null;
}

function isAbortError(error: unknown): boolean {
  return isRecord(error) && error.name === 'AbortError';
}

function getErrorMessage(error: unknown): string {
  if (error instanceof Error && error.message) {
    return error.message;
  }
  return String(error || 'unknown error');
}

// Jellyfin reads query keys case-insensitively and older servers embed the token as
// `api_key` in the URLs they hand back, so drop every spelling before setting the one
// form Jellyfin 12 still accepts with legacy authorization disabled.
function setApiKeyParam(url: URL, accessToken: string): void {
  for (const key of [...url.searchParams.keys()]) {
    if (/^api_?key$/i.test(key)) url.searchParams.delete(key);
  }
  url.searchParams.set('ApiKey', accessToken);
}

const IMAGE_SUBTITLE_CODECS = new Set([
  'pgssub',
  'pgs',
  'hdmv_pgs_subtitle',
  'dvdsub',
  'dvd_subtitle',
  'dvbsub',
  'dvb_subtitle',
  'xsub',
]);

function resolveDeliveryUrl(
  session: JellyfinAuthSession,
  stream: JellyfinMediaStream,
  itemId: string,
  mediaSourceId: string,
): string | null {
  const deliveryUrl = ensureString(stream.DeliveryUrl).trim();
  if (deliveryUrl) {
    if (stream.IsExternalUrl === true) return deliveryUrl;
    const resolved = new URL(deliveryUrl, `${session.serverUrl}/`);
    setApiKeyParam(resolved, session.accessToken);
    return resolved.toString();
  }

  const streamIndex = asIntegerOrNull(stream.Index);
  if (streamIndex === null || !itemId || !mediaSourceId) return null;
  const codec = ensureString(stream.Codec).toLowerCase();
  // Jellyfin cannot convert bitmap subtitles to text, so requesting them always fails.
  if (IMAGE_SUBTITLE_CODECS.has(codec)) return null;
  const ext =
    codec === 'subrip'
      ? 'srt'
      : codec === 'webvtt'
        ? 'vtt'
        : codec === 'vtt'
          ? 'vtt'
          : codec === 'ass'
            ? 'ass'
            : codec === 'ssa'
              ? 'ssa'
              : 'srt';
  const fallback = new URL(
    `/Videos/${encodeURIComponent(itemId)}/${encodeURIComponent(mediaSourceId)}/Subtitles/${streamIndex}/Stream.${ext}`,
    `${session.serverUrl}/`,
  );
  setApiKeyParam(fallback, session.accessToken);
  return fallback.toString();
}

export function createAuthorizationHeader(client: JellyfinClientInfo, token?: string): string {
  const parts = [
    `Client="${client.clientName}"`,
    `Device="${client.clientName}"`,
    `DeviceId="${client.deviceId}"`,
    `Version="${client.clientVersion}"`,
  ];
  if (token) parts.push(`Token="${token}"`);
  return `MediaBrowser ${parts.join(', ')}`;
}

async function jellyfinRequestJson<T>(
  path: string,
  init: RequestInit,
  session: JellyfinAuthSession,
  client: JellyfinClientInfo,
): Promise<T> {
  const headers = new Headers(init.headers ?? {});
  headers.set('Content-Type', 'application/json');
  headers.set('Authorization', createAuthorizationHeader(client, session.accessToken));

  const response = await fetch(`${session.serverUrl}${path}`, {
    ...init,
    headers,
  });

  if (response.status === 401 || response.status === 403) {
    throw new Error('Jellyfin authentication failed (invalid or expired token).');
  }
  if (!response.ok) {
    throw new Error(`Jellyfin request failed (${response.status} ${response.statusText}).`);
  }
  return response.json() as Promise<T>;
}

function createDirectPlayUrl(
  session: JellyfinAuthSession,
  itemId: string,
  mediaSource: JellyfinMediaSource,
  plan: JellyfinPlaybackPlan,
): string {
  const query = new URLSearchParams({
    static: 'true',
    ApiKey: session.accessToken,
    MediaSourceId: ensureString(mediaSource.Id),
  });
  if (mediaSource.LiveStreamId) {
    query.set('LiveStreamId', mediaSource.LiveStreamId);
  }
  if (plan.audioStreamIndex !== null) {
    query.set('AudioStreamIndex', String(plan.audioStreamIndex));
  }
  if (plan.subtitleStreamIndex !== null) {
    query.set('SubtitleStreamIndex', String(plan.subtitleStreamIndex));
  }
  return `${session.serverUrl}/Videos/${itemId}/stream?${query.toString()}`;
}

/**
 * Maps a playing stream URL of `itemId`, direct or transcoded, to its original file. Returns null
 * when the URL is not that item's stream or carries no access token.
 */
export function toJellyfinOriginalStreamUrl(playbackUrl: string, itemId: string): string | null {
  let url: URL;
  try {
    url = new URL(playbackUrl);
  } catch {
    return null;
  }
  const at = url.pathname.toLowerCase().indexOf(`/videos/${itemId.toLowerCase()}/`);
  if (!/^https?:$/.test(url.protocol) || !itemId || at < 0) return null;
  const param = (pattern: RegExp) =>
    [...url.searchParams].find(([key, value]) => pattern.test(key) && value)?.[1];
  const accessToken = param(/^api_?key$/i);
  if (!accessToken) return null;
  const query = new URLSearchParams({ static: 'true', ApiKey: accessToken });
  const mediaSourceId = param(/^mediasourceid$/i);
  if (mediaSourceId) query.set('MediaSourceId', mediaSourceId);
  return `${url.origin}${url.pathname.slice(0, at)}/Videos/${itemId}/stream?${query.toString()}`;
}

function createTranscodeUrl(
  session: JellyfinAuthSession,
  itemId: string,
  mediaSource: JellyfinMediaSource,
  plan: JellyfinPlaybackPlan,
  config: JellyfinConfig,
): string {
  if (mediaSource.TranscodingUrl) {
    const url = new URL(`${session.serverUrl}${mediaSource.TranscodingUrl}`);
    setApiKeyParam(url, session.accessToken);
    if (!url.searchParams.has('AudioStreamIndex') && plan.audioStreamIndex !== null) {
      url.searchParams.set('AudioStreamIndex', String(plan.audioStreamIndex));
    }
    if (!url.searchParams.has('SubtitleStreamIndex') && plan.subtitleStreamIndex !== null) {
      url.searchParams.set('SubtitleStreamIndex', String(plan.subtitleStreamIndex));
    }
    if (!url.searchParams.has('StartTimeTicks') && plan.startTimeTicks > 0) {
      url.searchParams.set('StartTimeTicks', String(plan.startTimeTicks));
    }
    return url.toString();
  }

  const query = new URLSearchParams({
    ApiKey: session.accessToken,
    MediaSourceId: ensureString(mediaSource.Id),
    VideoCodec: ensureString(config.transcodeVideoCodec, 'h264'),
    TranscodingContainer: 'ts',
  });
  if (plan.audioStreamIndex !== null) {
    query.set('AudioStreamIndex', String(plan.audioStreamIndex));
  }
  if (plan.subtitleStreamIndex !== null) {
    query.set('SubtitleStreamIndex', String(plan.subtitleStreamIndex));
  }
  if (plan.startTimeTicks > 0) {
    query.set('StartTimeTicks', String(plan.startTimeTicks));
  }
  return `${session.serverUrl}/Videos/${itemId}/master.m3u8?${query.toString()}`;
}

function getStreamDefaults(source: JellyfinMediaSource): {
  audioStreamIndex: number | null;
} {
  const audioDefault = asIntegerOrNull(source.DefaultAudioStreamIndex);
  if (audioDefault !== null) return { audioStreamIndex: audioDefault };

  const streams = Array.isArray(source.MediaStreams) ? source.MediaStreams : [];
  const defaultAudio = streams.find(
    (stream) => stream.Type === 'Audio' && stream.IsDefault === true,
  );
  return {
    audioStreamIndex: asIntegerOrNull(defaultAudio?.Index),
  };
}

function getItemTitle(item: JellyfinItem): string {
  return ensureString(item.Name).trim() || 'Jellyfin Item';
}

function getSeriesTitle(item: JellyfinItem): string | null {
  return ensureString(item.SeriesName).trim() || null;
}

function getDisplayTitle(item: JellyfinItem): string {
  const itemTitle = getItemTitle(item);
  if (item.Type === 'Episode') {
    const season = asIntegerOrNull(item.ParentIndexNumber) ?? 0;
    const episode = asIntegerOrNull(item.IndexNumber) ?? 0;
    const seriesTitle = getSeriesTitle(item);
    const prefix = seriesTitle ? `${seriesTitle} ` : '';
    return `${prefix}S${String(season).padStart(2, '0')}E${String(episode).padStart(2, '0')} ${itemTitle}`.trim();
  }
  return itemTitle;
}

function shouldPreferDirectPlay(source: JellyfinMediaSource, config: JellyfinConfig): boolean {
  if (source.SupportsDirectStream !== true) return false;
  if (config.directPlayPreferred === false) return false;

  const container = ensureString(source.Container).toLowerCase();
  const allowlist = Array.isArray(config.directPlayContainers)
    ? config.directPlayContainers.map((entry) => entry.toLowerCase())
    : [];
  if (!container || allowlist.length === 0) return true;
  return allowlist.includes(container);
}

export async function authenticateWithPassword(
  serverUrl: string,
  username: string,
  password: string,
  client: JellyfinClientInfo,
): Promise<JellyfinAuthSession> {
  const normalizedUrl = normalizeBaseUrl(serverUrl);
  if (!normalizedUrl) throw new Error('Missing Jellyfin server URL.');
  if (!username.trim()) throw new Error('Missing Jellyfin username.');
  if (!password) throw new Error('Missing Jellyfin password.');

  const controller = new AbortController();
  const timeout = setTimeout(() => controller.abort(), JELLYFIN_LOGIN_TIMEOUT_MS);
  let response: Response;
  try {
    response = await fetch(`${normalizedUrl}/Users/AuthenticateByName`, {
      method: 'POST',
      headers: {
        'Content-Type': 'application/json',
        Authorization: createAuthorizationHeader(client),
      },
      body: JSON.stringify({
        Username: username,
        Pw: password,
      }),
      signal: controller.signal,
    });
  } catch (error) {
    if (isAbortError(error)) {
      throw new Error('Jellyfin login timed out. Check the server URL and network connection.');
    }
    throw new Error(`Could not reach Jellyfin server (${getErrorMessage(error)}).`);
  } finally {
    clearTimeout(timeout);
  }

  if (response.status === 401 || response.status === 403) {
    throw new Error('Invalid Jellyfin username or password.');
  }
  if (!response.ok) {
    throw new Error(`Jellyfin login failed (${response.status} ${response.statusText}).`);
  }

  const payload = (await response.json()) as JellyfinAuthResponse;
  const accessToken = ensureString(payload.AccessToken);
  const userId = ensureString(payload.User?.Id);
  if (!accessToken || !userId) {
    throw new Error('Jellyfin login response missing token/user.');
  }

  return {
    serverUrl: normalizedUrl,
    accessToken,
    userId,
    username: username.trim(),
  };
}

export async function listLibraries(
  session: JellyfinAuthSession,
  client: JellyfinClientInfo,
  signal?: AbortSignal,
): Promise<JellyfinLibrary[]> {
  const payload = await jellyfinRequestJson<JellyfinItemsResponse>(
    `/Users/${session.userId}/Views`,
    { method: 'GET', signal, redirect: 'error' },
    session,
    client,
  );

  const items = Array.isArray(payload.Items) ? payload.Items : [];
  return items.map((item) => ({
    id: ensureString(item.Id),
    name: ensureString(item.Name, 'Untitled'),
    collectionType: ensureString((item as { CollectionType?: string }).CollectionType),
    type: ensureString(item.Type),
  }));
}

export async function listItems(
  session: JellyfinAuthSession,
  client: JellyfinClientInfo,
  options: {
    libraryId: string;
    searchTerm?: string;
    limit?: number;
    recursive?: boolean;
    includeItemTypes?: string;
  },
): Promise<Array<{ id: string; name: string; type: string; title: string }>> {
  if (!options.libraryId) throw new Error('Missing Jellyfin library id.');
  const normalizedSearchTerm = options.searchTerm?.trim() || '';
  const includeItemTypes =
    options.includeItemTypes?.trim() ||
    (normalizedSearchTerm
      ? 'Movie,Episode,Audio,Series,Season,Folder,CollectionFolder'
      : 'Movie,Episode,Audio');

  const query = new URLSearchParams({
    ParentId: options.libraryId,
    Recursive: options.recursive === false ? 'false' : 'true',
    IncludeItemTypes: includeItemTypes,
    Fields: 'MediaSources,UserData',
    SortBy: 'SortName',
    SortOrder: 'Ascending',
    Limit: String(options.limit ?? 100),
  });
  if (normalizedSearchTerm) {
    query.set('SearchTerm', normalizedSearchTerm);
  }

  const payload = await jellyfinRequestJson<JellyfinItemsResponse>(
    `/Users/${session.userId}/Items?${query.toString()}`,
    { method: 'GET' },
    session,
    client,
  );
  const items = Array.isArray(payload.Items) ? payload.Items : [];
  return items.map((item) => ({
    id: ensureString(item.Id),
    name: ensureString(item.Name),
    type: ensureString(item.Type),
    title: getDisplayTitle(item),
  }));
}

export async function listSubtitleTracks(
  session: JellyfinAuthSession,
  client: JellyfinClientInfo,
  itemId: string,
): Promise<JellyfinSubtitleTrack[]> {
  if (!itemId.trim()) throw new Error('Missing Jellyfin item id.');
  let source: JellyfinMediaSource | undefined;

  try {
    const playbackInfo = await jellyfinRequestJson<JellyfinPlaybackInfoResponse>(
      `/Items/${itemId}/PlaybackInfo?UserId=${encodeURIComponent(session.userId)}`,
      {
        method: 'POST',
        body: JSON.stringify({ UserId: session.userId }),
      },
      session,
      client,
    );
    source = Array.isArray(playbackInfo.MediaSources) ? playbackInfo.MediaSources[0] : undefined;
  } catch {}

  if (!source) {
    const item = await jellyfinRequestJson<JellyfinItem>(
      `/Users/${session.userId}/Items/${itemId}?Fields=MediaSources`,
      { method: 'GET' },
      session,
      client,
    );
    source = Array.isArray(item.MediaSources) ? item.MediaSources[0] : undefined;
  }

  if (!source) {
    throw new Error('No playable media source found for Jellyfin item.');
  }
  const mediaSourceId = ensureString(source.Id);

  const streams = Array.isArray(source.MediaStreams) ? source.MediaStreams : [];
  const tracks: JellyfinSubtitleTrack[] = [];
  for (const stream of streams) {
    if (stream.Type !== 'Subtitle') continue;
    const index = asIntegerOrNull(stream.Index);
    if (index === null) continue;
    tracks.push({
      index,
      language: ensureString(stream.Language),
      title: ensureString(stream.DisplayTitle || stream.Title),
      codec: ensureString(stream.Codec),
      isDefault: stream.IsDefault === true,
      isForced: stream.IsForced === true,
      isExternal: stream.IsExternal === true,
      deliveryMethod: ensureString(stream.DeliveryMethod),
      deliveryUrl: resolveDeliveryUrl(session, stream, itemId, mediaSourceId),
    });
  }
  return tracks;
}

export async function resolvePlaybackPlan(
  session: JellyfinAuthSession,
  client: JellyfinClientInfo,
  config: JellyfinConfig,
  selection: JellyfinPlaybackSelection,
): Promise<JellyfinPlaybackPlan> {
  if (!selection.itemId) {
    throw new Error('Missing Jellyfin item id.');
  }

  const item = await jellyfinRequestJson<JellyfinItem>(
    `/Users/${session.userId}/Items/${selection.itemId}?Fields=MediaSources,UserData`,
    { method: 'GET' },
    session,
    client,
  );
  const source = Array.isArray(item.MediaSources) ? item.MediaSources[0] : undefined;
  if (!source) {
    throw new Error('No playable media source found for Jellyfin item.');
  }

  const defaults = getStreamDefaults(source);
  const audioStreamIndex = selection.audioStreamIndex ?? defaults.audioStreamIndex ?? null;
  const subtitleStreamIndex = selection.subtitleStreamIndex ?? null;
  const startTimeTicks = Math.max(0, asIntegerOrNull(item.UserData?.PlaybackPositionTicks) ?? 0);
  const itemTitle = getItemTitle(item);
  const seriesTitle = item.Type === 'Episode' ? getSeriesTitle(item) : null;
  const basePlan: JellyfinPlaybackPlan = {
    mode: 'transcode',
    url: '',
    title: getDisplayTitle(item),
    itemTitle,
    seriesTitle,
    seriesId: item.Type === 'Episode' ? ensureString(item.SeriesId).trim() || null : null,
    seasonNumber: item.Type === 'Episode' ? asIntegerOrNull(item.ParentIndexNumber) : null,
    episodeNumber: item.Type === 'Episode' ? asIntegerOrNull(item.IndexNumber) : null,
    startTimeTicks,
    audioStreamIndex,
    subtitleStreamIndex,
  };

  if (shouldPreferDirectPlay(source, config)) {
    return {
      ...basePlan,
      mode: 'direct',
      url: createDirectPlayUrl(session, selection.itemId, source, basePlan),
    };
  }
  if (source.SupportsTranscoding !== true && source.SupportsDirectStream === true) {
    return {
      ...basePlan,
      mode: 'direct',
      url: createDirectPlayUrl(session, selection.itemId, source, basePlan),
    };
  }
  if (source.SupportsTranscoding !== true) {
    throw new Error('Jellyfin item cannot be streamed by direct play or transcoding.');
  }

  return {
    ...basePlan,
    mode: 'transcode',
    url: createTranscodeUrl(session, selection.itemId, source, basePlan, config),
  };
}

/**
 * Lists a series' episode ids in playback order. The order runs across season boundaries and
 * skips episodes the server only knows from metadata.
 */
export async function listSeriesEpisodeIds(
  session: JellyfinAuthSession,
  client: JellyfinClientInfo,
  seriesId: string,
): Promise<string[]> {
  const query = new URLSearchParams({
    UserId: session.userId,
    IsMissing: 'false',
    EnableImages: 'false',
    EnableUserData: 'false',
  });
  const payload = await jellyfinRequestJson<JellyfinItemsResponse>(
    `/Shows/${encodeURIComponent(seriesId)}/Episodes?${query.toString()}`,
    { method: 'GET' },
    session,
    client,
  );
  return (Array.isArray(payload.Items) ? payload.Items : [])
    .filter((item) => item.LocationType !== 'Virtual')
    .map((item) => ensureString(item.Id))
    .filter((id) => id.length > 0);
}

export function ticksToSeconds(ticks: number): number {
  return Math.max(0, Math.floor(ticks / JELLYFIN_TICKS_PER_SECOND));
}
