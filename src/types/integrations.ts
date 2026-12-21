import type { YoutubeTrackKind } from '../core/services/youtube/kinds';

export type JimakuLanguagePreference = 'ja' | 'en' | 'none';
export type { YoutubeTrackKind };

export interface YoutubeTrackOption {
  id: string;
  language: string;
  sourceLanguage: string;
  kind: YoutubeTrackKind;
  label: string;
  title?: string;
  downloadUrl?: string;
  fileExtension?: string;
}

export interface YoutubePickerOpenPayload {
  sessionId: string;
  url: string;
  tracks: YoutubeTrackOption[];
  defaultPrimaryTrackId: string | null;
  defaultSecondaryTrackId: string | null;
  hasTracks: boolean;
}

export type YoutubePickerResolveRequest =
  | {
      sessionId: string;
      action: 'continue-without-subtitles';
      primaryTrackId: null;
      secondaryTrackId: null;
    }
  | {
      sessionId: string;
      action: 'use-selected';
      primaryTrackId: string | null;
      secondaryTrackId: string | null;
    };

export interface YoutubePickerResolveResult {
  ok: boolean;
  message: string;
}

export interface JimakuConfig {
  apiKey?: string;
  apiKeyCommand?: string;
  apiBaseUrl?: string;
  languagePreference?: JimakuLanguagePreference;
  maxEntryResults?: number;
  autoOpenWhenPrimarySubtitleMissing?: boolean;
}

export type AnilistCharacterDictionaryProfileScope = 'all' | 'active';
export type AnilistCharacterDictionaryCollapsibleSectionKey =
  | 'description'
  | 'characterInformation'
  | 'voicedBy';

export interface AnilistCharacterDictionaryCollapsibleSectionsConfig {
  description?: boolean;
  characterInformation?: boolean;
  voicedBy?: boolean;
}

export interface AnilistCharacterDictionaryConfig {
  maxLoaded?: number;
  maxCached?: number;
  profileScope?: AnilistCharacterDictionaryProfileScope;
  collapsibleSections?: AnilistCharacterDictionaryCollapsibleSectionsConfig;
}

export interface AnilistConfig {
  enabled?: boolean;
  accessToken?: string;
  characterDictionary?: AnilistCharacterDictionaryConfig;
}

export interface YomitanConfig {
  externalProfilePath?: string;
}

export const JELLYFIN_CASTING_MODES = ['off', 'discovery', 'auto'] as const;
export type JellyfinCastingMode = (typeof JELLYFIN_CASTING_MODES)[number];

export interface JellyfinConfig {
  enabled?: boolean;
  serverUrl?: string;
  recentServers?: string[];
  username?: string;
  defaultLibraryId?: string;
  castingMode?: JellyfinCastingMode;
  // Older files use these flags when castingMode is absent.
  remoteControlEnabled?: boolean;
  remoteControlAutoConnect?: boolean;
  autoCastToThisComputer?: boolean;
  homeLibraryIds?: string[];
  autoAnnounce?: boolean;
  pullPictures?: boolean;
  iconCacheDir?: string;
  directPlayPreferred?: boolean;
  directPlayContainers?: string[];
  transcodeVideoCodec?: string;
  episodePlaylist?: {
    enabled?: boolean;
    maxEpisodes?: number;
  };
}

export type DiscordPresenceStylePreset = 'default' | 'meme' | 'japanese' | 'minimal';

export interface DiscordPresenceConfig {
  enabled?: boolean;
  presenceStyle?: DiscordPresenceStylePreset;
  updateIntervalMs?: number;
  debounceMs?: number;
}

export interface AiFeatureConfig {
  enabled?: boolean;
  model?: string;
  systemPrompt?: string;
}

export interface AiConfig {
  enabled?: boolean;
  apiKey?: string;
  apiKeyCommand?: string;
  baseUrl?: string;
  model?: string;
  systemPrompt?: string;
  requestTimeoutMs?: number;
}

export type YoutubeMediaCacheMode = 'direct' | 'background';

/** Where primary YouTube subtitles come from: YouTube's captions, or Whisper on the audio. */
export type YoutubeSubtitleSource = 'youtube' | 'whisper';

export interface YoutubeMediaCacheConfig {
  mode?: YoutubeMediaCacheMode;
  maxHeight?: number;
}

export interface YoutubeConfig {
  primarySubLanguages?: string[];
  subtitleSource?: YoutubeSubtitleSource;
  mediaCache?: YoutubeMediaCacheConfig;
}

export interface StatsConfig {
  toggleKey?: string;
  markWatchedKey?: string;
  serverPort?: number;
  autoStartServer?: boolean;
  autoOpenBrowser?: boolean;
}

export type ImmersionTrackingRetentionMode = 'preset' | 'advanced';
export type ImmersionTrackingRetentionPreset = 'minimal' | 'balanced' | 'deep-history';

export interface ImmersionTrackingConfig {
  enabled?: boolean;
  dbPath?: string;
  batchSize?: number;
  flushIntervalMs?: number;
  queueCap?: number;
  payloadCapBytes?: number;
  maintenanceIntervalMs?: number;
  retentionMode?: ImmersionTrackingRetentionMode;
  retentionPreset?: ImmersionTrackingRetentionPreset;
  retention?: {
    eventsDays?: number;
    telemetryDays?: number;
    sessionsDays?: number;
    dailyRollupsDays?: number;
    monthlyRollupsDays?: number;
    vacuumIntervalDays?: number;
  };
  lifetimeSummaries?: {
    global?: boolean;
    anime?: boolean;
    media?: boolean;
  };
}

export type JimakuConfidence = 'high' | 'medium' | 'low';

export interface JimakuMediaInfo {
  title: string;
  season: number | null;
  episode: number | null;
  confidence: JimakuConfidence;
  filename: string;
  rawTitle: string;
}

export type JimakuSearchCategory = 'anime' | 'liveAction';

export interface JimakuSearchQuery {
  query: string;
  // Which Jimaku catalogue to search; defaults to anime when omitted.
  category?: JimakuSearchCategory;
}

export interface JimakuEntryFlags {
  anime?: boolean;
  movie?: boolean;
  adult?: boolean;
  external?: boolean;
  unverified?: boolean;
}

export interface JimakuEntry {
  id: number;
  name: string;
  english_name?: string | null;
  japanese_name?: string | null;
  flags?: JimakuEntryFlags;
  last_modified?: string;
}

export interface JimakuFilesQuery {
  entryId: number;
  episode?: number | null;
}

export interface JimakuFileEntry {
  name: string;
  url: string;
  size: number;
  last_modified: string;
}

export interface JimakuDownloadQuery {
  entryId: number;
  url: string;
  name: string;
}

export interface JimakuApiError {
  error: string;
  code?: number;
  retryAfter?: number;
}

export type JimakuApiResponse<T> = { ok: true; data: T } | { ok: false; error: JimakuApiError };

export type JimakuDownloadResult =
  | { ok: true; path: string }
  | { ok: false; error: JimakuApiError };

export interface TsukihimeSearchQuery {
  query: string;
}

export interface TsukihimeEntry {
  id: number;
  title: string;
  timestamp: number | null;
  totalSize: number | null;
  numFiles: number | null;
  sublangs: string[];
}

export interface TsukihimeFilesQuery {
  entryId: number;
}

export interface TsukihimeSubtitleFile {
  attachmentId: number;
  filename: string;
  lang: string;
  trackName: string | null;
  size: number;
  url: string;
  sourceFilename: string;
}

export interface TsukihimeDownloadQuery {
  entryId: number;
  url: string;
  name: string;
  lang?: string;
}

export type TsukihimeApiResponse<T> = JimakuApiResponse<T>;

export type TsukihimeDownloadResult = JimakuDownloadResult;

export interface TsukihimeConfig {
  apiBaseUrl?: string;
  maxSearchResults?: number;
}

/** TMDB (The Movie Database) access for live-action drama and movie metadata. */
export interface TmdbConfig {
  apiKey?: string;
  apiKeyCommand?: string;
}
