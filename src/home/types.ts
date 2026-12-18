import type { MediaKind } from '../shared/media-kind';

export type WebTab = 'jellyfin' | 'youtube' | 'stats' | 'settings';

export interface Episode {
  path: string;
  category?: import('../shared/library-media').LibraryCategory;
  season: number | null;
  label?: string | null;
  offline?: boolean;
  episode: number | null;
}

export interface WatchingItem extends Episode {
  start: number;
  dismissed?: boolean;
  key: string;
  session: string;
  duration: number;
}

export type Provider = 'anilist' | 'tmdb';
export interface Identity {
  anilistId?: number;
  format?: 'movie' | 'series';
  title: string;
  season: number | null;
}

export interface Details {
  providerId?: number;
  episodesTotal?: number | null;
  year?: number | null;
  manual?: boolean;
  name: string;
  kind: Exclude<MediaKind, 'youtube'> | null;
  format: string | null;
  description: string | null;
  poster: string | null;
}

export interface EpisodeTitles {
  firstEpisode: number;
  tmdbId: number | null;
  season: number;
  manual: boolean;
  titles: Record<number, string>;
  retryAt: number;
}

export interface Show {
  episodeTitles?: Record<number, EpisodeTitles>;
  title: string;
  key: string;
  episodes: Episode[];
  details?: Details;
  seriesDetails?: Details;
  seasonPosters?: Record<number, string>;
  seasons?: Record<number, Details>;
}

export interface LibraryStatus {
  folders: string[];
  online: boolean;
  scanning: boolean;
  artwork?: { done: number; total: number };
  files: number;
  total: number;
  pending: number;
  showMetadataProgress: boolean;
  warnings: string[];
}

export type HomeUpdate =
  | { type: 'watching'; items: WatchingItem[] }
  | { type: 'discover'; keys: string[] }
  | { type: 'jellyfin'; enabled: boolean }
  | { type: 'status'; status: LibraryStatus }
  | { type: 'shows'; shows: Show[]; reset: boolean }
  | { type: 'webFailed'; tab: WebTab; message: string };

export type HomeAction =
  | { webTab: WebTab | null }
  | 'ready'
  | 'add'
  | 'scan'
  | 'open'
  | 'jellyfin'
  | 'cancel-search'
  | { match: string; provider: Provider; query: string }
  | {
      episodeLink: string;
      season: number;
      tmdbSeason: number;
      firstEpisode: number;
      choice: string | null;
    }
  | { assign: string; choice: string | null; season?: number }
  | { continueWatching: string }
  | { importDismissals: [string, string][] }
  | { dismiss: boolean; key: string; session: string }
  | { remove: string }
  | { play: string }
  | { url: string }
  | { online: boolean };
