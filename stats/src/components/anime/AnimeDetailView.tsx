import { useState, useEffect, useRef } from 'react';
import { useAnimeDetail } from '../../hooks/useAnimeDetail';
import { getStatsClient } from '../../hooks/useStatsApi';
import { confirmAnimeDelete } from '../../lib/delete-confirm';
import { epochDayToDate } from '../../lib/formatters';
import { AnimeHeader } from './AnimeHeader';
import { EpisodeList } from './EpisodeList';
import { AnimeWordList } from './AnimeWordList';
import { AnilistSelector } from './AnilistSelector';
import { TmdbSelector } from './TmdbSelector';
import { AnimeOverviewStats } from './AnimeOverviewStats';
import { LibraryEntryPicker } from './LibraryEntryPicker';
import { CHART_THEME } from '../../lib/chart-theme';
import { BarChart, Bar, XAxis, YAxis, Tooltip, ResponsiveContainer } from 'recharts';
import type { DailyRollup, StatsAnimeGroupOverrideRequest } from '../../types/stats';

interface AnimeDetailViewProps {
  catalogVersion?: number;
  animeId: number;
  onBack: () => void;
  /** Defaults to "Back to Library"; a part opened from a franchise card returns there. */
  backLabel?: string;
  onNavigateToWord?: (wordId: number) => void;
  onOpenEpisodeDetail?: (videoId: number) => void;
  /** Called after the whole library entry is deleted, so the caller can refresh. */
  onAnimeDeleted?: () => void;
  /**
   * Called after the AniList or TMDB link changes. The library list caches the
   * old provider ids (and with them the cover URL and media kind), so it has to
   * refetch or the grid keeps showing the previous title's art.
   */
  onProviderRelinked?: () => void;
  /** Called after an episode is reassigned to another entry. */
  onEpisodeMoved?: () => void;
  /** Called after the entry is moved to another franchise card or back. */
  onGroupChanged?: () => void;
}

/** The server explains a refused move (409) in its JSON body; show that text. */
function describeGroupError(err: unknown): string {
  const message = err instanceof Error ? err.message : '';
  const refused = /^Stats API error: 409 (.*)$/s.exec(message);
  if (refused) {
    try {
      const body = JSON.parse(refused[1]!) as { error?: unknown };
      if (typeof body.error === 'string') return body.error;
    } catch {
      // Fall through to the raw message.
    }
  }
  return message || 'Failed to move this title.';
}

type Range = 14 | 30 | 90;

function formatActiveMinutes(value: number | string) {
  const minutes = Number(value);
  return [`${Number.isFinite(minutes) ? minutes : 0} min`, 'Active Time'];
}

function AnimeWatchChart({ animeId }: { animeId: number }) {
  const [rollups, setRollups] = useState<DailyRollup[]>([]);
  const [range, setRange] = useState<Range>(30);

  useEffect(() => {
    let cancelled = false;
    getStatsClient()
      .getAnimeRollups(animeId, 90)
      .then((data) => {
        if (!cancelled) setRollups(data);
      })
      .catch(() => {
        if (!cancelled) setRollups([]);
      });
    return () => {
      cancelled = true;
    };
  }, [animeId]);

  const byDay = new Map<number, number>();
  for (const r of rollups) {
    byDay.set(r.rollupDayOrMonth, (byDay.get(r.rollupDayOrMonth) ?? 0) + r.totalActiveMin);
  }
  const chartData = Array.from(byDay.entries())
    .sort(([a], [b]) => a - b)
    .map(([day, mins]) => ({
      date: epochDayToDate(day).toLocaleDateString(undefined, { month: 'short', day: 'numeric' }),
      minutes: Math.round(mins),
    }))
    .slice(-range);

  const ranges: Range[] = [14, 30, 90];

  if (chartData.length === 0) return null;

  return (
    <div className="bg-ctp-surface0 border border-ctp-surface1 rounded-lg p-4">
      <div className="flex items-center justify-between mb-3">
        <h3 className="text-sm font-semibold text-ctp-text">Watch Time</h3>
        <div className="flex gap-1">
          {ranges.map((r) => (
            <button
              key={r}
              onClick={() => setRange(r)}
              className={`px-2 py-0.5 text-xs rounded ${
                range === r
                  ? 'bg-ctp-surface2 text-ctp-text'
                  : 'text-ctp-overlay2 hover:text-ctp-subtext0'
              }`}
            >
              {r}d
            </button>
          ))}
        </div>
      </div>
      <ResponsiveContainer width="100%" height={160}>
        <BarChart data={chartData}>
          <XAxis
            dataKey="date"
            tick={{ fontSize: 10, fill: CHART_THEME.tick }}
            axisLine={false}
            tickLine={false}
          />
          <YAxis
            tick={{ fontSize: 10, fill: CHART_THEME.tick }}
            axisLine={false}
            tickLine={false}
            width={30}
          />
          <Tooltip
            contentStyle={{
              background: CHART_THEME.tooltipBg,
              border: `1px solid ${CHART_THEME.tooltipBorder}`,
              borderRadius: 6,
              color: CHART_THEME.tooltipText,
              fontSize: 12,
            }}
            labelStyle={{ color: CHART_THEME.tooltipLabel }}
            formatter={formatActiveMinutes}
          />
          <Bar dataKey="minutes" fill={CHART_THEME.barFill} radius={[3, 3, 0, 0]} />
        </BarChart>
      </ResponsiveContainer>
    </div>
  );
}

function useAnimeKnownWords(animeId: number) {
  const [summary, setSummary] = useState<{
    totalUniqueWords: number;
    knownWordCount: number;
  } | null>(null);
  useEffect(() => {
    let cancelled = false;
    getStatsClient()
      .getAnimeKnownWordsSummary(animeId)
      .then((data) => {
        if (!cancelled) setSummary(data);
      })
      .catch(() => {
        if (!cancelled) setSummary(null);
      });
    return () => {
      cancelled = true;
    };
  }, [animeId]);
  return summary;
}

export function AnimeDetailView({
  catalogVersion,
  animeId,
  onBack,
  backLabel = 'Back to Library',
  onNavigateToWord,
  onOpenEpisodeDetail,
  onAnimeDeleted,
  onProviderRelinked,
  onEpisodeMoved,
  onGroupChanged,
}: AnimeDetailViewProps) {
  const { data, loading, error, reload } = useAnimeDetail(animeId, catalogVersion);
  const [showAnilistSelector, setShowAnilistSelector] = useState(false);
  const [showTmdbSelector, setShowTmdbSelector] = useState(false);
  const [coverRetryToken, setCoverRetryToken] = useState(0);
  const [isDeletingAnime, setIsDeletingAnime] = useState(false);
  const [deleteError, setDeleteError] = useState<string | null>(null);
  const isDeletingAnimeRef = useRef(false);
  const [showGroupPicker, setShowGroupPicker] = useState(false);
  const [groupBusyTargetId, setGroupBusyTargetId] = useState<number | null>(null);
  const [groupError, setGroupError] = useState<string | null>(null);
  const knownWordsSummary = useAnimeKnownWords(animeId);

  useEffect(() => {
    setCoverRetryToken(0);
  }, [animeId]);

  if (loading) return <div className="text-ctp-overlay2 p-4">Loading...</div>;
  if (error) return <div className="text-ctp-red p-4">Error: {error}</div>;
  if (!data?.detail) return <div className="text-ctp-overlay2 p-4">Library entry not found</div>;

  const { detail, episodes, anilistEntries, group } = data;

  // `busyId` marks which picker row shows progress; the entry's own id for header actions.
  const applyGroupOverride = async (request: StatsAnimeGroupOverrideRequest, busyId: number) => {
    setGroupBusyTargetId(busyId);
    setGroupError(null);
    try {
      await getStatsClient().setAnimeGroupOverride(animeId, request);
      setShowGroupPicker(false);
      reload();
      onGroupChanged?.();
    } catch (err) {
      setGroupError(describeGroupError(err));
    } finally {
      setGroupBusyTargetId(null);
    }
  };

  const handleDeleteAnime = async () => {
    if (isDeletingAnimeRef.current) return;
    isDeletingAnimeRef.current = true;
    // Cleared up front so cancelling a retry doesn't leave the previous
    // attempt's failure on screen.
    setDeleteError(null);
    let confirmed = false;
    try {
      confirmed = await confirmAnimeDelete(detail.canonicalTitle, detail.episodeCount);
    } catch (err) {
      setDeleteError(err instanceof Error ? err.message : 'Failed to confirm delete.');
      isDeletingAnimeRef.current = false;
      return;
    }
    if (!confirmed) {
      isDeletingAnimeRef.current = false;
      return;
    }

    setDeleteError(null);
    setIsDeletingAnime(true);
    try {
      await getStatsClient().deleteAnime(animeId);
      onAnimeDeleted?.();
      onBack();
    } catch (err) {
      setDeleteError(err instanceof Error ? err.message : 'Failed to delete this title.');
      setIsDeletingAnime(false);
    } finally {
      isDeletingAnimeRef.current = false;
    }
  };

  return (
    <div className="space-y-4">
      <button
        type="button"
        onClick={onBack}
        className="text-sm text-ctp-blue hover:text-ctp-sapphire transition-colors"
      >
        &larr; {backLabel}
      </button>
      <AnimeHeader
        detail={detail}
        anilistEntries={anilistEntries ?? []}
        group={group}
        groupBusy={groupBusyTargetId !== null}
        onMoveToGroup={() => {
          setGroupError(null);
          setShowGroupPicker(true);
        }}
        onSetGroupMode={(mode) => void applyGroupOverride({ mode }, animeId)}
        coverRetryToken={coverRetryToken}
        onChangeAnilist={() => setShowAnilistSelector(true)}
        onChangeTmdb={() => setShowTmdbSelector(true)}
        onDeleteAnime={() => void handleDeleteAnime()}
        isDeletingAnime={isDeletingAnime}
      />
      {deleteError ? <div className="text-sm text-ctp-red">{deleteError}</div> : null}
      {groupError && !showGroupPicker ? (
        <div role="alert" className="text-sm text-ctp-red">
          {groupError}
        </div>
      ) : null}
      {showGroupPicker && (
        <LibraryEntryPicker
          heading="Move to another anime"
          mediaKind="anime"
          excludeAnimeIds={[animeId]}
          filter={(entry) => entry.anilistId !== null}
          busyAnimeId={groupBusyTargetId}
          error={groupError}
          onSelect={(entry) =>
            void applyGroupOverride({ mode: 'join', targetAnimeId: entry.animeId }, entry.animeId)
          }
          onClose={() => setShowGroupPicker(false)}
        />
      )}
      <AnimeOverviewStats detail={detail} knownWordsSummary={knownWordsSummary} />
      <EpisodeList
        episodes={episodes}
        movie={detail.tmdbType === 'movie'}
        mediaKind={detail.mediaKind}
        animeId={animeId}
        onEpisodeMoved={(removedPreviousAnime) => {
          onEpisodeMoved?.();
          // The last episode taking the entry with it leaves nothing to show.
          if (removedPreviousAnime) onBack();
          else reload();
        }}
        onOpenDetail={onOpenEpisodeDetail ? (videoId) => onOpenEpisodeDetail(videoId) : undefined}
      />
      <AnimeWatchChart animeId={animeId} />
      <AnimeWordList animeId={animeId} onNavigateToWord={onNavigateToWord} />
      {detail.mediaKind !== 'youtube' && showAnilistSelector && (
        <AnilistSelector
          animeId={animeId}
          initialQuery={detail.canonicalTitle}
          onClose={() => setShowAnilistSelector(false)}
          onLinked={() => {
            setShowAnilistSelector(false);
            setCoverRetryToken((value) => value + 1);
            reload();
            onProviderRelinked?.();
          }}
        />
      )}
      {showTmdbSelector && (
        <TmdbSelector
          animeId={animeId}
          initialQuery={detail.canonicalTitle}
          onClose={() => setShowTmdbSelector(false)}
          onLinked={() => {
            setShowTmdbSelector(false);
            setCoverRetryToken((value) => value + 1);
            reload();
            onProviderRelinked?.();
          }}
        />
      )}
    </div>
  );
}
