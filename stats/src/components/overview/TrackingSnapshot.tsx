import type { OverviewSummary } from '../../lib/dashboard-data';
import { formatNumber } from '../../lib/formatters';
import { WORDS_SEEN_TOOLTIP } from '../../lib/session-word-count';
import type { StatsKnownWordsSummary } from '../../types/stats';
import { Tooltip } from '../layout/Tooltip';

interface TrackingSnapshotProps {
  summary: OverviewSummary;
  showTrackedCardNote?: boolean;
  knownWordsSummary: StatsKnownWordsSummary | null;
}

export function TrackingSnapshot({
  summary,
  showTrackedCardNote = false,
  knownWordsSummary,
}: TrackingSnapshotProps) {
  return (
    <div className="bg-ctp-surface0 border border-ctp-surface1 rounded-lg p-4">
      <h3 className="text-sm font-semibold text-ctp-text">Tracking Snapshot</h3>
      <p className="mt-1 mb-3 text-xs text-ctp-overlay2">
        Lifetime totals sourced from summary tables.
      </p>
      {showTrackedCardNote && (
        <div className="mb-3 rounded-lg border border-ctp-surface2 bg-ctp-surface1/50 px-3 py-2 text-xs text-ctp-subtext0">
          No lifetime card totals in the summary table yet. New cards mined after this fix will
          appear here.
        </div>
      )}
      <div className="grid grid-cols-2 sm:grid-cols-4 gap-3 text-sm">
        <Tooltip text="Total immersion sessions recorded across all time">
          <div className="h-full rounded-lg bg-ctp-surface1/60 p-3">
            <div className="text-xs uppercase tracking-wide text-ctp-overlay2">Sessions</div>
            <div className="mt-1 text-xl font-semibold font-mono tabular-nums text-ctp-lavender">
              {formatNumber(summary.totalSessions)}
            </div>
          </div>
        </Tooltip>
        <Tooltip text="Total active watch time across all sessions">
          <div className="h-full rounded-lg bg-ctp-surface1/60 p-3">
            <div className="text-xs uppercase tracking-wide text-ctp-overlay2">Watch Time</div>
            <div className="mt-1 text-xl font-semibold font-mono tabular-nums text-ctp-mauve">
              {summary.allTimeMinutes < 60
                ? `${summary.allTimeMinutes}m`
                : `${(summary.allTimeMinutes / 60).toFixed(1)}h`}
            </div>
          </div>
        </Tooltip>
        <Tooltip text="Number of distinct days with at least one session">
          <div className="h-full rounded-lg bg-ctp-surface1/60 p-3">
            <div className="text-xs uppercase tracking-wide text-ctp-overlay2">Active Days</div>
            <div className="mt-1 text-xl font-semibold font-mono tabular-nums text-ctp-peach">
              {formatNumber(summary.activeDays)}
            </div>
          </div>
        </Tooltip>
        <Tooltip text="Average active watch time per session in minutes">
          <div className="h-full rounded-lg bg-ctp-surface1/60 p-3">
            <div className="text-xs uppercase tracking-wide text-ctp-overlay2">Avg Session</div>
            <div className="mt-1 text-xl font-semibold font-mono tabular-nums text-ctp-yellow">
              {formatNumber(summary.averageSessionMinutes)}
              <span className="text-sm text-ctp-overlay2 ml-0.5">min</span>
            </div>
          </div>
        </Tooltip>
        <Tooltip text="Total unique videos watched across all titles in your library">
          <div className="h-full rounded-lg bg-ctp-surface1/60 p-3">
            <div className="text-xs uppercase tracking-wide text-ctp-overlay2">Episodes</div>
            <div className="mt-1 text-xl font-semibold font-mono tabular-nums text-ctp-blue">
              {formatNumber(summary.totalEpisodesWatched)}
            </div>
          </div>
        </Tooltip>
        <Tooltip text="Number of titles fully completed">
          <div className="h-full rounded-lg bg-ctp-surface1/60 p-3">
            <div className="text-xs uppercase tracking-wide text-ctp-overlay2">Titles</div>
            <div className="mt-1 text-xl font-semibold font-mono tabular-nums text-ctp-sapphire">
              {formatNumber(summary.totalAnimeCompleted)}
            </div>
          </div>
        </Tooltip>
        <Tooltip text="Total Anki cards mined from subtitle lines across all sessions">
          <div className="h-full rounded-lg bg-ctp-surface1/60 p-3">
            <div className="text-xs uppercase tracking-wide text-ctp-overlay2">Cards Mined</div>
            <div className="mt-1 text-xl font-semibold font-mono tabular-nums text-ctp-cards-mined">
              {formatNumber(summary.totalTrackedCards)}
            </div>
          </div>
        </Tooltip>
        <Tooltip text="Lifetime Yomitan lookups per 100 vocabulary words seen. Names and grammar don't count.">
          <div className="h-full rounded-lg bg-ctp-surface1/60 p-3">
            <div className="text-xs uppercase tracking-wide text-ctp-overlay2">Lookup Rate</div>
            <div className="mt-1 text-xl font-semibold font-mono tabular-nums text-ctp-flamingo">
              {summary.lookupRate?.shortValue ?? '—'}
            </div>
          </div>
        </Tooltip>
        <Tooltip text={WORDS_SEEN_TOOLTIP}>
          <div className="h-full rounded-lg bg-ctp-surface1/60 p-3">
            <div className="text-xs uppercase tracking-wide text-ctp-overlay2">Words Today</div>
            <div className="mt-1 text-xl font-semibold font-mono tabular-nums text-ctp-sky">
              {formatNumber(summary.wordsToday)}
            </div>
          </div>
        </Tooltip>
        <Tooltip text="Unique headwords seen for the first time today">
          <div className="h-full rounded-lg bg-ctp-surface1/60 p-3">
            <div className="text-xs uppercase tracking-wide text-ctp-overlay2">New Words Today</div>
            <div className="mt-1 text-xl font-semibold font-mono tabular-nums text-ctp-rosewater">
              {formatNumber(summary.newWordsToday)}
            </div>
          </div>
        </Tooltip>
        <Tooltip text="Unique headwords seen for the first time this week">
          <div className="h-full rounded-lg bg-ctp-surface1/60 p-3">
            <div className="text-xs uppercase tracking-wide text-ctp-overlay2">New Words</div>
            <div className="mt-1 text-xl font-semibold font-mono tabular-nums text-ctp-pink">
              {formatNumber(summary.newWordsThisWeek)}
            </div>
          </div>
        </Tooltip>
        {knownWordsSummary && knownWordsSummary.totalWordsSeen > 0 && (
          <Tooltip text="How much of the vocabulary in your subtitles you have in Anki, counting every time a word appeared. Below it, how many different words that is. Names and grammar don't count.">
            <div className="h-full rounded-lg bg-ctp-surface1/60 p-3">
              <div className="text-xs uppercase tracking-wide text-ctp-overlay2">Known Words</div>
              <div className="mt-1 text-xl font-semibold font-mono tabular-nums text-ctp-green">
                {Math.round(
                  (knownWordsSummary.knownWordsSeen / knownWordsSummary.totalWordsSeen) * 100,
                )}
                %<span className="text-sm text-ctp-overlay2 ml-1">of vocabulary seen</span>
              </div>
              <div className="text-xs text-ctp-overlay2">
                {formatNumber(knownWordsSummary.knownWordCount)} known words
              </div>
            </div>
          </Tooltip>
        )}
      </div>
    </div>
  );
}
