import { formatDuration, formatNumber } from '../../lib/formatters';
import { buildLookupRateDisplay } from '../../lib/yomitan-lookup';
import { WORDS_SEEN_TOOLTIP } from '../../lib/session-word-count';
import { Tooltip } from '../layout/Tooltip';
import type { AnimeDetailData, StatsKnownWordsSummary } from '../../types/stats';

interface AnimeOverviewStatsProps {
  detail: AnimeDetailData['detail'];
  knownWordsSummary: StatsKnownWordsSummary | null;
}

interface MetricProps {
  label: string;
  value: string;
  unit?: string;
  color: string;
  tooltip: string;
  sub?: string;
}

function Metric({ label, value, unit, color, tooltip, sub }: MetricProps) {
  return (
    <Tooltip text={tooltip}>
      <div className="flex flex-col items-center gap-1 px-3 py-3 rounded-lg bg-ctp-surface1/40 hover:bg-ctp-surface1/70 transition-colors">
        <div className={`text-2xl font-bold font-mono tabular-nums ${color}`}>
          {value}
          {unit && <span className="text-sm font-normal text-ctp-overlay2 ml-0.5">{unit}</span>}
        </div>
        <div className="text-[11px] uppercase tracking-wider text-ctp-overlay2 font-medium">
          {label}
        </div>
        {sub && <div className="text-[11px] text-ctp-overlay1">{sub}</div>}
      </div>
    </Tooltip>
  );
}

export function AnimeOverviewStats({ detail, knownWordsSummary }: AnimeOverviewStatsProps) {
  const lookupRate = buildLookupRateDisplay(detail.totalYomitanLookupCount, detail.totalWordsSeen);

  const known =
    knownWordsSummary && knownWordsSummary.totalUniqueWords > 0
      ? {
          uniquePercent: Math.round(
            (knownWordsSummary.knownWordCount / knownWordsSummary.totalUniqueWords) * 100,
          ),
          seenPercent: Math.round(
            (knownWordsSummary.knownWordsSeen / knownWordsSummary.totalWordsSeen) * 100,
          ),
          tooltip: `${formatNumber(knownWordsSummary.knownWordCount)} known out of ${formatNumber(knownWordsSummary.totalUniqueWords)} unique words in this title. Names and grammar don't count.`,
        }
      : null;

  return (
    <div className="bg-ctp-surface0 border border-ctp-surface1 rounded-lg p-4 space-y-3">
      {/* Primary metrics - always 4 columns on sm+ */}
      <div className="grid grid-cols-2 sm:grid-cols-4 gap-2">
        <Metric
          label="Watch Time"
          value={formatDuration(detail.totalActiveMs)}
          color="text-ctp-blue"
          tooltip="Total active watch time for this title"
        />
        <Metric
          label="Sessions"
          value={String(detail.totalSessions)}
          color="text-ctp-peach"
          tooltip="Number of immersion sessions on this title"
        />
        <Metric
          label={detail.mediaKind === 'youtube' ? 'Videos' : 'Episodes'}
          value={String(detail.episodeCount)}
          color="text-ctp-yellow"
          tooltip={`Number of tracked ${detail.mediaKind === 'youtube' ? 'videos' : 'episodes'} for this title`}
        />
        <Metric
          label="Words Seen"
          value={formatNumber(detail.totalTokensSeen)}
          color="text-ctp-mauve"
          tooltip={WORDS_SEEN_TOOLTIP}
        />
      </div>

      {/* Secondary metrics - fills row evenly */}
      <div className="grid grid-cols-2 sm:grid-cols-4 gap-2">
        <Metric
          label="Cards Mined"
          value={formatNumber(detail.totalCards)}
          color="text-ctp-cards-mined"
          tooltip="Anki cards created from subtitle lines in this title"
        />
        <Metric
          label="Lookups"
          value={formatNumber(detail.totalYomitanLookupCount)}
          color="text-ctp-lavender"
          tooltip="Total Yomitan dictionary lookups during sessions"
        />
        {lookupRate ? (
          <Metric
            label="Lookup Rate"
            value={lookupRate.shortValue}
            color="text-ctp-sapphire"
            tooltip="Yomitan lookups per 100 vocabulary words seen. Names and grammar don't count."
          />
        ) : (
          <Metric
            label="Lookup Rate"
            value="—"
            color="text-ctp-overlay2"
            tooltip="No lookups recorded yet"
          />
        )}
        {known ? (
          <Metric
            label="Known Unique Words"
            value={`${known.uniquePercent}%`}
            sub={`${known.seenPercent}% of vocabulary seen`}
            color="text-ctp-green"
            tooltip={known.tooltip}
          />
        ) : (
          <Metric
            label="Known Unique Words"
            value="—"
            color="text-ctp-overlay2"
            tooltip="No known-word data yet"
          />
        )}
      </div>
    </div>
  );
}
