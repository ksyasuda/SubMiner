---
title: Track Japanese immersion and vocabulary growth in mpv
description: Review watch time, vocabulary, and Anki mining in the local SubMiner dashboard. Search previous subtitles and revisit words you missed.
---

# Immersion tracking

SubMiner records what you watch and mine in a local SQLite database and shows it in a stats dashboard. Tracking is on by default. The library can send titles to AniList and TMDB for metadata. See [privacy and network activity](/privacy).

## What gets tracked

- Watch sessions: time watched, subtitle lines seen, words seen, cards mined, pauses and seeks.
- Every primary subtitle line you see, with its timing, so you can search and mine from it later.
- Vocabulary and kanji you encounter, with how often and where.
- Library entries per show and episode, with cover art from AniList (or TMDB for live action) and YouTube channel metadata.

An episode counts as watched once you reach 85% of it. You can also press **W** to mark it watched. Home advances to the next unwatched episode even if you rewind before closing the video.

## Setup

To turn tracking off, set `enabled` to `false` and restart SubMiner.

```jsonc
{
  "immersionTracking": {
    "enabled": false,
  },
}
```

An empty `immersionTracking.dbPath` stores `immersion.sqlite` in SubMiner's config directory (`~/.config/SubMiner/` on Linux). See [Backup and migration](/backup) before moving an existing database.

Stats and [Home](/home) share the catalog in this database. Opening Stats or Home automatically upgrades the database to schema 31, including existing Stats matches and any previous Home index, preferences, manual links and posters. Open Home once on each machine to import previously hidden shows. [Stats sync](/sync) includes Currently Watching removals and Undo. Update both machines before syncing. Indexing works with tracking disabled and creates no watch sessions. Stats sync excludes the Home folder index and unwatched titles. A full database backup includes both.

Stats and Home use FFmpeg to shrink larger covers to WebP thumbnails up to 320 × 448 pixels when that saves space. Stats optimizes older covers in the background and keeps YouTube titles, descriptions and channel details without the raw yt-dlp responses. SQLite can reuse freed space before the database file shrinks during maintenance.

To share stats and watch history between machines, use [`subminer sync <host>`](/sync). It merges both databases. Copying the file with a cloud sync tool makes one side overwrite the other.

## Open the dashboard

- In [Desktop Home](/home), choose **Stats**. With immersion tracking enabled, this starts the local server if needed and opens the dashboard in the same window.
- In the overlay: focus it and press the `stats.toggleKey` key (Backquote by default).
- In a browser: run `subminer stats`, then open `http://127.0.0.1:6969` (or your `stats.serverPort`). Set `stats.autoOpenBrowser` to open it automatically.
- Background server: `subminer stats -b` starts a stats server that keeps running without the launcher attached. `subminer stats -s` stops it. You can still start SubMiner for playback while it runs.

`subminer stats` fails if `immersionTracking.enabled` is `false`. The server only answers on localhost, so reverse proxies and Tailscale Serve URLs do not work.

## Stats dashboard

### Overview

Recent sessions, a streak calendar, watch-time history, and totals for completed episodes and shows.

To delete your latest session, stop playback or close mpv first. Pausing keeps the session active. You can leave SubMiner running in the background.

Deleting a session or session group refreshes the Overview totals, charts, calendar, and vocabulary summary automatically. If a refresh fails, Overview keeps the previous totals visible and offers **Retry**.

![Stats Overview](/screenshots/stats-overview.png)

### Library

Your shows as cover-art cards with search, sorting, per-series progress, and an episode list linking to mined cards. The **All Titles** / **Anime** / **Live Action** / **YouTube** selector filters the grid. YouTube videos are grouped by channel.

Seasons, movies, and OVAs of one anime share a card. SubMiner follows AniList's sequel, prequel, parent, side-story, summary, and compilation links, including through entries you have not watched, so two films can meet at a TV series you never played. Spin-offs and alternative versions keep their own cards. A shared card is named after the anime's first TV series, shows the cover of the earliest part you have, and opens to a list of its parts in release order. Relations come from AniList in the background and refresh weekly, so a newly linked show can take a minute to join its card.

If a part lands on the wrong card, open it and choose **Move to Another Anime…** (the target must be linked to AniList) or **Show On Its Own**. **Put Back Where AniList Has It** undoes either. This only changes how the library is listed; duplicate entries for the same season still need a merge.

Stats and Home use AniList IDs from local show and movie NFO files when available. For automatic searches they remove release tags, check the format when known and compare English, romaji and native titles and aliases. A unique exact match wins. Longer titles can match with at least 90% similarity and an eight percentage point lead. Ambiguous results stay unlinked. Live-action fallback uses an exact title on [TMDB](/configuration#tmdb).

Open the Stats entry and choose **Link to AniList** or **Link to TMDB** to search by title or ID (`#123` for AniList, `tv/123` or `movie/123` for TMDB). Use **Change AniList Entry** or **Change TMDB Title** to correct a saved link. The correction appears in Home too. A later season keeps its own link when the series match changes. For indexed files, Stats also displays the episode titles saved by [Home](/home#build-a-local-library). Home can link these separately to a TMDB season while keeping the AniList match. The episode list separates recognized films and specials. Choose **Show credits** to include opening and ending clips.

The same show can end up on several cards when release names disagree. To fix that:

- Merge: click **Select** (the grid then lists every entry on its own), tick the duplicate cards, choose **Merge Selected**, and pick the entry to keep. Sessions, cards, and watch time move over, and future episodes with those names join the kept entry.
- Move one episode: hover its row in the episode list and click **→** to assign it to another entry. SubMiner remembers the correction.
- Suggested merges appear as **Possible duplicate** above the grid. Choose **Review merge** or **Not duplicates**.

**Delete Entry** in a title's header removes the show with all its episodes, sessions, and lines. You cannot delete the title that is currently playing.

![Stats Library](/screenshots/stats-library.png)

### How known words are counted

Every page uses the same rules. A word is known when the subtitle overlay would color it as known: the dictionary form or a conjugation matches a card, in the reading that card teaches, using your [match mode](/subtitle-annotations#known-words). Particles, grammar, names, and words you hid don't count either way.

There are two percentages, and they answer different questions:

- **Unique words** counts each dictionary word once. Titles, episodes, and Vocabulary use it to show how much of the vocabulary you know.
- **Words seen** counts every appearance, so common words weigh more. Overview and sessions use it, and titles and episodes show it next to the unique percentage. It is closer to how much of the dialogue you know. Word totals, words per minute, and lookups per 100 words use this count on every page.

Sessions that expired under a [retention](#retention) limit have no lines left to count. Totals still include them, but with every token counted, so those periods look about twice as high.

A name is a word that matched the [character dictionary](/character-dictionary) while you watched, or that the tokenizer tagged as a proper noun. Older sessions only have the tokenizer's tag until you play that season again: once its character dictionary is ready, SubMiner moves its characters out of the words in those sessions. Name matching has to be on, and the season has to be matched on AniList.

### Trends

Pick a date range (or set **Custom** dates), group by day, week, or month, and the whole page follows. Your choices are remembered.

- **Summary**: totals for the range, compared with the period just before it.
- **Activity**: watch time, cards, words, and finished episodes. Click a bar to open that period's sessions.
- **Learning**: new words per 1,000 words seen, and how common those new words are. Conjugations of a word count once, and names are left out.
- **Efficiency**: words per minute, cards per hour, and lookups per 100 words. Daily views use a rolling 7 days, and gaps mean too little data to rate.
- **Running total**: one chart with a switcher for each metric, climbing from zero at the start of the range.
- **Patterns**: a day and hour heatmap of when you watch.
- **Titles**: a timeline of what you watched when, and a sortable summary table. Click a title, or use the filter box, to narrow the page to it. **↗** opens the title.

An episode counts as finished once, on the last day you watched it.

![Stats Trends](/screenshots/stats-trends.png)

### Sessions

Session history. Expand a session for its pace, lines, known-word rate, lookups, and paused time, plus a reading density chart of known and unknown words over the session with Yomitan lookup ticks and clickable card-mined markers underneath. The **↗** button on a row opens that show's detail view.

![Stats Sessions](/screenshots/stats-sessions.png)

### Vocabulary

Words are counted as dictionary words, so a word's conjugations count once. Names are left out unless you turn off **Hide names**.

- **Summary**: words seen, how many are in Anki, new words this week, and kanji seen.
- **Known Words by Frequency**: how much of each frequency band you already know.
- **Vocabulary Growth**: your running total of words seen.
- **Words**: one table for every word you have seen. **Worth mining** lists common words you haven't mined, most seen first. **All words**, **Across titles**, and **Newest** are the other views. Sort by any column, or filter by known words, names, kana, and part of speech. Searching looks through everything, including conjugated forms and readings. Click a word for its forms, where it appeared, and example lines you can mine from. **Hide** excludes a word.
- **Kanji**: every kanji you have seen, shaded by how often. Dashed kanji are not in any word you know.

**Exclusions** at the bottom of the page lists hidden words so you can restore them. **Clean up duplicates** removes lines repeated by karaoke openings and animated signs (see [Repeated lines](#repeated-lines)).

![Stats Vocabulary](/screenshots/stats-vocabulary.png)

### Search

Searches the primary subtitle lines and titles in your history. **Search by headword** is on by default, so `知らない` also finds inflected forms. Turn it off for exact text matching. Secondary subtitles are not searched.

![Stats Search](/screenshots/stats-search.png)

## Mining from the dashboard

Search results and the Vocabulary word panel can create cards from past lines, as long as the source video file is still available. Lines from a stream, such as Jellyfin or YouTube, have no file to cut clips from, so they say so instead of offering mining. Lines you can mine are listed first. The word panel counts how many of a word's lines this affects, and the word table marks words with only streamed lines as **Stream only**.

- **Mine Word**: looks up the word with the selected dictionary backend (Yomitan or Hachidori), plus sentence, audio, and image. The history line you picked is the card's sentence, even while mpv plays another line. Hachidori uses its own Anki template, dictionary aliases, and frequency data.
- **Mine Sentence**: a sentence card with `IsSentenceCard` set, for Lapis and Kiku note types.
- **Mine Audio**: an audio card with `IsAudioCard` set.

Word and audio mining appear only when the word occurs in the sentence. All three use your `ankiConnect` deck, note type, fields, and media settings. Anki must be running, and Mine Word needs dictionaries in the selected backend.

Dashboard cards also get the `SubMiner::Stats` tag. With the Anki proxy off, SubMiner uses it to keep the chosen history line when polling picks up the card.

## Repeated lines

Karaoke openings and animated signs repeat the same text once per frame. SubMiner collapses these as it records, so one lyric is stored once. Stats recorded before that can hold hundreds of copies and skew Top Repeated Words.

To clean them, use **Clean up duplicates** in the Vocabulary tab: pick a time window, **Scan** to preview, then **Clean Up**. Or from the terminal:

```bash
subminer stats cleanup --duplicate-lines --dry-run --lookback-days 30
subminer stats cleanup --duplicate-lines --lookback-days 30
```

Leave out `--lookback-days` to scan all history. Word and kanji counts are corrected. Watch time and session totals are not changed.

## Maintenance commands

| Command                                    | What it does                                                              |
| ------------------------------------------ | ------------------------------------------------------------------------- |
| `subminer stats cleanup`                   | Repair word readings and part of speech, drop words that fail the filters |
| `subminer stats cleanup -l`                | Recompute lifetime totals from episode history, keeping old totals        |
| `subminer stats cleanup --duplicate-lines` | Collapse repeated karaoke and sign lines (see above)                      |

`subminer stats rebuild` and `subminer stats backfill` run the same lifetime repair as `cleanup -l`.

## Database maintenance

Schema 31 stores each word's dictionary reading and keeps names apart from ordinary words with the same spelling. No history is lost, but the word totals you see are lower because every page now leaves out particles, grammar, names and hidden words.

Schema 30 removes the individual hit or miss events for automatic known-word checks. Stats still records the totals and keeps Yomitan lookups and mined cards. The session events API loses the individual automatic checks. [Back up your database](/backup) before upgrading if you need that detail. Update and open SubMiner on both machines before syncing.

When you launch a video from the CLI with SubMiner closed, the terminal shows migration progress, including the one-time rebuild of daily and monthly trends, before playback. If maintenance fails, the launcher warns you and continues playback. Tracking may be unavailable until the database is accessible again. Press Ctrl+C to cancel playback as well.

The desktop app and Stats daemon start cleanup after five minutes without playback. Closing mpv ends the session even if SubMiner stays in the tray. Starting playback or quitting stops local background cleanup. Completed batches stay saved, and unfinished work resumes when idle. After removing old checks, SubMiner compacts the database once, even when scheduled compaction is disabled.

Set `immersionTracking.retention.vacuumIntervalDays` to the minimum days between scheduled compactions. The default `0` disables them. SubMiner checks at most daily during idle time and runs `VACUUM` when estimated unused space reaches both 50 MiB and 15% of the database.

If another process is writing to the database, SubMiner retries tracker startup in the background and picks up the current video when the database becomes available. Once tracking starts, SubMiner buffers playback activity across episode changes while writes are blocked. If you quit during that time, SubMiner saves the outstanding activity in a private folder beside the database (for example, `immersion.sqlite.pending/`) and imports it on the next startup. Keep that folder with the database if you move it before recovery.

Sync includes pending activity even before you reopen SubMiner. If an episode synced before SubMiner identified its series or channel, the next sync after identification fills in the missing library entry. SubMiner also credits vocabulary and cards to the series or channel when identification finishes after playback. If a recovery file contains an invalid session, SubMiner imports the valid sessions and keeps the original file with a `.bad` suffix for inspection.

## Retention

The default `balanced` preset keeps everything. With `immersionTracking.retentionMode` set to `preset`, change `immersionTracking.retentionPreset` to `minimal` for 14 days of sessions or `deep-history` for 60. Explicit `immersionTracking.retention.*Days` values override the preset, including `0` (keep all). Remove explicit overrides to use the preset durations. [Back up your history](/backup) before shortening retention.

Lifetime totals and vocabulary counts are stored separately and stay exact when old sessions are pruned. Monthly totals keep activity after its daily details expire. If you change timezones, SubMiner recalculates dates for retained sessions in the background. Expired activity stays on its original day. Older databases did not record the timezone. If one old total combines expired sessions and sessions that changed dates, SubMiner can only estimate how much activity belongs on each date.

When a session expires, SubMiner keeps its ID, video ID and calendar day until you delete the video. This prevents another machine with longer retention from restoring sessions you let expire. If sync first brings in only a historical total, a later sync with a machine that has the full session can fill in its subtitles and vocabulary without counting it twice. If archived totals overlap and SubMiner cannot separate them, sync keeps the local totals. Sessions that expired before this upgrade no longer have IDs to compare.

Deleting retained sessions preserves earlier word and kanji discovery dates from pruned history. New occurrences record observation time so deletion can update their dates exactly. Older history used write time, so an earlier discovery date is preserved when its origin cannot be determined.

See [Immersion tracking](/configuration#immersion-tracking) and [Stats dashboard](/configuration#stats-dashboard) in the config reference for every option and default.
