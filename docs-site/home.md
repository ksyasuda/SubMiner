---
title: Browse your video library and resume shows in SubMiner Home
description: Open the Home window, add local video folders, resume episodes in mpv, name files so seasons group correctly, and fix wrong matches.
---

# Home and local library

Home is SubMiner's main window. Resume the show you watched last, browse your video folders, and open YouTube, Jellyfin, Stats and Settings in one place. Videos play in mpv with the mining overlay.

![SubMiner Home with a show ready to resume, a Currently Watching row and suggestions from the library](/screenshots/home.png)

## Open Home

Finish [first-run setup](/installation#_3-launch-and-first-run-setup) first. Then:

- **Linux and Windows**: open SubMiner from your applications or Start menu.
- **macOS**: open `SubMiner.app` from `/Applications`.
- **Terminal (all platforms)**: run `subminer app`.

On Windows, the separate **SubMiner mpv** shortcut opens the player instead.

Opening a video directly or starting SubMiner from mpv skips Home. Closing Home leaves SubMiner in the tray. Choose **Open Home** there to bring it back.

| Tab          | What it does                                                                                                                          |
| ------------ | ------------------------------------------------------------------------------------------------------------------------------------- |
| **Home**     | Resume a show or pick something new. Click the SubMiner logo or name to return here.                                                  |
| **Library**  | Browse and search your [local folders](#build-a-local-library).                                                                       |
| **Jellyfin** | [Jellyfin Web](/jellyfin-integration#jellyfin-web-in-home) for your server. Appears once Jellyfin is set up.                          |
| **YouTube**  | [Browse YouTube](/youtube-integration#browse-youtube-in-subminer) and play videos in mpv.                                             |
| **Stats**    | The [immersion dashboard](/immersion-tracking#open-the-dashboard).                                                                    |
| **Settings** | [Edit your configuration](/configuration#settings). Unsaved edits survive switching tabs and are lost when you close Home.            |

Use **Open video** or **Paste URL** in the top right to play anything else.

## Pick up where you left off

These need [immersion tracking](/immersion-tracking), which is on by default.

- The top of Home shows the library show you watched last. **Resume** continues at the saved time. **Play** starts the next unwatched episode, even across seasons.
- **Currently Watching** lists your other shows in progress. Hover over a poster and press its play button to start right away, or select the poster for the episode list. Finished shows drop off.
- **Remove**, or **×** on a poster, hides a local show until you watch it again. **Undo** stays on screen for six seconds. Your files, history and progress are kept.
- **Start something new** suggests library titles you haven't watched. **Shuffle** picks another selection when there are more than fit in one row.

If you stop partway through a rewatch, Home resumes it and Stats keeps the episode marked as watched. [Stats sync](/sync) shares removals and Undo between computers.

Choose **Set up Jellyfin** to [connect your server](/jellyfin-integration#setup). Home then mixes Jellyfin progress, next episodes and suggestions with local titles, marked with the Jellyfin logo. These work even with immersion tracking off.

## Build a local library

1. Open **Library** and choose **Add folders**. Repeat for other drives.
2. Select a title to see its episodes. You can watch while lookups continue.
3. Use **Folders** to remove a location or turn off online lookups. Removing a folder keeps your files and watch history.

![SubMiner Library with posters for local shows, a search box and poster size buttons](/screenshots/home-library.png)

On a show's page, **Play** starts the first or next unwatched episode and **Resume** continues at the time shown. Watched episodes have a green check. Episodes in progress show a blue bar, and **Play from beginning** restarts them. Press **Esc** to go back.

Home checks your folders when it opens and picks up changes while it stays open. Use **Rescan** if a network folder misses a change. Scanning does not count as watching. Hidden files and symbolic links are skipped.

If a drive disconnects, its titles stay browsable and their episodes show **Offline**. Home checks again after a minute.

## Name files so they group correctly

Home groups seasons under one card. Pick a season or **Specials** above the episode list.

| Files                                                                | How Home reads them                                          |
| -------------------------------------------------------------------- | ------------------------------------------------------------ |
| `Show/Season 1/S01E01-Pilot.mkv`<br>`Show/Season 2/03.mkv`           | One show with two seasons                                    |
| `Show S02E03.mkv`                                                    | Works in a folder that holds several shows                   |
| `Show - 12.mkv`                                                      | Episode 12                                                   |
| `86 - 05.5.mkv`                                                      | A recap, listed under **Specials**                           |
| `Show (2023)/`                                                       | Keeps a remake apart from the original                       |
| `Your Name (2016).mkv`                                               | A film on its own card                                       |
| `Movie.mkv`                                                          | Uses the folder name as the title                            |
| `Movie-trailer.mkv`, `Movie-featurette.mkv`, `extras/`, `trailers/`  | Skipped                                                      |

<details>
<summary><b>Numbers, years and conflicting folders</b></summary>

- A trailing number is an episode in a folder named Shows, TV, Episodes or Series. In a Movies or Films folder it is part of the title, as in `Apollo 13.mkv` or `1917.mkv`. A movie NFO takes precedence.
- A year before a quality or episode marker counts as the release year, as in `Perfect.Blue.1997.1080p.mkv` or `Show.2023.S01E01.mkv`. Bare numbers stay in the title, as in `Bubblegum Crisis Tokyo 2040`.
- If a show has both `Season 2` and `Second Season` folders, the named release gets its own card so episode numbers don't mix. A season in `season.nfo` or in a filename such as `S03E01.mkv` takes precedence.
- Opening and ending clips are under **Opening & ending credits** in the season picker.

</details>

## Artwork, descriptions and episode titles

Local files come first. Home reads the artwork and NFO files Jellyfin uses:

- **Posters**: `poster.jpg`, `folder.png`, and season posters such as `season02-poster.jpg`. In a folder with several titles, name each poster after its video, such as `Movie (2023)-poster.jpg`.
- **Details**: `tvshow.nfo`, `movie.nfo`, `season.nfo`, and episode NFO files named after the video.
- **Episode titles**: the episode's NFO, then the filename, as in `Show - S01E01 - Pilot [1080p].mkv`. Placeholders such as `TBA` count as missing. Hover over an episode to see its full path.

Home looks up whatever is missing on AniList and [TMDB](/configuration#tmdb) and shares the results with Stats. If a match is uncertain, it keeps the episode number. Failed poster and season requests are retried after 15 minutes, and unmatched titles after a week.

To keep indexing local, open **Library → Folders** and turn off **Look up artwork, descriptions and episode titles** before adding folders. [Privacy](/privacy) explains what gets sent.

<details>
<summary><b>How Home matches difficult episode titles</b></summary>

- If TMDB puts several seasons under season 1, Home can use the overall number in a filename such as `S02E02 - 014 - TBA.mkv`. Numbering must be consistent across the season, and at least one local title must confirm the match. All known titles must agree with TMDB.
- When releases overlap, Home can fill in a title if a locally named copy of that episode agrees with TMDB.
- For standalone anime arcs under **Specials**, Home checks the arc name, episode count and numbering together.
- For conflicting releases and extra episodes, Home also checks untitled MKVs for an embedded title. These come from the file and may differ from broadcast titles.
- If a new episode makes an automatic match unreliable, Home drops the unconfirmed titles and keeps your manual links.

</details>

## Fix a wrong match

These changes survive rescans and restarts. Searches contact the selected service even when automatic lookups are off.

### Wrong show, poster or description

1. Open the title and choose **Link metadata**, or **Change** if it already has a match.
2. Pick AniList or TMDB and search by title or ID. Use `#123` for AniList, and `tv/123` or `movie/123` for TMDB.
3. Select the right result. Stats uses the same choice.

With season 1 selected, this sets the match for the series. Select a later season first to correct only that season. **Use automatic match** clears the override.

An AniList ID in `tvshow.nfo` also sets the match. For a single season, put a `tvshow.nfo` with that season's ID beside its videos in the season folder.

### Wrong or missing episode titles

1. Select the season and choose **Link episode titles** or **Titles · TMDB**.
2. Set **TMDB season**, using 0 for Specials. If your episode 1 is TMDB's episode 13, enter 13 in **Local episode 1 starts at**.
3. Search for the series by name or `tv/123`, then select the result.

This leaves the show's AniList or TMDB link alone. **Use automatic match** in this dialog clears it.
