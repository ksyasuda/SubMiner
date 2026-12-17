type: fixed
area: stats

- Stats keeps automatic known-word totals and removes individual checks in schema 29. The CLI shows migration progress and continues playback with a warning if maintenance fails. Desktop cleanup resumes after playback ends.
- Scheduled database compaction now respects the configured interval across restarts and runs in the background when enough space can be reclaimed. Playback, library edits and shutdown can interrupt cleanup. Stats buffers activity while the database is busy. Recovery skips damaged entries and restores valid sessions. Stats recalculates trends in the background after upgrading older history or changing timezones. Monthly totals survive daily pruning, and sync avoids recounting sessions that expire after this upgrade. Episodes identified after playback retain their series vocabulary and card totals, and sync fills in missing library links without replacing manual assignments.
