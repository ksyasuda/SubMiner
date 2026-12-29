type: fixed
area: stats

- Fixed the known-word percentage. Sessions, titles, episodes, Overview, and Vocabulary now all use one definition: particles, grammar, names, and hidden words are left out, and a word is known only when the subtitle overlay would color it as known, including its reading and your match mode.
- Playing a show again now also fixes its older sessions: names found in its character dictionary no longer count as ordinary words there.
- Titles and episodes now show both percentages: known unique words, and known words out of all words seen.
- Overview's Known Words tile now shows the share of all words seen that you know, with your number of known words below it. It used to show the share of different words, which stays low because most of them only come up a few times.
- Word totals now leave out the same particles, grammar, names, and hidden words on every page: sessions, titles, episodes, Trends, and Overview. Most drop to about half, words per minute drops to match, and lookups per 100 words go up. Sessions that expired under a retention limit keep their old, higher counts in totals.
- Fixed common words such as 声 missing from Vocabulary when they were first seen as part of another word.
- Fixed inflected words such as 食べた not being colored as known when the card is written in kana.
- The stats database upgrades to schema 31. Update SubMiner on every machine before syncing.
