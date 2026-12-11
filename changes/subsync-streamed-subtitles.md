type: fixed
area: subsync

- Subtitle sync now works with subtitles streamed alongside a URL, such as yt-dlp's subtitle tracks, instead of failing with "Subtitle file not found". Downloads send the stream's Referer and User-Agent, so hosts that require them no longer fail with a 404.
