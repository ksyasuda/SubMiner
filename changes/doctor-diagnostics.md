type: fixed
area: launcher

- `subminer doctor` and playback now use the same mpv executable, including configured and environment paths. Doctor tests the mpv connection, explains when an offline socket is normal, checks FFprobe alongside FFmpeg and skips Unix picker warnings on Windows.
