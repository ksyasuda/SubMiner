<!-- read_when: tracing text, timing, cached annotations, generation or synchronization -->

# Subtitle pipeline

Status: active
Last verified: 2026-12-15
Owner: Kyle Yasuda
Read when: tracing text, timing, cached annotations, generation or synchronization

## From mpv to a mined sentence

```mermaid
flowchart LR
  Live["mpv sub-text"] --> Filter["Primary filter"]
  Source["Track or sidecar"] --> Parse["Cue parser"]
  Parse --> Filter
  Filter --> Resolve["Resolve active cue"]
  Resolve --> Controller["Processing controller"]
  Parse --> Secondary["Secondary track controller"]
  Controller --> Render["Overlay and WebSockets"]
  Controller --> Cache["Token cache"]
  Cache --> Controller
  Resolve --> Timing["Timing tracker"]
  Timing --> Mine["Mining context"]
  Secondary --> Mine
```

1. [Playback](../../src/main/assemblies/playback.ts) selects a source and parses
   it with [the cue parser](../../src/core/services/subtitle-cue-parser.ts).
   A readable external track can be a local file or a remote subtitle URL.
   Embedded text extraction needs an on-disk container. The selection modal
   uses [validated mpv tracks](../../src/main/runtime/subtitle-selection.ts).
2. Apply the same [primary filter](../../src/shared/subtitle-text-filter.ts)
   to live text in [mpv protocol](../../src/core/services/mpv-protocol.ts)
   and parsed primary cues in playback. Config changes re-read live text and
   invalidate the parse key. Secondary parsing has its own path.
3. [Resolve primary text](../../src/main/runtime/primary-subtitle-text.ts) on
   the subtitle clock, accounting for delay. Preserve unmatched overlapping
   lines. The timing tracker and immersion recorder reconcile samples with
   parsed cues so [mining](./mining-lifecycle.md) captures the displayed text.
4. The [controller](../../src/core/services/subtitle-processing-controller.ts)
   displays plain live text while tokenization runs. It drops stale results.
   The selected [dictionary backend](./dictionary-backends.md) supplies parsing.
   Check the [golden corpus](../../src/core/services/tokenizer/golden-corpus.test.ts)
   for token merging and annotation behavior.
5. [Prefetch](../../src/core/services/subtitle-prefetch.ts) prioritizes nearby
   cues and continues warming the file. An LRU limits memory. A seek changes
   priority while a cache invalidation changes the generation. A late result
   can still be useful after a seek but must never repopulate an invalidated
   generation. See [priming](./subtitle-overlay-priming.md) for manual show,
   autoplay, prefetch pauses and first paint.

## Generating a track

The CLI and [overlay runtime](../../src/main/runtime/subtitle-generation-runtime.ts)
share [Whisper services](../../src/core/services/subtitle-generation.ts) for
local transcription, model downloads and progress. Shared configuration, model
catalog and IPC types live in `src/shared/subtitle-generation*.ts`. The runtime
validates picker requests, keeps session choices and honors external model paths.
Bounded NVIDIA and Whisper CUDA probes are cached by executable path for 30 seconds.
Recommendations leave selection and transcription arguments unchanged.

- Dialogue mode retains Silero-detected speech and other audible passages, omits
  confident silence and restores original timestamps after independent decoding.
  [Reference selection](../../src/core/services/subtitle-generation-reference.ts)
  excludes signs, songs and forced references. Snapshot the matching media and
  delays. Timing hints guide cuts with or without VAD while Whisper owns timestamps.
- Only load results into the original media. Jellyfin reads the original stream
  via `toJellyfinOriginalStreamUrl`, cleans earlier outputs where possible and
  writes a uniquely named SRT. With transcoding, use Jellyfin's audio index and
  external references because mpv indices describe the transcode. Redact URL
  tokens from process errors.

## Synchronizing an existing track

[Subsync](../../src/core/services/subsync.ts) separates context, files, candidates,
automatic and manual workflows. The format-preserving parser in `src/subsync/`
handles SRT, VTT and ASS and filters signs, songs and karaoke for alignment.

- Automatic selection evaluates tracks and sidecars. Skip signs and songs tagged
  on embedded tracks. Verify local references against audio. Prefer Silero with
  an FFmpeg voice-band fallback. Batch embedded demuxing and seek to parallel
  audio windows for external-only references.
- [Alignment](../../src/subsync/alass-align.ts) scores single shifts, frame rate
  ratios, Viterbi piecewise and broadcast multi-piece candidates. A reusable
  [worker](../../src/subsync/align-worker.ts) runs scoring with a main-thread
  fallback. Confident results apply automatically. Otherwise the guided modal
  offers file selection, built-in alignment, external alass or ffsubsync, sign
  and split controls, and manual offsets.
- `runWithMediaChangeAbort` cancels subprocesses and the alignment worker when
  mpv's path changes, freeing the global lock. In-place edits keep a one-time
  `.orig` backup. Retimed embedded or remote tracks stay in temporary directories
  while mpv lists them. Clean unused directories on subsequent runs and exit,
  and sweep crashed sessions older than a day once per process.

See [verification](../workflow/verification.md#cheap-first-lane-selection) for
the narrower subtitle sync suite. For sidebar refreshes see [IPC state](./ipc-contracts.md#sidebar-state).

## Live Cue Delivery

- Primary live text first resolves recovered canonical ASS animations. Otherwise, when
  every live mpv line matches an active parsed cue, it uses the parsed cue text so exact
  full-span style layers appear once instead of repeating for fill, border, blur, shadow,
  or equivalent whitespace variants. Any unmatched live line keeps the complete live
  stack, preserving dialogue or signs that overlap a lyric.
- A tokenization cache miss emits the plain cue synchronously. Tokenization remains serialized so
  live work does not contend for parser state.
- The initial `time-pos`, explicit renderer seeks, and later seek-like jumps reprocess mpv's
  current raw `sub-text` after the new playback time is stored. Explicit intent matters because
  adjacent subtitle jumps can be shorter than the general seek-distance threshold. This corrects
  ASS cleanup when mpv delivered the destination subtitle before the destination timestamp.
- Renderer `sub-seek` commands use the active parsed cue list when available. Simultaneous cues
  share one boundary, overlapping lyrics advance from the latest active boundary, and mpv's native
  command remains the fallback when no parsed destination exists. This prevents generated karaoke
  frames from consuming next/previous subtitle presses.
- Subtitle sidebar selections seek past the preceding sanitized cue's overlapping exit span when
  the selected cue has enough time remaining. This keeps direct row selection on the requested
  karaoke line while clamping the seek inside that cue.
- If startup paints raw text before embedded ASS parsing finishes, parsed cue arrival may replace
  that provisional line. The one-prime-per-media guard still suppresses identical repeats.
- If a newer cue arrives while an older line is still tokenizing, the newer plain cue or empty
  clear payload is emitted immediately. The older tokenization result is dropped before it can
  replace the current cue.
- The current cue upgrades in place when its tokens and annotations are ready. This can reflow text
  or character images, but cue visibility does not wait for that work.

## Secondary Subtitle Flow

- `secondary-sub-text` remains the immediate fallback, so unreadable subtitle sources, remote URLs,
  and still-extracting embedded tracks appear without waiting for file resolution. Embedded-track
  extraction runs for local and network-mounted files alike (demuxing reads the whole container,
  which can take several seconds on a network mount). Remote media URLs skip it,
  having no on-disk container to demux.
- The live fallback also suppresses per-glyph typesetting walls: when many simultaneous
  one-glyph lines are present (generated karaoke lettering flattened into live text), those
  lines and their short syllable companions are dropped while concurrent dialogue lines stay.
  This keeps the overlay clean while extraction is still in flight and for sources that never
  produce parsed cues.
- Parsed secondary text and the live fallback remove exact repeated lines at any length. A
  flattened-line identity also removes long dialogue/sign repetitions that differ only in
  whitespace or terminal punctuation, while distinct simultaneous short lines remain separate.
- `secondary-subtitle-track.ts` resolves `secondary-sid` against mpv's track list. External tracks
  are read directly. Supported embedded text tracks are extracted through the same ffmpeg-backed
  source resolver used by primary subtitle prefetching.
- The selected source is parsed with `parseSubtitleCues()`, including metadata-aware ASS duplicate
  and animation collapse. Playback `time-pos` selects the active parsed cue after applying
  `secondary-sub-delay`.
- Fragment reconstruction marks tall multi-row positioned parts as a grid only when they read
  like tiling: a couple of texts repeated across many fragments, the same text re-shown at one
  spot over time (countdown/animation frames), or scattered single glyphs. Secondary text omits
  those grids instead of flattening a translated table or schedule into one synthetic line.
  Wrapped lyric rows, CC-style dialogue blocks, and reconstructed single-line karaoke remain
  eligible for display.
- The resolved text is stored in `mpvClient.currentSecondarySubText` before it is broadcast. The
  overlay, mining, timing tracker, and immersion statistics therefore consume the same secondary
  text when a readable source is available.
- Simultaneous parsed cues use whitespace-insensitive identity, so ASS layers that vary only
  between ordinary, hard, or ideographic spaces appear once.
- Simultaneous ASS lines are flattened in top-to-bottom positioned order, falling back to their
  authored source order when no usable position exists.
- Half-size kana positioned directly above a same-timed kanji caption is treated as ASS
  furigana. The parser omits it from published cues but retains hidden matching metadata so
  mpv's raw live text can be reconciled without displaying or mining the reading. The
  timing tracker (clipboard copy, recent-line mining) and immersion recorders run the same
  reconciliation on the `sub-start`/`sub-end` sample, so they record what the overlay shows.
- Broadcast-caption rows that spell one utterance across several same-timed positioned events
  (same style, layer, and vertical band, stacked at most two text rows apart) are joined into
  one cue with a single line break, so `preserveLineBreaks` treats them like an authored `\N`,
  and the recorders above see the whole sentence. A row continues the one above it when that row
  is a bare speaker label, ends without terminal punctuation, or leaves a ≪…≫ / ⸨…⸩ span open. A
  lower row that opens its own label or span always starts a new cue, which keeps two speakers
  sharing the screen on separate lines. The pass runs only on scripts that read as broadcast
  captions (a meaningful share of events carry speaker labels or ≪…≫ / ⸨…⸩ spans) and only on
  rows containing Japanese, because fansub typesetting stacks positioned rows for signs, chat
  bubbles, and headlines where that punctuation convention does not hold.
- Fragment-only ASS karaoke is reconstructed per style before publication. Explicit spaces
  survive concatenation. Latin fragment typesetting with no literal spaces also recovers word
  boundaries represented only by materially larger horizontal `\pos` or `\move` gaps within that
  line. Unpositioned fragments stay compact instead of gaining guessed spaces between syllables.
  Short runs qualify only when overlapping positioned events also show changing overrides or
  repeated layer copies. An English or romaji style name alone never turns ordinary dialogue into
  a lyric.
- Recovered canonical ASS text remains active for the generated animation envelope. For
  reconstructed lyric styles, the longest-lived active line wins over brief entrance and exit
  fragments from the same style.
- Media and `secondary-sid` changes clear the previous parsed state before refreshing the source.
  Track-list changes refresh without discarding an unchanged source. Observed
  `secondary-sub-delay` changes retime the active parsed cue without rereading the file. If loading,
  extraction, or parsing fails, the controller returns to live mpv text and the renderer's
  conservative short stack heuristic remains the final display fallback.

## Emitted State

- `emitSubtitle(payload)` maps to `emitSubtitlePayload(payload)`. Overlay windows and annotation
  websocket listeners receive both the immediate plain cue and its later annotation upgrade.
- The basic subtitle websocket receives the immediate plain cue only. Because its serialized
  payload discards annotations, the later upgrade would be an identical duplicate and is skipped
  when text and cue timing match.
- Secondary priming reads mpv `secondary-sub-text` and routes it through the secondary track
  controller. A parsed active cue replaces the live text when the selected source is readable.
- If secondary `requestProperty` fails, the primary flow stays complete and only a debug line is
  written.
