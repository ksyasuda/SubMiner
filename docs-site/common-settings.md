---
title: Common subtitle, dictionary, and Anki settings
description: Copy short config examples to show a translation on hover, pause only during lookups, or review audio timing before saving a card.
---

# Common settings

Open **Settings** from the tray or run `subminer settings`. If you prefer editing [config.jsonc](/configuration#configuration-file), merge the keys below into the existing sections. Keep one copy of each section. The [configuration reference](/configuration) lists defaults and restart requirements.

## Show a translation only when needed

For local videos and Jellyfin, load an English track when one exists and reveal it on hover.

In **Settings → Behavior → Subtitle Behavior**, turn on **Auto Load Secondary Sub**, set **Secondary Sub Languages** to `en, eng`, and set **Default Mode** to `hover`. Or in `config.jsonc`:

```jsonc
{
  "secondarySub": {
    "autoLoadSecondarySub": true,
    "secondarySubLanguages": ["en", "eng"],
    "defaultMode": "hover",
  },
}
```

Press `Ctrl/Cmd+Shift+V` to cycle display modes. [YouTube uses its own track picker](/youtube-integration#secondary-subtitle-languages).

## Pause only when a dictionary opens

Keep playback going while the pointer crosses a subtitle. Pause when a lookup opens.

In **Settings → Behavior → Playback Behavior**, turn off **Auto Pause Video On Hover** and leave **Auto Pause Video On Yomitan Popup** on. Or in `config.jsonc`:

```jsonc
{
  "subtitleStyle": {
    "autoPauseVideoOnHover": false,
    "autoPauseVideoOnYomitanPopup": true,
  },
}
```

For [keyboard-only mining](/shortcuts#keyboard-only-mining), you can also enable `subtitleStyle.autoPauseVideoOnKeyboardMode` in the same section.

## Check timing before saving

Open the [guided sync picker](/subtitle-sync) every time and save a separate retimed subtitle file. Turn on [media review](/anki-integration#review-media-timing) to adjust card clips before creation.

In Settings, set **Integrations → Subtitle Sync** (`mode: manual`, `replace: false`) and turn on **Mining & Anki → Media Capture → Review Timing**. Or in `config.jsonc`:

```jsonc
{
  "subsync": { "mode": "manual", "replace": false },
  "ankiConnect": { "media": { "reviewTiming": true } },
}
```

## More examples

- [Highlight words from an Anki deck](/subtitle-annotations#known-words)
- [Set up a gamepad](/controller)
- [Reduce background network activity](/privacy#reduce-background-activity)
