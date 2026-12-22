---
title: Make your first Anki card from Japanese subtitles
description: Connect Yomitan to AnkiConnect, map your note type's fields, and check the definition, sentence audio, and screenshot on your first card.
---

# Your first card

Turn one Japanese subtitle into an Anki card with a definition, sentence, audio clip, and screenshot. **You can use your own Anki note type.** Lapis is an optional example.

This walkthrough uses SubMiner's bundled Yomitan. If you use Hachidori, follow the [Hachidori setup](#using-hachidori) after preparing Anki.

::: tip Before you start
Finish [Installation](/installation) first, including installing a term dictionary (**Jitendex**, **JMdict**, or both) with **Verified** lookups and downloading FFmpeg in first-run setup so cards can include audio and screenshots.
:::

## 1. Prepare Anki {#_2-prepare-anki}

1. Install [Anki Desktop](https://apps.ankiweb.net/). In **Tools → Add-ons → Get Add-ons**, enter `2055492159` for [AnkiConnect](https://ankiweb.net/shared/info/2055492159). Restart Anki and leave it running.
2. Choose or create a **deck** for your words. Pick a **note type** with fields for the information you want on each card, such as the word, definition, sentence, audio, and picture.

If you're starting from scratch, you can download the example deck from [Lapis releases](https://github.com/donkuri/lapis/releases/latest) and import it in Anki with **File → Import**. This adds the Lapis note type, which you can use in any deck.

## 2. Connect Yomitan to your deck {#_3-connect-yomitan-to-your-deck}

Choose **Set up Anki** in first-run setup or **Settings → Mining & Anki**. Pick your deck and note type, review the field mappings, then click **Test setup** and **Apply**. The [Anki Setup Assistant guide](/anki-integration#anki-setup-assistant) explains each step. When it's done, [add a word](#_4-add-a-word).

To map the fields yourself, follow the manual steps below.

### Manual Yomitan setup

Open SubMiner's dictionary settings with `Alt+Shift+Y`. Under **Anki**, turn on **Enable Anki integration**. SubMiner sets the server address for you.

Open **Configure Anki flashcards…**. On the **Expression** tab, select your **Deck** and set **Model** to your note type. The screenshot uses the E2E test deck and Lapis as an example.

![Yomitan Anki Cards window with the Expression tab selected, the Lapis model, and separate fields for word and sentence audio](/screenshots/yomitan-anki.png)

Match the fields on your note type to the values below. Skip any fields you don't use.

| Card content       | Value in Yomitan                  | Example Lapis field |
| ------------------ | --------------------------------- | ------------------- |
| Word               | `{expression}`                    | Expression          |
| Reading            | `{reading}`                       | ExpressionReading   |
| Word with furigana | `{furigana-plain}`                | ExpressionFurigana  |
| Definition         | `{glossary}`                      | Glossary            |
| Word pronunciation | `{audio}`                         | ExpressionAudio     |
| Subtitle line      | `{sentence}`                      | Sentence            |
| Sentence audio     | Leave blank for SubMiner to fill. | SentenceAudio       |
| Screenshot         | Leave blank for SubMiner to fill. | Picture             |
| Metadata           | Leave blank for SubMiner to fill. | MiscInfo            |

If your field names differ, update [SubMiner's field mapping](/anki-integration#field-mapping) to match. For example, if your screenshot field is called **Image**, set `ankiConnect.fields.image` to `"Image"`. Keep word pronunciation and sentence audio in separate fields.

**Using Lapis?** Clear any automatic `{sentence-furigana}` value in **SentenceFurigana** so a later sentence edit cannot leave an outdated reading. See the [Lapis setup guide](https://github.com/donkuri/lapis) for additional fields.

### Using Hachidori

If you [selected Hachidori](/dictionaries#hachidori-setup), skip the Yomitan steps. Import a term dictionary in Hachidori or link a dictionary host. Set your deck in SubMiner's **Mining & Anki** settings. With Anki running, open Hachidori settings and check the first Anki template. Choose your note type if several match. Keep the [SubMiner proxy](/anki-integration#hachidori-settings-from-subminer) enabled for media.

## 3. Add a word {#_4-add-a-word}

Open a video with Japanese text subtitles. Replace the example path with your own file.

```bash
subminer "episode 01.mkv"
```

On Windows you can drag the video onto the **SubMiner mpv** shortcut. If you have a separate SRT file, drop it onto the overlay. Press `J` to cycle tracks until you see Japanese.

Hold `Shift` and hover over a word (or just hover if you turned off Yomitan's scan modifier). In Yomitan, click the **+** for the Expression format next to the definition you want. In Hachidori, use the popup's Anki action.

![A dictionary lookup over Japanese subtitles in the SubMiner overlay](/screenshots/yomitan-lookup.png)

## 4. Check the result

In Anki, open **Browse**, search for `added:1`, and preview the new card. Read the definition, play the sentence audio, and check that the picture matches the scene. The exact layout depends on your note type.

![Example card for 慎む showing the word, sentence, audio buttons, screenshot, and definitions](/screenshots/first-card.png)

| If you see…                | Check…                                                                                                                               |
| -------------------------- | ------------------------------------------------------------------------------------------------------------------------------------ |
| No Japanese text           | [Subtitle tracks and formats](/subtitles). Burned-in text is part of the video.                                                      |
| No popup                   | Your scan modifier and an enabled term dictionary in the active backend.                                                             |
| No Add button or no models | Anki is open, AnkiConnect is installed, and Anki integration is enabled in the bundled dictionary. Try a word you haven't added yet. |
| A note with missing media  | [FFmpeg](/troubleshooting#ffmpeg-not-found), the [proxy](/anki-integration#proxy-troubleshooting), and the exact field names.        |

Next, try [keyboard-only mining](/mpv-yomitan#look-up-a-word-with-the-keyboard) or [mine a whole sentence](/mining-workflow#mine-a-sentence-card).
