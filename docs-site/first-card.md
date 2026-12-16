---
title: Make your first Anki card from Japanese subtitles
description: Connect Yomitan to AnkiConnect, set up the Lapis note type, and check the definition, sentence audio, and screenshot on your first card.
---

# Mine your first word

Turn one Japanese subtitle into an Anki card with a definition, sentence, audio clip, and screenshot. This walkthrough uses SubMiner's bundled Yomitan and the Lapis note type. If you already use Hachidori, follow the [Hachidori setup](#using-hachidori) below.

## 1. Get ready to watch

1. [Install mpv and SubMiner](/installation) and open first-run setup. SubMiner's bundled Yomitan has a separate dictionary collection from your browser.
2. Choose **Jitendex** for definitions with examples, **JMdict** for concise definitions, or both. Leave **Jiten** checked for frequency ranks. Click **Install selected**. If you already have a [dictionary ZIP](/dictionaries#install-and-check-dictionaries), choose **Import ZIP**.
3. Look for **Verified**. That means SubMiner found a definition for a sample word. If a download failed, choose **Retry** next to that dictionary.
4. Under **Optional setup**, choose **Download FFmpeg** if FFmpeg is missing so your card can include audio and a screenshot. Install the `subminer` command if you want to use the terminal example below. Leave setup open while you connect Anki in steps 2 and 3, then click **Finish setup**.

## 2. Prepare Anki

1. Install [Anki Desktop](https://apps.ankiweb.net/). In **Tools → Add-ons → Get Add-ons**, enter `2055492159` for [AnkiConnect](https://ankiweb.net/shared/info/2055492159). Restart Anki and leave it running.
2. Download the example deck from [Lapis releases](https://github.com/donkuri/lapis/releases/latest) and import it in Anki with **File → Import**. This adds the Lapis note type. Skip this step if you already have it.
3. Choose or create a deck for your words. The **deck** is where you study them. The **note type** determines which fields each note has and how Anki displays them.

## 3. Connect Yomitan to your deck

Check the [Anki setup options for your version](/anki-integration#prerequisites). If you already connected your deck and mapped the Lapis fields, [add a word](#_4-add-a-word). Otherwise, follow the manual steps below.

### Manual Yomitan setup

Open SubMiner's dictionary settings with `Alt+Shift+Y`. Under **Anki**, turn on **Enable Anki integration**. SubMiner sets the server address for you.

Open **Configure Anki flashcards…**. On the **Expression** tab, select your **Deck** and set **Model** to **Lapis**. The screenshot shows the initial field values for a test deck named E2E. Choose your own deck, then adjust the fields as described below.

![Yomitan Anki Cards window with the Expression tab selected, the Lapis model, and separate fields for word and sentence audio](/screenshots/yomitan-anki.png)

| Field                            | Value in Yomitan                                   |
| -------------------------------- | -------------------------------------------------- |
| Expression                       | `{expression}`                                     |
| ExpressionReading                | `{reading}`                                        |
| ExpressionFurigana               | `{furigana-plain}`                                 |
| Glossary                         | `{glossary}`                                       |
| ExpressionAudio                  | `{audio}` for dictionary pronunciation             |
| Sentence                         | `{sentence}`. SubMiner fills in the subtitle line. |
| SentenceAudio, Picture, MiscInfo | Leave blank for SubMiner to fill.                  |

Clear any automatic `{sentence-furigana}` value in **SentenceFurigana** so a later sentence edit cannot leave an outdated reading. See the [Lapis setup guide](https://github.com/donkuri/lapis) for additional fields. For a different note type, check [SubMiner's field mapping](/anki-integration#field-mapping).

### Using Hachidori

If you [selected Hachidori](/dictionaries#hachidori-setup), skip the Yomitan steps. Import a term dictionary in Hachidori or link a dictionary host. Set your deck in SubMiner's **Mining & Anki** settings. With Anki running, open Hachidori settings and check the first Anki template. Choose your note type if several match. Keep the [SubMiner proxy](/anki-integration#hachidori-settings-from-subminer) enabled for media.

## 4. Add a word

Open a video with Japanese text subtitles. Replace the example path with your own file.

```bash
subminer "episode 01.mkv"
```

On Windows you can drag the video onto the **SubMiner mpv** shortcut. If you have a separate SRT file, drop it onto the overlay. Press `J` to cycle tracks until you see Japanese.

Hover a word and hold your scan modifier (try `Shift`) if needed. In Yomitan, click the **+** for the Expression format next to the definition you want. In Hachidori, use the popup's Anki action.

![A dictionary lookup over Japanese subtitles in the SubMiner overlay](/screenshots/yomitan-lookup.png)

## 5. Check the result

In Anki, open **Browse**, search for `added:1`, and preview the new card. Read the definition, play the sentence audio, and check that the picture matches the scene. The exact layout depends on your note type.

![Example card for 慎む showing the word, sentence, audio buttons, screenshot, and definitions](/screenshots/first-card.png)

| If you see…                | Check…                                                                                                                               |
| -------------------------- | ------------------------------------------------------------------------------------------------------------------------------------ |
| No Japanese text           | [Subtitle tracks and formats](/subtitles). Burned-in text is part of the video.                                                      |
| No popup                   | Your scan modifier and an enabled term dictionary in the active backend.                                                             |
| No Add button or no models | Anki is open, AnkiConnect is installed, and Anki integration is enabled in the bundled dictionary. Try a word you haven't added yet. |
| A note with missing media  | [FFmpeg](/troubleshooting#ffmpeg-not-found), the [proxy](/anki-integration#proxy-troubleshooting), and the exact field names.        |

Next, try [keyboard-only mining](/mpv-yomitan#look-up-a-word-with-the-keyboard) or [mine a whole sentence](/mining-workflow#mine-a-sentence-card).
