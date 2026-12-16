---
title: Japanese dictionaries for Yomitan and Hachidori
description: Install Jitendex or JMdict, add frequency and pitch accent dictionaries, switch lookup backends, or link a shared Hachidori dictionary host.
---

# Dictionary setup

Press `Alt+Shift+Y` to open the dictionary that SubMiner is using. Start with a **term dictionary** so the popup can show definitions. Your browser and SubMiner have separate settings and dictionaries.

## Install and check dictionaries

For English definitions, choose **Jitendex** for examples and usage notes, **JMdict** for shorter entries, or both. A fresh setup selects Jitendex and **Jiten** frequency ranks. To use only JMdict, check it and clear the other boxes. Click **Install selected** to download your choices into Yomitan or Hachidori.

You can also add **JMnedict** for proper names or choose the kanji and grammar options available for your backend. To return later, open **SubMiner Settings → Integrations → Dictionary Lookup → Open dictionary setup**.

- **Finish setup** requires an enabled term dictionary in the bundled profile. If only frequency ranks installed, install Jitendex or JMdict, or import a term dictionary. During an import you can still open SubMiner Settings. Other setup actions wait until the library check finishes.
- Use **Import ZIP** to choose a local Yomitan-format archive. Leave it compressed.
- Setup enables new imports in the active profile and skips installed recommendations, including dated editions. Use **Enable dictionary** for a disabled dictionary. For updates, ordering and profiles, open the backend's own settings.
- When setup is ready, **Recommended dictionaries** collapses. Expand it to add more dictionaries. If a download fails, the list stays open so you can **Retry** that item. Successful imports stay installed.
- If a dictionary shows **Incomplete**, open dictionary settings and remove that incomplete entry. Return to setup, choose **Refresh status**, then retry the import.
- If you switch Yomitan profiles during a lookup, choose **Refresh status** to check the new profile. If setup cannot check the library after an import, refresh before retrying.
- **Refresh status** checks for a definition of 食べる, 日本 or 猫 in the active profile. **Verified** means a lookup returned a definition. A names-only or specialized dictionary may miss all three. You can still finish setup with it.

SubMiner leaves external read-only Yomitan profiles alone. Manage those dictionaries in the original profile.

## Which dictionaries to install

| Goal                              | What to add                                                                                                                    |
| --------------------------------- | ------------------------------------------------------------------------------------------------------------------------------ |
| Look up Japanese words in English | [Jitendex](https://jitendex.org/) for examples or [JMdict](https://github.com/yomidevs/jmdict-yomitan) for short definitions. |
| See how common a word is          | A frequency list such as JPDB or Jiten adds ranks. See [frequency highlighting](/subtitle-annotations#frequency-highlighting). |
| Check a word's pitch              | A compatible pitch accent dictionary adds pronunciation patterns to entries.                                                   |
| Recognize names from a show       | [Generate a character dictionary](/character-dictionary) for that series.                                                      |

Frequency and pitch dictionaries supplement definitions. If setup shows an installed dictionary but a common word such as 食べる has no definition, check that a term dictionary is enabled.

## Yomitan setup

Yomitan is the default backend. If you haven't installed a dictionary yet, complete [first-run setup](/installation#_3-launch-and-first-run-setup) or open Yomitan settings any time with `Alt+Shift+Y` (or `subminer app --yomitan`).

1. Open **Dictionaries → Get recommended dictionaries** and choose Japanese, or open **Configure installed and enabled dictionaries** to import a Yomitan-format ZIP (keep the ZIP compressed).
2. Confirm your term dictionary is enabled in the active profile. If you opened Yomitan from setup, return to setup so SubMiner can check installed dictionaries and verify a lookup automatically (or click **Refresh status**).
3. By default, hold `Shift` while hovering a word to scan. You can change or disable the scan modifier under **Scanning**.

To create cards, [enable Anki and select a note type](/first-card#_3-connect-yomitan-to-your-deck). For a lookup-only walkthrough, see [How to use Yomitan with mpv](/mpv-yomitan).

## Hachidori setup

[Hachidori](https://github.com/bee-san/hachidori) is an alternative lookup backend. Set `dictionaryBackend` to `"hachidori"` in settings or `config.jsonc`, then restart SubMiner. Set it back to `"yomitan"` and restart to switch back.

Use **Install selected** in setup or choose **Open Hachidori Settings** to manage dictionaries yourself. Returning to setup checks the library again.

Open Hachidori settings with `Alt+Shift+Y`, the tray's **Open Hachidori Settings**, or `subminer app --hachidori`. Import dictionary ZIPs or use Hachidori's recommended dictionary installer, then set up its Anki template (SubMiner [fills in what it can](/anki-integration#hachidori-settings-from-subminer)). Yomitan and Hachidori keep separate dictionaries and settings. Yomitan profiles, custom Handlebars templates, and `yomitan.externalProfilePath` do not carry over. Subtitle annotations and lookups wait while Hachidori imports a dictionary, so large imports pause them until the import finishes.

Hachidori uses SubMiner's subtitle scanning, popup pause, controller commands, character dictionaries, and Anki media. Keep the [Anki proxy](/anki-integration#proxy-mode-setup-yomitan-texthooker) on for screenshots and sentence audio. Hachidori's own screen recorder and screenshot capture are off inside SubMiner. `startupWarmups.yomitanExtension` and `subtitleStyle.autoPauseVideoOnYomitanPopup` apply to whichever backend is selected.

### Switching backends

- First-run setup asks for dictionaries the first time you switch to a backend. Switching back to a backend that already finished setup skips it.
- Until you restart, SubMiner keeps running the backend it started with. The launcher waits for that backend before playback and logs a restart reminder.
- `--yomitan` and `--hachidori` both work whichever backend is selected. Opening settings does not switch backends.
- When `yomitan.externalProfilePath` is set, `--yomitan` is disabled to keep the external profile read-only. Hachidori settings still open.

### External dictionary host

In first-run setup, choose **Dictionary source → Use an external dictionary host → Link host**. Turn on sharing in the other Hachidori app or browser, or start a compatible Docker host, then enter its sharing address, for example `127.0.0.1:8771` or `ws://host:8771/link`. Use the WebSocket sharing port. The management page and HTTP API use different ports.

| Host     | Must be running                             |
| -------- | ------------------------------------------- |
| Browser  | The browser, the Hachidori extension, relay |
| Electron | The host app and any relay it needs         |
| Docker   | The container only                          |

Setup checks the connection and the host's dictionaries before **Finish** unlocks. While linked, installing, importing a ZIP or enabling a dictionary changes the shared library for everyone. Confirm the host name and address only if you have permission. If the host is offline or lacks upload support, reconnect or manage dictionaries directly on the host, then refresh. The link survives restarts. **Unlink and use local dictionaries** goes back to local.

While linked, dictionaries and dictionary settings come from the host. Anki templates, pronunciation sources, custom buttons, and SubMiner's audio and image processing stay local. Frequency annotations use ranks returned with dictionary entries, and SubMiner asks the host for missing ones. Words with no matching definition entry may stay unranked even if a frequency dictionary lists them.

SubMiner sends [character dictionaries](/character-dictionary) to the linked host over the link and replaces the previous one once the import succeeds, retrying while the host is busy. The host needs Hachidori 0.2.3 or later, or a current Docker host. With an older host, sync reports where the merged ZIP is so you can import it from that host's Hachidori settings.
