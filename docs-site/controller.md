---
title: Use a controller for Japanese lookups and Anki mining
description: Connect a gamepad, remap buttons and stick directions, and use combos to navigate subtitles, select definitions, and mine cards.
---

# Controller setup

Use a gamepad to look up words and mine cards. For keyboard controls, see [Keyboard shortcuts](/shortcuts).

1. Enable controller support under **Settings → Input → Controller** (or set `controller.enabled` to `true` in `config.jsonc`).
2. Connect a controller and press a button. SubMiner uses the first one it sees and announces it through [`ankiConnect.behavior.notificationType`](/configuration#ankiconnect).
3. Press `Y` on the controller to turn on keyboard-only mode. Most controller actions only work in this mode.
4. Move between words with the left stick, press `A` to look one up, and `X` to mine it.

## Default controls

| Button                | Action                                 |
| --------------------- | -------------------------------------- |
| `A` (South)           | Look up the selected word              |
| `B` (East)            | Close the lookup                       |
| `X` (West)            | Mine a card                            |
| `Y` (North)           | Toggle keyboard-only mode              |
| `L1`                  | Play the current Yomitan audio         |
| `R1`                  | Next Yomitan audio source              |
| `L3`                  | Pause or resume mpv (any mode)         |
| `Select` / `Minus`    | Quit mpv                               |
| Left stick            | Move between words, scroll the popup   |
| Right stick (up/down) | Jump through the popup                 |
| Unbound by default    | Show the secondary subtitle while held |
| Unbound by default    | Previous word entry in the popup       |
| Unbound by default    | Next word entry in the popup           |
| Unbound by default    | Previous / next subtitle line          |
| Unbound by default    | Replay the current line, then pause    |
| Unbound by default    | Play the next line, then pause         |
| Unbound by default    | Move by word or by character           |

If your controller reports the W3C standard layout, `L2` quits mpv and `Start` pauses playback. To enable popup jumps, press `Alt+C`, click **Learn** on **Popup Jump (Stick)** and move the right stick up or down. See [controller settings](/configuration#controller-support) for all options.

## Remap a button

Open controller setup with `Alt+C` and press a button on the controller you want to edit. Until then, you see a read-only preview. If several controllers are connected, the last one you press is selected.

1. Choose **Button Style** (Xbox, Nintendo, or PlayStation) to match the labels on that controller.
2. Click **Learn** beside an action, then press a button. To create a combo, hold one button and press another.
3. Check for ⚠ warnings. Two actions on one input can both fire. Use **Clear** on the unwanted binding, including any overlapping D-pad or stick direction.

Changes apply immediately. For unusual layouts, `Alt+Shift+C` shows raw inputs.

### Combos

Hold the first button and press the second to trigger a combo. For example, holding `L1` and pressing right twice runs the action twice.

While you hold the first button, only combos using that button work. Its D-pad or stick action is suspended. If the button also has a standalone action, that action runs on release unless you used another bound button during the hold. **Show Secondary Subtitle (Hold)** needs to respond immediately, so setup warns when it shares a hold button.

## Subtitles and popup navigation

Assign **Show Secondary Subtitle (Hold)** with **Learn** in `Alt+C`. Hold the button to reveal the translation. Release it to restore the previous display mode.

The translation button and all **Subtitles** controls work in any mode. **Previous Subtitle** and **Next Subtitle** jump one line and preserve pause. **Replay Subtitle** and **Play Next Subtitle** play a single line and pause. If you use the D-pad for these actions, clear the same directions under **Navigation** so they do not also move the selection or scroll the popup.

**Previous Entry** and **Next Entry** move one word entry at a time in the open popup, and Mine Card then mines the selected entry. They send Yomitan's default `Alt+Up` / `Alt+Down` entry shortcuts, so they stop working if you rebind those in Yomitan's keyboard settings. If you assign them to the D-pad, click **Clear** on the **Popup Scroll (D-pad)** row too, or the D-pad will also scroll the popup.

If a word crosses a token boundary, bind **Toggle Character Navigation** under **Navigation**. Like pressing `C` in keyboard-only mode, this switches between selecting whole words and individual characters.

In `Alt+C`, [Review media timing](/anki-integration#with-a-controller) and [Duplicate card (field grouping)](/anki-integration#field-grouping-with-a-controller) each have their own controls.

## macOS focus

On macOS, a controller only reaches the app in front. When mpv is in front, a controller button brings the overlay to the front and then runs that button's action. With more than one controller connected, that first press only brings the overlay to the front. Press the button again to run its action. Stick movements only work once the overlay is in front. Buttons pressed while another app is in front are left alone.
