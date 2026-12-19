import assert from 'node:assert/strict';
import test from 'node:test';
import { parseArgs } from '../../cli/args';
import {
  getStartupModeFlags,
  shouldOpenDesktopHome,
  shouldHandleInitialArgsBeforeDeferredOverlayWarmup,
  shouldRefreshAnilistOnConfigReload,
  shouldStartAutomaticUpdateChecks,
} from './startup-mode-flags';

test('settings window startup uses minimal startup and skips background integrations', () => {
  const args = parseArgs(['--settings']);
  const flags = getStartupModeFlags(args);

  assert.equal(flags.shouldUseMinimalStartup, true);
  assert.equal(flags.shouldSkipHeavyStartup, true);
  assert.equal(shouldRefreshAnilistOnConfigReload(args), false);
  assert.equal(shouldStartAutomaticUpdateChecks(args), false);
});

test('normal startup still allows background integrations', () => {
  const flags = getStartupModeFlags(null);

  assert.equal(flags.shouldUseMinimalStartup, false);
  assert.equal(flags.shouldSkipHeavyStartup, false);
  assert.equal(shouldRefreshAnilistOnConfigReload(null), true);
  assert.equal(shouldStartAutomaticUpdateChecks(null), true);
});

test('managed background playback handles initial args before deferred overlay warmup', () => {
  const args = parseArgs(['--start', '--background', '--managed-playback']);

  assert.equal(shouldHandleInitialArgsBeforeDeferredOverlayWarmup(args), true);
  assert.equal(
    shouldHandleInitialArgsBeforeDeferredOverlayWarmup(parseArgs(['--start', '--background'])),
    false,
  );
  assert.equal(shouldHandleInitialArgsBeforeDeferredOverlayWarmup(null), false);
});

for (const flag of ['--yomitan', '--hachidori']) {
  test(`${flag} settings startup skips heavy startup`, () => {
    assert.equal(getStartupModeFlags(parseArgs([flag])).shouldSkipHeavyStartup, true);
    assert.equal(getStartupModeFlags(parseArgs([flag, '--start'])).shouldSkipHeavyStartup, false);
  });
}

test('only a standalone background launch opens desktop Home', () => {
  assert.equal(shouldOpenDesktopHome(parseArgs(['--start', '--background'])), true);
  assert.equal(shouldOpenDesktopHome(parseArgs(['--start'])), false);
  for (const command of [
    '--no-home',
    '--managed-playback',
    '--settings',
    '--setup',
    '--youtube-browser',
    '--stats',
    '--jellyfin-remote-announce',
    '--socket=/tmp/mpv',
  ]) {
    assert.equal(
      shouldOpenDesktopHome(parseArgs(['--start', '--background', command])),
      false,
      command,
    );
  }
});
