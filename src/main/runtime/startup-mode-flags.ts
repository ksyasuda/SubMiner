import type { CliArgs } from '../../cli/args';
import {
  hasExplicitCommand,
  isHeadlessInitialCommand,
  isStandaloneTexthookerCommand,
  shouldRunDictionarySettingsOnlyStartup,
} from '../../cli/args';

export function getStartupModeFlags(initialArgs: CliArgs | null | undefined): {
  shouldUseMinimalStartup: boolean;
  shouldSkipHeavyStartup: boolean;
} {
  return {
    shouldUseMinimalStartup: Boolean(
      (initialArgs && isStandaloneTexthookerCommand(initialArgs)) ||
      initialArgs?.settings ||
      initialArgs?.update ||
      initialArgs?.ensureLinuxRuntimePluginAssets ||
      (initialArgs?.stats &&
        (initialArgs.statsCleanup || initialArgs.statsBackground || initialArgs.statsStop)),
    ),
    shouldSkipHeavyStartup: Boolean(
      initialArgs &&
      (shouldRunDictionarySettingsOnlyStartup(initialArgs) ||
        initialArgs.settings ||
        initialArgs.stats ||
        initialArgs.dictionary ||
        initialArgs.update ||
        initialArgs.ensureLinuxRuntimePluginAssets ||
        initialArgs.setup),
    ),
  };
}

export function shouldHandleInitialArgsBeforeDeferredOverlayWarmup(
  initialArgs: CliArgs | null | undefined,
): boolean {
  return Boolean(initialArgs?.start && initialArgs.background && initialArgs.managedPlayback);
}

export function shouldRefreshAnilistOnConfigReload(
  initialArgs: CliArgs | null | undefined,
): boolean {
  return !(initialArgs && (isHeadlessInitialCommand(initialArgs) || initialArgs.settings));
}

export function shouldStartAutomaticUpdateChecks(initialArgs: CliArgs | null | undefined): boolean {
  return !(initialArgs && (isHeadlessInitialCommand(initialArgs) || initialArgs.settings));
}

// Playback and setup helpers also use --background to own a tray process.
export function shouldOpenDesktopHome(args: CliArgs): boolean {
  return (
    args.background &&
    !args.noHome &&
    !args.managedPlayback &&
    !args.socketPath &&
    !hasExplicitCommand({ ...args, start: false, background: false })
  );
}
