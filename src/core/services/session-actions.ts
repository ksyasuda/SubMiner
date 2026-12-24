import type { RuntimeOptionApplyResult, RuntimeOptionId } from '../../types';
import type { SessionActionDispatchRequest } from '../../types/runtime';

export interface SessionActionExecutorDeps {
  toggleStatsOverlay: () => Promise<void> | void;
  toggleVisibleOverlay: () => void;
  copyCurrentSubtitle: () => void;
  copySubtitleCount: (count: number) => void;
  updateLastCardFromClipboard: () => Promise<void>;
  triggerFieldGrouping: () => Promise<void>;
  triggerSubsyncFromConfig: () => Promise<void>;
  mineSentenceCard: () => Promise<void>;
  mineSentenceCount: (count: number) => void;
  toggleSecondarySub: () => void;
  toggleSubtitleSidebar: () => void;
  toggleNotificationHistory: () => void;
  appendClipboardVideoToQueue: () => void | Promise<void>;
  markLastCardAsAudioCard: () => Promise<void>;
  markActiveVideoWatched: () => Promise<boolean>;
  openRuntimeOptionsPalette: () => void;
  openSessionHelp: () => void;
  openCharacterDictionaryManager: () => void;
  openControllerSelect: () => void;
  openControllerDebug: () => void;
  openJimaku: () => void;
  openTsukihime: () => void;
  openSubtitleSelection: () => void;
  openSubtitleGeneration: () => void;
  openYoutubeTrackPicker: () => void | Promise<void>;
  openPlaylistBrowser: () => boolean | void | Promise<boolean | void>;
  replayCurrentSubtitle: () => void;
  playNextSubtitle: () => void;
  cycleRuntimeOption: (id: RuntimeOptionId, direction: 1 | -1) => RuntimeOptionApplyResult;
  playNextPlaylistItem: () => void;
  /** Returns false when no loaded plugin registered the action. */
  runPluginAction: (pluginActionId: string) => Promise<boolean>;
  showMpvOsd: (text: string) => void;
}

function resolveCount(count: number | undefined): number {
  const normalized = typeof count === 'number' && Number.isInteger(count) ? count : 1;
  return Math.min(9, Math.max(1, normalized));
}

function assertUnreachableSessionAction(actionId: never): never {
  throw new Error(`Unhandled session action: ${String(actionId)}`);
}

export async function dispatchSessionAction(
  request: SessionActionDispatchRequest,
  deps: SessionActionExecutorDeps,
): Promise<void> {
  switch (request.actionId) {
    case 'toggleStatsOverlay':
      await deps.toggleStatsOverlay();
      return;
    case 'toggleVisibleOverlay':
      deps.toggleVisibleOverlay();
      return;
    case 'copySubtitle':
      deps.copyCurrentSubtitle();
      return;
    case 'copySubtitleMultiple':
      deps.copySubtitleCount(resolveCount(request.payload?.count));
      return;
    case 'updateLastCardFromClipboard':
      await deps.updateLastCardFromClipboard();
      return;
    case 'triggerFieldGrouping':
      await deps.triggerFieldGrouping();
      return;
    case 'triggerSubsync':
      await deps.triggerSubsyncFromConfig();
      return;
    case 'mineSentence':
      await deps.mineSentenceCard();
      return;
    case 'mineSentenceMultiple':
      deps.mineSentenceCount(resolveCount(request.payload?.count));
      return;
    case 'toggleSecondarySub':
      deps.toggleSecondarySub();
      return;
    case 'toggleSubtitleSidebar':
      deps.toggleSubtitleSidebar();
      return;
    case 'toggleNotificationHistory':
      deps.toggleNotificationHistory();
      return;
    case 'appendClipboardVideoToQueue':
      await deps.appendClipboardVideoToQueue();
      return;
    case 'markAudioCard':
      await deps.markLastCardAsAudioCard();
      return;
    case 'markWatched': {
      const marked = await deps.markActiveVideoWatched();
      if (marked) {
        deps.showMpvOsd('Marked as watched');
        deps.playNextPlaylistItem();
      }
      return;
    }
    case 'openRuntimeOptions':
      deps.openRuntimeOptionsPalette();
      return;
    case 'openSessionHelp':
      deps.openSessionHelp();
      return;
    case 'openCharacterDictionaryManager':
      deps.openCharacterDictionaryManager();
      return;
    case 'openControllerSelect':
      deps.openControllerSelect();
      return;
    case 'openControllerDebug':
      deps.openControllerDebug();
      return;
    case 'openJimaku':
      deps.openJimaku();
      return;
    case 'openTsukihime':
      deps.openTsukihime();
      return;
    case 'openSubtitleSelection':
      deps.openSubtitleSelection();
      return;
    case 'openSubtitleGeneration':
      deps.openSubtitleGeneration();
      return;
    case 'openYoutubePicker':
      await deps.openYoutubeTrackPicker();
      return;
    case 'openPlaylistBrowser':
      await deps.openPlaylistBrowser();
      return;
    case 'replayCurrentSubtitle':
      deps.replayCurrentSubtitle();
      return;
    case 'playNextSubtitle':
      deps.playNextSubtitle();
      return;
    case 'cycleRuntimeOption': {
      const runtimeOptionId = request.payload?.runtimeOptionId as RuntimeOptionId | undefined;
      if (!runtimeOptionId) {
        deps.showMpvOsd('Runtime option id is required.');
        return;
      }
      const direction = request.payload?.direction === -1 ? -1 : 1;
      const result = deps.cycleRuntimeOption(runtimeOptionId, direction);
      if (!result.ok && result.error) {
        deps.showMpvOsd(result.error);
      }
      return;
    }
    case 'runPluginAction': {
      const pluginActionId = request.payload?.pluginActionId;
      if (!pluginActionId || !(await deps.runPluginAction(pluginActionId))) {
        deps.showMpvOsd(`Plugin action not available: ${pluginActionId ?? 'unknown'}`);
      }
      return;
    }
    default:
      return assertUnreachableSessionAction(request.actionId);
  }
}
