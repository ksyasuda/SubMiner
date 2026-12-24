type DeleteConfirmPresenter = (message: string) => boolean | Promise<boolean>;

let deleteConfirmPresenter: DeleteConfirmPresenter | null = null;

export function setDeleteConfirmPresenter(presenter: DeleteConfirmPresenter): () => void {
  deleteConfirmPresenter = presenter;
  return () => {
    if (deleteConfirmPresenter === presenter) {
      deleteConfirmPresenter = null;
    }
  };
}

/** Asks through the mounted DeleteConfirmDialog. Without one, nothing is deleted. */
async function requestDeleteConfirm(message: string): Promise<boolean> {
  return deleteConfirmPresenter?.(message) ?? false;
}

export function confirmSessionDelete(): Promise<boolean> {
  return requestDeleteConfirm('Delete this session and all associated data?');
}

export function confirmDayGroupDelete(dayLabel: string, count: number): Promise<boolean> {
  if (count === 1) {
    return requestDeleteConfirm(`Delete this session from ${dayLabel} and all associated data?`);
  }
  return requestDeleteConfirm(
    `Delete all ${count} sessions from ${dayLabel} and all associated data?`,
  );
}

export function confirmAnimeGroupDelete(title: string, count: number): Promise<boolean> {
  return requestDeleteConfirm(
    `Delete all ${count} session${count === 1 ? '' : 's'} for "${title}" and all associated data?`,
  );
}

export function confirmAnimeDelete(title: string, episodeCount: number): Promise<boolean> {
  const episodes = `${episodeCount} episode${episodeCount === 1 ? '' : 's'}`;
  return requestDeleteConfirm(
    `Delete "${title}" from your library? This removes ${episodes} plus every session and stat recorded for them.`,
  );
}

export function confirmEpisodeDelete(title: string): Promise<boolean> {
  return requestDeleteConfirm(`Delete "${title}" and all its sessions?`);
}

export function confirmBucketDelete(title: string, count: number): Promise<boolean> {
  if (count === 1) {
    return requestDeleteConfirm(
      `Delete this session of "${title}" from this day and all associated data?`,
    );
  }
  return requestDeleteConfirm(
    `Delete all ${count} sessions of "${title}" from this day and all associated data?`,
  );
}
