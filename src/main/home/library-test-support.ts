import { createLibrary as createWatchedLibrary } from './library';

/**
 * Creates a Home library without folder watchers. Closing `fs.watch` handles can
 * deadlock Bun 1.3.5's thread pool (oven-sh/bun#29391), hanging the whole test process.
 * The app runs on Electron's Node, which is unaffected.
 */
export const createLibrary: typeof createWatchedLibrary = (dbPath, deps) =>
  createWatchedLibrary(dbPath, { ...deps, watchFolders: false });
