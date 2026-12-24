// Runs after electron-builder. Records the oldest macOS the build can launch on in the update
// metadata, so installed copies on older systems do not download an update that cannot start.
import { execFileSync } from 'node:child_process';
import fs from 'node:fs';
import path from 'node:path';

// electron-updater compares against the Darwin kernel version, not the macOS version.
const MACOS_FLOOR = '13.0';
const DARWIN_FLOOR = '22.0.0';

const releaseDir = path.resolve(import.meta.dirname, '../dist/release');
const entries = fs.readdirSync(releaseDir);

const appDirs = entries.filter((name) => /^mac(-arm64|-universal)?$/.test(name));
if (appDirs.length === 0) throw new Error(`No packaged macOS app in ${releaseDir}`);
for (const dir of appDirs) {
  const plist = path.join(releaseDir, dir, 'SubMiner.app/Contents/Info.plist');
  const actual = execFileSync(
    'plutil',
    ['-extract', 'LSMinimumSystemVersion', 'raw', '-o', '-', plist],
    { encoding: 'utf8' },
  ).trim();
  if (actual !== MACOS_FLOOR) {
    throw new Error(
      `The app now requires macOS ${actual}, not ${MACOS_FLOOR}. Update both floors in ` +
        `${path.basename(import.meta.filename)} and the helper target in prepare-build-assets.mjs.`,
    );
  }
}

const metadataFiles = entries.filter((name) => name.endsWith('-mac.yml'));
if (metadataFiles.length === 0) throw new Error(`No macOS update metadata in ${releaseDir}`);
for (const name of metadataFiles) {
  const file = path.join(releaseDir, name);
  const metadata = fs.readFileSync(file, 'utf8').replace(/^minimumSystemVersion:.*\n?/m, '');
  fs.writeFileSync(file, `${metadata.trimEnd()}\nminimumSystemVersion: ${DARWIN_FLOOR}\n`);
  process.stdout.write(`Stamped ${name}: Darwin ${DARWIN_FLOOR} (macOS ${MACOS_FLOOR}) or later\n`);
}
