import { createHash, randomUUID } from 'node:crypto';
import { createReadStream, createWriteStream } from 'node:fs';
import fs from 'node:fs/promises';
import path from 'node:path';
import { spawn } from 'node:child_process';
import { fileURLToPath } from 'node:url';
import { pipeline } from 'node:stream/promises';
import { Readable } from 'node:stream';

const scriptDir = path.dirname(fileURLToPath(import.meta.url));
const repoRoot = path.resolve(scriptDir, '..');

export const DEFAULT_MANIFEST_PATH = path.join(
  repoRoot,
  'packaging',
  'bun',
  'bun-source-manifest.json',
);
export const DEFAULT_RUNTIME_MANIFEST_PATH = path.join(
  repoRoot,
  'packaging',
  'bun',
  'bun-runtime-manifest.json',
);
export const DEFAULT_PACKAGE_JSON_PATH = path.join(repoRoot, 'package.json');
export const DEFAULT_OUTPUT_DIR = path.join(repoRoot, 'dist', 'release');
export const DEFAULT_CACHE_DIR = path.join(repoRoot, '.tmp', 'bun-corresponding-source');

function isRecord(value) {
  return typeof value === 'object' && value !== null && !Array.isArray(value);
}

function requiredString(record, key, source) {
  const value = record[key];
  if (typeof value !== 'string' || value.length === 0) {
    throw new Error(`${source} must contain a non-empty ${key} string.`);
  }
  return value;
}

function assertSafeRelativePath(value, source) {
  if (path.isAbsolute(value) || value.split(/[\\/]/).includes('..')) {
    throw new Error(`${source} contains an unsafe path: ${value}`);
  }
}

export function parseSourceManifest(value) {
  if (!isRecord(value) || value.schemaVersion !== 1) {
    throw new Error('Bun source manifest must use schemaVersion 1.');
  }
  const version = requiredString(value, 'version', 'Bun source manifest');
  const bunRevision = requiredString(value, 'bunRevision', 'Bun source manifest');
  const archiveName = requiredString(value, 'archiveName', 'Bun source manifest');
  if (!/^\d+\.\d+\.\d+$/.test(version) || !/^[a-f0-9]{40}$/.test(bunRevision)) {
    throw new Error('Bun source manifest has an invalid version or bunRevision.');
  }
  if (path.basename(archiveName) !== archiveName || !archiveName.endsWith('.tar.gz')) {
    throw new Error('Bun source manifest archiveName must be a safe .tar.gz filename.');
  }
  if (!Array.isArray(value.sources) || value.sources.length === 0) {
    throw new Error('Bun source manifest must contain sources.');
  }

  const names = new Set();
  const destinations = new Set();
  const sources = value.sources.map((entry, index) => {
    if (!isRecord(entry)) throw new Error(`Bun source ${index} must be an object.`);
    const name = requiredString(entry, 'name', `Bun source ${index}`);
    const repository = requiredString(entry, 'repository', `Bun source ${name}`);
    const revision = requiredString(entry, 'revision', `Bun source ${name}`);
    const destination = requiredString(entry, 'destination', `Bun source ${name}`);
    if (!/^[\w.-]+\/[\w.-]+$/.test(repository) || !/^[a-f0-9]{40}$/.test(revision)) {
      throw new Error(`Bun source ${name} has an invalid repository or revision.`);
    }
    assertSafeRelativePath(destination, `Bun source ${name}`);
    if (names.has(name) || destinations.has(destination)) {
      throw new Error(`Bun source manifest repeats ${name} or ${destination}.`);
    }
    names.add(name);
    destinations.add(destination);

    const transport = entry.transport ?? 'archive';
    if (transport !== 'archive' && transport !== 'git-sparse') {
      throw new Error(`Bun source ${name} has unsupported transport ${transport}.`);
    }
    const sha256 =
      transport === 'archive' ? requiredString(entry, 'sha256', `Bun source ${name}`) : null;
    if (sha256 !== null && !/^[a-f0-9]{64}$/.test(sha256)) {
      throw new Error(`Bun source ${name} has an invalid SHA-256 digest.`);
    }
    if (!Array.isArray(entry.licensePaths) || entry.licensePaths.length === 0) {
      throw new Error(`Bun source ${name} must declare licensePaths.`);
    }
    const licensePaths = entry.licensePaths.map((licensePath) => {
      if (typeof licensePath !== 'string' || licensePath.length === 0) {
        throw new Error(`Bun source ${name} has an invalid license path.`);
      }
      assertSafeRelativePath(licensePath, `Bun source ${name}`);
      return licensePath;
    });
    const exclude = Array.isArray(entry.exclude) ? entry.exclude : [];
    for (const excludedPath of exclude) assertSafeRelativePath(excludedPath, `Bun source ${name}`);
    return {
      ...entry,
      name,
      repository,
      revision,
      destination,
      transport,
      sha256,
      licensePaths,
      exclude,
    };
  });

  const bun = sources.find((source) => source.name === 'bun');
  if (!bun || bun.revision !== bunRevision || bun.destination !== 'bun') {
    throw new Error('Bun source manifest must map bunRevision to the bun source at bun/.');
  }
  return { ...value, version, bunRevision, archiveName, sources };
}

/**
 * Reads the pin out of one of Bun's `scripts/build/deps/*.ts` modules. Returns null for modules
 * that fetch no GitHub archive, such as in-tree SQLite, WebKit and the Node.js headers.
 */
export function parseDependencyPin(moduleText) {
  const code = moduleText.replace(/^\s*\/\/.*$/gm, '');
  if (!/\bkind:\s*"github-archive"/.test(code)) return null;
  const name = /^ {2}name:\s*"([^"]+)"/m.exec(code)?.[1];
  const repository = /\brepo:\s*"([^"]+)"/.exec(code)?.[1];
  const revision = /\bconst \w+_COMMIT = "([a-f0-9]{40})"/.exec(code)?.[1];
  if (!name || !repository || !revision) {
    throw new Error(`Unable to read the pin of Bun dependency ${name ?? repository ?? 'unknown'}.`);
  }
  const patchList = /^ {2}patches:\s*\[([^\]]*)\]/m.exec(code)?.[1];
  if (patchList === undefined && /^ {2}patches:/m.test(code)) {
    throw new Error(`Unable to read the patches of Bun dependency ${name}.`);
  }
  const patches = [...(patchList ?? '').matchAll(/"([^"]+)"/g)].map((match) => match[1]);
  for (const patch of patches) assertSafeRelativePath(patch, `Bun dependency ${name}`);
  return { name, repository, revision, patches };
}

export function validateRuntimeAlignment(manifest, packageJson, runtimeManifest) {
  if (!isRecord(packageJson) || packageJson.packageManager !== `bun@${manifest.version}`) {
    throw new Error(
      `package.json must pin bun@${manifest.version} to match the Bun source manifest.`,
    );
  }
  if (!isRecord(runtimeManifest)) throw new Error('Bun runtime manifest must be an object.');
  for (const key of ['version', 'bunRevision']) {
    if (runtimeManifest[key] !== manifest[key]) {
      throw new Error(`Bun runtime manifest ${key} does not match the Bun source manifest.`);
    }
  }
  if (runtimeManifest.correspondingSourceAsset !== manifest.archiveName) {
    throw new Error(
      'Bun runtime manifest correspondingSourceAsset does not match the Bun source manifest.',
    );
  }
}

/** Checks the manifest against Bun's own pins and returns those pins by dependency name. */
export function validateBunPins(manifest, dependencyModules, webKitModule) {
  const pins = new Map();
  for (const moduleText of dependencyModules) {
    const pin = parseDependencyPin(moduleText);
    if (!pin) continue;
    if (pins.has(pin.name)) throw new Error(`Bun registers ${pin.name} more than once.`);
    pins.set(pin.name, pin);
  }
  const expected = new Map(
    manifest.sources
      .filter((source) => source.destination.startsWith('bun/vendor/') && source.name !== 'WebKit')
      .map((source) => [source.name, source]),
  );
  for (const [name, pin] of pins) {
    const source = expected.get(name);
    if (!source) throw new Error(`Source manifest omits Bun dependency ${name}.`);
    if (source.repository !== pin.repository) {
      throw new Error(`Source manifest repository mismatch for ${name}.`);
    }
    if (source.revision !== pin.revision) {
      throw new Error(`Source manifest revision mismatch for ${name}.`);
    }
    expected.delete(name);
  }
  if (expected.size > 0) {
    throw new Error(
      `Source manifest has unregistered Bun dependencies: ${[...expected.keys()].join(', ')}.`,
    );
  }

  const webKitPin = /\bWEBKIT_VERSION = "([a-f0-9]{40})"/.exec(webKitModule)?.[1];
  const webKit = manifest.sources.find((source) => source.name === 'WebKit');
  if (!webKitPin || !webKit || webKit.revision !== webKitPin) {
    throw new Error("Source manifest WebKit revision does not match Bun's webkit.ts.");
  }
  return pins;
}

/**
 * Bun's build deletes and refetches a vendored dependency whose `.ref` stamp differs from this
 * value. Mirrors computeSourceIdentity in Bun's scripts/build/fetch-cli.ts.
 */
export function computeSourceIdentity(revision, patchContents) {
  const hash = createHash('sha256').update(revision);
  for (const content of patchContents) hash.update('\0').update(content.replaceAll('\r\n', '\n'));
  return hash.digest('hex').slice(0, 16);
}

async function sha256File(filePath) {
  const hash = createHash('sha256');
  for await (const chunk of createReadStream(filePath)) hash.update(chunk);
  return hash.digest('hex');
}

async function run(command, args, options = {}) {
  await new Promise((resolve, reject) => {
    const child = spawn(command, args, { stdio: 'inherit', ...options });
    child.once('error', reject);
    child.once('close', (code) => {
      if (code === 0) resolve();
      else reject(new Error(`${command} exited with status ${code}.`));
    });
  });
}

export async function downloadArchive(source, cacheDir, fetchImpl) {
  const archivePath = path.join(cacheDir, `${source.name}-${source.revision}.tar.gz`);
  try {
    if ((await sha256File(archivePath)) === source.sha256) return archivePath;
    await fs.rm(archivePath, { force: true });
  } catch (error) {
    if (!isRecord(error) || error.code !== 'ENOENT') throw error;
  }

  const url = `https://codeload.github.com/${source.repository}/tar.gz/${source.revision}`;
  const temporaryPath = `${archivePath}.download-${randomUUID()}`;
  try {
    const response = await fetchImpl(url);
    if (!response.ok || !response.body)
      throw new Error(`Unable to download ${url}: HTTP ${response.status}`);
    await pipeline(
      Readable.fromWeb(response.body),
      createWriteStream(temporaryPath, { flags: 'wx' }),
    );
    const actualSha256 = await sha256File(temporaryPath);
    if (actualSha256 !== source.sha256) {
      throw new Error(
        `Source checksum mismatch for ${source.name}: expected ${source.sha256}, received ${actualSha256}.`,
      );
    }
    await fs.rename(temporaryPath, archivePath);
    return archivePath;
  } finally {
    // Cleanup must not replace the original download, validation, or rename error.
    await fs.rm(temporaryPath, { force: true }).catch(() => {});
  }
}

async function materializeArchive(source, root, cacheDir, fetchImpl) {
  const archivePath = await downloadArchive(source, cacheDir, fetchImpl);
  const destination = path.join(root, source.destination);
  await fs.mkdir(destination, { recursive: true });
  await run('tar', ['-xzf', archivePath, '-C', destination, '--strip-components=1']);
}

async function materializeGitSparse(source, root, cacheDir) {
  const checkout = path.join(cacheDir, `${source.name}-${source.revision}-git`);
  await fs.rm(checkout, { recursive: true, force: true });
  await run('git', [
    'clone',
    '--filter=blob:none',
    '--no-checkout',
    '--depth=1',
    `https://github.com/${source.repository}.git`,
    checkout,
  ]);
  await run('git', ['-C', checkout, 'fetch', '--depth=1', 'origin', source.revision]);
  await run('git', ['-C', checkout, 'sparse-checkout', 'init', '--no-cone']);
  const sparseRules = ['/*', ...source.exclude.map((entry) => `!/${entry}/`), ''];
  await fs.writeFile(
    path.join(checkout, '.git', 'info', 'sparse-checkout'),
    sparseRules.join('\n'),
  );
  await run('git', ['-C', checkout, 'checkout', '--detach', source.revision]);
  const actualRevision = (await fs.readFile(path.join(checkout, '.git', 'HEAD'), 'utf8')).trim();
  if (actualRevision !== source.revision)
    throw new Error(`Git checkout mismatch for ${source.name}.`);
  await fs.rm(path.join(checkout, '.git'), { recursive: true, force: true });
  await fs.mkdir(path.dirname(path.join(root, source.destination)), { recursive: true });
  await fs.rename(checkout, path.join(root, source.destination));
}

async function applyBunDependencyPatches(root, pins) {
  const bunRoot = path.join(root, 'bun');
  for (const pin of pins.values()) {
    const destination = path.join(bunRoot, 'vendor', pin.name);
    const patchContents = [];
    for (const patch of pin.patches) {
      const patchPath = path.join(bunRoot, patch);
      patchContents.push(await fs.readFile(patchPath, 'utf8'));
      if (patch.endsWith('.patch')) {
        await run(
          'git',
          ['apply', '--ignore-whitespace', '--ignore-space-change', '--no-index', patchPath],
          { cwd: destination },
        );
      } else {
        await fs.copyFile(patchPath, path.join(destination, path.basename(patch)));
      }
    }
    const identity = computeSourceIdentity(pin.revision, patchContents);
    await fs.writeFile(path.join(destination, '.ref'), `${identity}\n`);
  }
}

async function validateAndCollectLicenses(root, manifest) {
  const licensesRoot = path.join(root, 'THIRD-PARTY-LICENSES');
  await fs.mkdir(licensesRoot, { recursive: true });
  for (const source of manifest.sources) {
    const target = path.join(licensesRoot, source.name);
    await fs.mkdir(target, { recursive: true });
    for (const licensePath of source.licensePaths) {
      const sourcePath = path.join(root, source.destination, licensePath);
      const stat = await fs.stat(sourcePath).catch(() => null);
      if (!stat?.isFile() || stat.size === 0) {
        throw new Error(`Missing required license material for ${source.name}: ${licensePath}`);
      }
      const safeName = licensePath.replaceAll('/', '__');
      await fs.copyFile(sourcePath, path.join(target, safeName));
    }
  }
}

function rebuildReadme(manifest) {
  const webKit = manifest.sources.find((source) => source.name === 'WebKit');
  const tinycc = manifest.sources.find((source) => source.name === 'tinycc');
  return `# Bun ${manifest.version} corresponding source and rebuild materials

This archive matches the official Bun ${manifest.version} binaries whose \`bun --revision\` output names commit \`${manifest.bunRevision}\`, which is also the commit of the \`${manifest.releaseTag}\` tag.

The archive includes Bun's complete source tree, Bun's build scripts and dependency patches, every external repository pinned in \`bun/scripts/build/deps\` at its exact commit, and Oven's WebKit fork at \`${webKit.revision}\`. Large WebKit test-only trees and the webkit.org website source are excluded. The JavaScriptCore, WTF, WebCore, build-tool, configuration, and resource trees used to build the library are included. TinyCC is \`${tinycc.revision}\`.

## Rebuild with modified JavaScriptCore

Install the prerequisites in \`bun/docs/project/contributing.mdx\` and the WebKit platform build scripts. \`bun/scripts/build/ci-images/spec.ts\` pins the versions Bun's CI uses: LLVM 23.1.1, CMake 3.30.5 and Bun 1.4.4 as the bootstrap runtime. \`bun/rust-toolchain.toml\` pins Rust nightly-2026-09-15.

From this archive root on Linux or macOS:

\`\`\`sh
cd bun
export GIT_SHA=${manifest.bunRevision}
bun install --frozen-lockfile
bun run jsc:build
bun run build:release:local
\`\`\`

The first command uses the bootstrap Bun. \`jsc:build\` builds the included \`vendor/WebKit\` checkout, and \`build:release:local\` links Bun against that JavaScriptCore build. Both write to \`build/release-local\`. \`GIT_SHA\` replaces the revision that Bun normally reads from its Git checkout. The included \`vendor/*/.ref\` files prevent Bun's build from replacing the packaged dependency sources, and this package has already applied each dependency's patches in the order that \`bun/scripts/build/deps\` lists them.

The archive vendors the source repositories that Bun's build links into the executable. It preserves Bun's \`bun.lock\` and \`Cargo.lock\` files, but it does not vendor npm packages, crates.io packages, the Node.js headers, compilers, SDKs, or other build tools. The rebuild therefore needs network access for those pinned inputs. License notices embedded in those downloaded packages are outside the collected \`THIRD-PARTY-LICENSES\` directory's scope.

Windows uses the prerequisites in \`bun/docs/project/building-windows.mdx\` and WebKit's \`windows-release.ps1\`. The local-JavaScriptCore path above has not been verified on Windows.

These instructions describe the source and build entry points. Toolchain and generated-output differences mean a rebuild is not expected to be byte-for-byte identical to Oven's release binary. No claim about legal compliance or reproducible builds is made here.
`;
}

async function createDeterministicArchive(stagingParent, rootName, outputPath) {
  const temporaryTar = `${outputPath}.tar-${randomUUID()}`;
  const temporaryGzip = `${outputPath}.gzip-${randomUUID()}`;
  try {
    await run('tar', [
      '--sort=name',
      '--mtime=@0',
      '--owner=0',
      '--group=0',
      '--numeric-owner',
      '-cf',
      temporaryTar,
      '-C',
      stagingParent,
      rootName,
    ]);
    const gzip = spawn('gzip', ['-n', '-9', '-c', temporaryTar], {
      stdio: ['ignore', 'pipe', 'inherit'],
    });
    const completion = new Promise((resolve, reject) => {
      gzip.once('error', reject);
      gzip.once('close', resolve);
    });
    const [, code] = await Promise.all([
      pipeline(gzip.stdout, createWriteStream(temporaryGzip, { flags: 'wx' })),
      completion,
    ]);
    if (code !== 0) throw new Error(`gzip exited with status ${code}.`);
    await fs.rm(outputPath, { force: true });
    await fs.rename(temporaryGzip, outputPath);
  } finally {
    await Promise.all([
      fs.rm(temporaryTar, { force: true }),
      fs.rm(temporaryGzip, { force: true }),
    ]);
  }
}

export async function packageBunSource({
  manifestPath = DEFAULT_MANIFEST_PATH,
  runtimeManifestPath = DEFAULT_RUNTIME_MANIFEST_PATH,
  packageJsonPath = DEFAULT_PACKAGE_JSON_PATH,
  outputDir = DEFAULT_OUTPUT_DIR,
  cacheDir = DEFAULT_CACHE_DIR,
  fetchImpl = globalThis.fetch,
} = {}) {
  const [manifestText, runtimeManifestText, packageJsonText] = await Promise.all([
    fs.readFile(manifestPath, 'utf8'),
    fs.readFile(runtimeManifestPath, 'utf8'),
    fs.readFile(packageJsonPath, 'utf8'),
  ]);
  const manifest = parseSourceManifest(JSON.parse(manifestText));
  validateRuntimeAlignment(manifest, JSON.parse(packageJsonText), JSON.parse(runtimeManifestText));
  if (typeof fetchImpl !== 'function') throw new Error('No fetch implementation is available.');
  await fs.mkdir(cacheDir, { recursive: true });
  const stagingParent = await fs.mkdtemp(path.join(cacheDir, 'assemble-'));
  const rootName = path.basename(manifest.archiveName, '.tar.gz');
  const root = path.join(stagingParent, rootName);
  await fs.mkdir(root);

  try {
    const bun = manifest.sources.find((source) => source.name === 'bun');
    await materializeArchive(bun, root, cacheDir, fetchImpl);
    const depsDirectory = path.join(root, 'bun', 'scripts', 'build', 'deps');
    const dependencyModules = (await fs.readdir(depsDirectory))
      .filter((name) => name.endsWith('.ts'))
      .map((name) => fs.readFile(path.join(depsDirectory, name), 'utf8'));
    const pins = validateBunPins(
      manifest,
      await Promise.all(dependencyModules),
      await fs.readFile(path.join(depsDirectory, 'webkit.ts'), 'utf8'),
    );

    for (const source of manifest.sources.filter((entry) => entry.name !== 'bun')) {
      if (source.transport === 'git-sparse') await materializeGitSparse(source, root, cacheDir);
      else await materializeArchive(source, root, cacheDir, fetchImpl);
    }
    await applyBunDependencyPatches(root, pins);
    await validateAndCollectLicenses(root, manifest);
    await fs.writeFile(
      path.join(root, 'SOURCE-INVENTORY.json'),
      `${JSON.stringify(manifest, null, 2)}\n`,
    );
    await fs.writeFile(path.join(root, 'README-REBUILD.md'), rebuildReadme(manifest));

    await fs.mkdir(outputDir, { recursive: true });
    const outputPath = path.join(outputDir, manifest.archiveName);
    await createDeterministicArchive(stagingParent, rootName, outputPath);
    const digest = await sha256File(outputPath);
    await fs.writeFile(`${outputPath}.sha256`, `${digest}  ${manifest.archiveName}\n`);
    return { outputPath, sha256: digest };
  } finally {
    await fs.rm(stagingParent, { recursive: true, force: true });
  }
}

if (import.meta.main) {
  const result = await packageBunSource();
  console.log(`${result.sha256}  ${path.basename(result.outputPath)}`);
}
