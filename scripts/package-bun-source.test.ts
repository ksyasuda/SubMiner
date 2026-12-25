import { describe, expect, test } from 'bun:test';
import { createHash } from 'node:crypto';
import fs from 'node:fs/promises';
import os from 'node:os';
import path from 'node:path';
import {
  DEFAULT_MANIFEST_PATH,
  DEFAULT_PACKAGE_JSON_PATH,
  DEFAULT_RUNTIME_MANIFEST_PATH,
  computeSourceIdentity,
  downloadArchive,
  parseDependencyPin,
  parseSourceManifest,
  validateBunPins,
  validateRuntimeAlignment,
} from './package-bun-source.mjs';

const projectRoot = path.resolve(import.meta.dir, '..');

function dependencyModule(name: string, repository: string, revision: string): string {
  return `const PIN_COMMIT = "${revision}";
export const dependency = {
  name: "${name}",
  source: () => ({ kind: "github-archive", repo: "${repository}", commit: PIN_COMMIT }),
`;
}

describe('Bun corresponding-source manifest', () => {
  test('removes partial downloads when placing a valid archive fails', async () => {
    const cacheDir = await fs.mkdtemp(path.join(os.tmpdir(), 'subminer-bun-source-test-'));
    try {
      const payload = new Uint8Array([1, 2, 3]);
      const source = {
        name: 'fixture',
        repository: 'example/fixture',
        revision: 'a'.repeat(40),
        sha256: createHash('sha256').update(payload).digest('hex'),
      };
      const archivePath = path.join(cacheDir, `${source.name}-${source.revision}.tar.gz`);
      await expect(
        downloadArchive(source, cacheDir, async () => {
          await fs.mkdir(archivePath);
          return { ok: true, status: 200, body: new Response(payload).body };
        }),
      ).rejects.toMatchObject({ syscall: 'rename' });

      const entries = await fs.readdir(cacheDir);
      expect(entries.filter((entry) => entry.includes('.download-'))).toEqual([]);
    } finally {
      await fs.rm(cacheDir, { recursive: true, force: true });
    }
  });

  test('parses GitHub archive pins and ordered patches from Bun dependency modules', () => {
    const pin = parseDependencyPin(`
const TINYCC_COMMIT = "05f0fafaa3be31e31d7b4b5c17dc60f62c991171";

export const tinycc: Dependency = {
  name: "tinycc",
  source: () => ({
    kind: "github-archive",
    repo: "oven-sh/tinycc",
    commit: TINYCC_COMMIT,
  }),
  patches: [
    "patches/tinycc/tcc.h.patch",
    // A comment with a ] bracket and a "quoted" word.
    "patches/tinycc/overlay.c",
  ],
};
`);

    expect(pin).toEqual({
      name: 'tinycc',
      repository: 'oven-sh/tinycc',
      revision: '05f0fafaa3be31e31d7b4b5c17dc60f62c991171',
      patches: ['patches/tinycc/tcc.h.patch', 'patches/tinycc/overlay.c'],
    });
  });

  test('ignores modules without a GitHub archive and rejects unreadable pins', () => {
    expect(
      parseDependencyPin('source: () => ({ kind: "in-tree", path: "src/sqlite" })'),
    ).toBeNull();
    expect(() =>
      parseDependencyPin('  name: "zlib",\n  source: { kind: "github-archive", repo: "a/b" }'),
    ).toThrow('Unable to read the pin of Bun dependency zlib');
    expect(() =>
      parseDependencyPin(
        `${dependencyModule('zlib', 'a/b', 'a'.repeat(40))}  patches: cfg => cfg.x64,\n`,
      ),
    ).toThrow('Unable to read the patches of Bun dependency zlib');
  });

  test('source identity covers the revision and LF-normalized patches in order', () => {
    const revision = 'a'.repeat(40);
    const expected = createHash('sha256').update(`${revision}\0one\n\0two`).digest('hex');
    expect(computeSourceIdentity(revision, ['one\r\n', 'two'])).toBe(expected.slice(0, 16));
    expect(computeSourceIdentity(revision, ['two', 'one\n'])).not.toBe(expected.slice(0, 16));
  });

  test('default manifest paths resolve to aligned checked-in manifests', async () => {
    const [manifestText, runtimeManifestText, packageJsonText] = await Promise.all([
      fs.readFile(DEFAULT_MANIFEST_PATH, 'utf8'),
      fs.readFile(DEFAULT_RUNTIME_MANIFEST_PATH, 'utf8'),
      fs.readFile(DEFAULT_PACKAGE_JSON_PATH, 'utf8'),
    ]);

    expect(() =>
      validateRuntimeAlignment(
        parseSourceManifest(JSON.parse(manifestText)),
        JSON.parse(packageJsonText),
        JSON.parse(runtimeManifestText),
      ),
    ).not.toThrow();
  });

  test('rejects stale runtime or package-manager pins', async () => {
    const manifest = parseSourceManifest(
      JSON.parse(
        await fs.readFile(path.join(projectRoot, 'packaging/bun/bun-source-manifest.json'), 'utf8'),
      ),
    );
    const runtimeManifest = {
      version: manifest.version,
      bunRevision: manifest.bunRevision,
      correspondingSourceAsset: manifest.archiveName,
    };

    const packageManager = `bun@${manifest.version}`;
    expect(() =>
      validateRuntimeAlignment(manifest, { packageManager }, runtimeManifest),
    ).not.toThrow();
    expect(() =>
      validateRuntimeAlignment(manifest, { packageManager: 'bun@0.0.0' }, runtimeManifest),
    ).toThrow(`package.json must pin ${packageManager}`);
    expect(() =>
      validateRuntimeAlignment(
        manifest,
        { packageManager },
        {
          ...runtimeManifest,
          correspondingSourceAsset: 'stale.tar.gz',
        },
      ),
    ).toThrow('correspondingSourceAsset does not match');
  });

  test('rejects drift in Bun dependency and WebKit pins', async () => {
    const manifest = parseSourceManifest(
      JSON.parse(
        await fs.readFile(path.join(projectRoot, 'packaging/bun/bun-source-manifest.json'), 'utf8'),
      ),
    );
    const modules = manifest.sources
      .filter((source) => source.destination.startsWith('bun/vendor/') && source.name !== 'WebKit')
      .map((source) => dependencyModule(source.name, source.repository, source.revision));
    const webKit = manifest.sources.find((source) => source.name === 'WebKit');
    const webKitModule = (revision?: string) =>
      `export const WEBKIT_VERSION = "${revision ?? 'missing'}";`;

    expect(() => validateBunPins(manifest, modules, webKitModule(webKit?.revision))).not.toThrow();
    expect(() =>
      validateBunPins(
        manifest,
        modules.map((module) =>
          module.includes('name: "tinycc"')
            ? module.replace(/[a-f0-9]{40}/, '0'.repeat(40))
            : module,
        ),
        webKitModule(webKit?.revision),
      ),
    ).toThrow('revision mismatch for tinycc');
    expect(() =>
      validateBunPins(manifest, modules.slice(1), webKitModule(webKit?.revision)),
    ).toThrow('unregistered Bun dependencies');
    expect(() => validateBunPins(manifest, modules, webKitModule('0'.repeat(40)))).toThrow(
      'WebKit revision does not match',
    );
  });
});
