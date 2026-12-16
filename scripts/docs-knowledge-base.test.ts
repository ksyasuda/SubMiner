import assert from 'node:assert/strict';
import { existsSync, readFileSync } from 'node:fs';
import { join, posix } from 'node:path';
import test from 'node:test';
import { catalogPath, internalDocs, renderCatalog } from './docs-catalog';

const repoRoot = process.cwd();

function read(relativePath: string): string {
  return readFileSync(join(repoRoot, relativePath), 'utf8');
}

const pages = internalDocs();

test('the catalog matches every guide and its verification metadata', () => {
  assert.equal(pages.get(catalogPath), renderCatalog(pages), 'Run bun run docs:catalog');
});

test('internal links resolve and each guide is reachable from the docs home without the catalog', () => {
  const reachable = new Set(['docs/README.md', 'AGENTS.md']);
  const errors: string[] = [];
  for (const file of reachable) {
    const body = file === 'AGENTS.md' ? read(file) : pages.get(file);
    assert.ok(body, `Missing ${file}`);
    if (file === catalogPath) continue;
    for (const [, ref] of body.matchAll(/\]\(([^)\s]+)\)/g)) {
      if (!ref || /^\w+:/.test(ref)) continue;
      const [path, anchor] = ref.split('#');
      const target = path ? posix.join(posix.dirname(file), path) : file;
      if (!existsSync(target)) {
        errors.push(`${file} -> ${ref}`);
        continue;
      }
      if (file !== 'AGENTS.md' && pages.has(target)) reachable.add(target);
      if (anchor) {
        const headings = [...read(target).matchAll(/^#{1,6} +(.+)$/gm)];
        const ids = headings.map(([, heading]) =>
          heading!
            .trim()
            .toLowerCase()
            .replace(/[^\p{L}\p{N}_ -]/gu, '')
            .replaceAll(' ', '-'),
        );
        if (!ids.includes(anchor)) errors.push(`${file} -> ${ref}`);
      }
    }
  }
  for (const file of pages.keys()) {
    if (!reachable.has(file)) errors.push(`Unreachable: ${file}`);
  }
  assert.deepEqual(errors, []);
});

test('documented bun run commands exist in the root package', () => {
  const { scripts } = JSON.parse(read('package.json')) as { scripts: Record<string, string> };
  for (const [file, body] of [...pages, ['AGENTS.md', read('AGENTS.md')] as const]) {
    for (const [, name] of body.matchAll(/\bbun run ([\w:-]+)(?=\s|`|$)/g)) {
      assert.ok(name && Object.hasOwn(scripts, name), `${file} references unknown script ${name}`);
    }
  }
});

test('AGENTS.md is a compact map to internal docs', () => {
  const agentsContents = read('AGENTS.md');
  const lineCount = agentsContents.trimEnd().split('\n').length;

  assert.ok(lineCount <= 110, `AGENTS.md should stay compact; got ${lineCount} lines`);
  assert.match(agentsContents, /\.\/docs\/README\.md/);
  assert.match(agentsContents, /\.\/docs\/architecture\/README\.md/);
  assert.match(agentsContents, /\.\/docs\/workflow\/README\.md/);
  assert.match(agentsContents, /\.\/docs\/workflow\/verification\.md/);
  assert.match(agentsContents, /\.\/docs\/knowledge-base\/README\.md/);
  assert.match(agentsContents, /\.\/docs\/RELEASING\.md/);
  assert.match(agentsContents, /`docs-site\/` is user-facing/);
  assert.doesNotMatch(agentsContents, /\.\/docs-site\/development\.md/);
  assert.doesNotMatch(agentsContents, /\.\/docs-site\/architecture\.md/);
});

test('docs-site contributor docs point internal readers to docs/', () => {
  const developmentContents = read('docs-site/development.md');
  const architectureContents = read('docs-site/architecture.md');
  const docsReadmeContents = read('docs-site/README.md');

  assert.match(developmentContents, /docs\/README\.md/);
  assert.match(developmentContents, /docs\/architecture\/README\.md/);
  assert.match(architectureContents, /docs\/architecture\/README\.md/);
  assert.match(docsReadmeContents, /docs\/README\.md/);
});
