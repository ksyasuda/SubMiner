import { expect, test } from 'bun:test';
import { readFileSync } from 'node:fs';

const rootChangelogContents = readFileSync(new URL('../CHANGELOG.md', import.meta.url), 'utf8');
const changelogContents = readFileSync(new URL('./changelog.md', import.meta.url), 'utf8');

function extractReleaseHeadings(content: string, count: number): string[] {
  return Array.from(content.matchAll(/^## v[^\n]+$/gm))
    .map(([heading]) => heading)
    .slice(0, count);
}

function extractCurrentMinorHeadings(content: string): string[] {
  const allHeadings = Array.from(content.matchAll(/^## v(\d+\.\d+)\.\d+[^\n]*$/gm));
  if (allHeadings.length === 0) return [];
  const currentMinor = allHeadings[0]![1];
  return allHeadings.filter(([, minor]) => minor === currentMinor).map(([heading]) => heading);
}

test('docs changelog keeps the current minor release headings aligned with the root changelog', () => {
  const docsHeadings = extractCurrentMinorHeadings(changelogContents);
  expect(docsHeadings.length).toBeGreaterThan(0);
  expect(docsHeadings).toEqual(extractReleaseHeadings(rootChangelogContents, docsHeadings.length));
});
