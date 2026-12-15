/// <reference types="bun-types/bun" />
import { YAML } from 'bun';
import { cpSync, existsSync, readFileSync, readdirSync, writeFileSync } from 'node:fs';
import { join } from 'node:path';
import { currentGuides } from '../docs-site/.vitepress/stable-pages';

const frontmatter = /^---\r?\n([\s\S]*?)\r?\n---(?:\r?\n|$)/;

function readMetadata(markdown: string): Record<string, unknown> {
  const yaml = frontmatter.exec(markdown)?.[1];
  if (!yaml) return {};
  const data = YAML.parse(yaml);
  if (!data || typeof data !== 'object' || Array.isArray(data)) {
    throw new Error('Expected a Markdown frontmatter mapping');
  }
  return { ...data };
}

// Keep the release body and its layout settings, including any custom outline.
function withCurrentMetadata(release: string, current: string): string {
  const published = readMetadata(release);
  const latest = readMetadata(current);
  let changed = false;
  for (const field of ['title', 'description']) {
    if (typeof latest[field] === 'string' && latest[field] !== published[field]) {
      published[field] = latest[field];
      changed = true;
    }
  }
  if (!changed) return release;
  return `---\n${YAML.stringify(published, null, 2)}\n---\n${release.replace(frontmatter, '')}`;
}

export function refreshStableDocs(current: string, stable: string) {
  for (const file of currentGuides) {
    cpSync(join(current, file), join(stable, file));
  }
  for (const file of readdirSync(stable)) {
    if (!file.endsWith('.md') || currentGuides.has(file) || !existsSync(join(current, file))) {
      continue;
    }
    const path = join(stable, file);
    const release = readFileSync(path, 'utf8');
    const updated = withCurrentMetadata(release, readFileSync(join(current, file), 'utf8'));
    if (updated !== release) writeFileSync(path, updated);
  }

  for (const path of ['public/robots.txt', 'public/screenshots']) {
    cpSync(join(current, path), join(stable, path), { recursive: true });
  }
  for (const icon of readdirSync(join(current, 'public/assets'))) {
    if (!icon.endsWith('.svg') && icon !== 'SubMiner.png') continue;
    cpSync(join(current, 'public/assets', icon), join(stable, 'public/assets', icon));
  }
}
