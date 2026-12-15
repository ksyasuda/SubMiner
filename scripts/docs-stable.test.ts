import { expect, test } from 'bun:test';
import { existsSync, mkdirSync, mkdtempSync, readFileSync, rmSync, writeFileSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { currentGuides } from '../docs-site/.vitepress/stable-pages';
import { checkStableDocs } from './check-stable-docs';
import { refreshStableDocs } from './docs-stable';

test('stable guides refresh while release bodies, layout and configuration stay pinned', () => {
  const dir = mkdtempSync(join(tmpdir(), 'stable-guides-'));
  try {
    const current = join(dir, 'current');
    const stable = join(dir, 'stable');
    for (const root of [current, stable]) {
      mkdirSync(join(root, 'public/assets'), { recursive: true });
      mkdirSync(join(root, 'public/screenshots'));
      writeFileSync(join(root, 'public/config.example.jsonc'), root);
    }
    for (const guide of currentGuides) writeFileSync(join(current, guide), 'current');
    writeFileSync(join(current, 'public/robots.txt'), 'sitemap');
    writeFileSync(join(current, 'unreleased.md'), 'new feature');
    writeFileSync(
      join(current, 'configuration.md'),
      '---\ntitle: New title\nlayout: home\n---\nUnreleased',
    );
    writeFileSync(join(stable, 'configuration.md'), '---\noutline: [2, 3]\n---\nReleased');
    refreshStableDocs(current, stable);
    const config = readFileSync(join(stable, 'configuration.md'), 'utf8');
    expect(config).toContain('title: New title');
    expect(config).toContain('outline:');
    expect(config).toEndWith('Released');
    expect(config).not.toContain('layout: home');
    expect(readFileSync(join(stable, 'public/config.example.jsonc'), 'utf8')).toBe(stable);
    expect(readFileSync(join(stable, 'mpv-yomitan.md'), 'utf8')).toBe('current');
    expect(existsSync(join(stable, 'unreleased.md'))).toBe(false);
  } finally {
    rmSync(dir, { recursive: true, force: true });
  }
});

test('rendered stable docs reject broken fragments and pages with noindex or missing canonicals', () => {
  const root = mkdtempSync(join(tmpdir(), 'stable-index-'));
  try {
    const origin = 'https://docs.subminer.moe';
    const locations = [];
    for (const guide of currentGuides) {
      const url = origin + (guide === 'index.md' ? '/' : '/' + guide.slice(0, -3));
      locations.push(`<url><loc>${url}</loc></url>`);
      writeFileSync(
        join(root, guide.replace('.md', '.html')),
        `<link href="${url}" rel="canonical"><a href="/first-card#anki">Setup</a><h2 id="anki">Anki</h2>`,
      );
    }
    writeFileSync(join(root, 'robots.txt'), 'Sitemap: ' + origin + '/sitemap.xml');
    writeFileSync(join(root, 'sitemap.xml'), '<urlset>' + locations.join('') + '</urlset>');
    checkStableDocs(root);
    writeFileSync(
      join(root, 'index.html'),
      '<meta name="robots" content="noindex"><a href="/first-card#missing">Card</a>',
    );
    expect(() => checkStableDocs(root)).toThrow(
      /disallows indexing[\s\S]*canonical[\s\S]*first-card#missing/,
    );
  } finally {
    rmSync(root, { recursive: true, force: true });
  }
});
