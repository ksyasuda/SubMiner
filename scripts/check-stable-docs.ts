/// <reference types="bun-types/html-rewriter" />
import { existsSync, readdirSync, readFileSync } from 'node:fs';
import { join } from 'node:path';
import { currentGuides } from '../docs-site/.vitepress/stable-pages';

const origin = 'https://docs.subminer.moe';

// Check rendered pages because the stable build mixes guides and tagged references.
// Source checks alone cannot see links to headings added since the release.
export function checkStableDocs(root: string) {
  const errors: string[] = [];
  const pages = new Map<string, Set<string>>();
  const links: { from: string; target: URL }[] = [];
  for (const file of readdirSync(root)) {
    if (!file.endsWith('.html') || file === '404.html') continue;
    const route = file === 'index.html' ? '/' : '/' + file.slice(0, -5);
    const ids = new Set<string>();
    const canonicals: string[] = [];
    pages.set(route, ids);
    new HTMLRewriter()
      .on('[id]', {
        element(el) {
          ids.add(el.getAttribute('id')!);
        },
      })
      .on('link[rel="canonical"]', {
        element(el) {
          canonicals.push(el.getAttribute('href') ?? '');
        },
      })
      .on('meta[name]', {
        element(el) {
          if (!/^(robots|googlebot)$/i.test(el.getAttribute('name')!)) return;
          if (/\b(noindex|none)\b/i.test(el.getAttribute('content') ?? '')) {
            errors.push(route + ' disallows indexing');
          }
        },
      })
      .on('a[href], img[src], source[src], video[poster]', {
        element(el) {
          const href =
            el.getAttribute('href') ?? el.getAttribute('src') ?? el.getAttribute('poster');
          if (!href) return;
          const target = new URL(href, origin + route);
          if (target.origin !== origin || /^\/(main|v)\//.test(target.pathname)) return;
          links.push({ from: route, target });
        },
      })
      .transform(readFileSync(join(root, file), 'utf8'));
    if (canonicals.length !== 1 || canonicals[0] !== origin + route) {
      errors.push(route + ' needs exactly one self-referencing canonical');
    }
  }

  for (const { from, target } of links) {
    const ids = pages.get(target.pathname);
    if (ids && (!target.hash || ids.has(decodeURIComponent(target.hash.slice(1))))) continue;
    if (!ids && existsSync(join(root, target.pathname))) continue;
    errors.push(from + ' links to missing ' + target.pathname + target.hash);
  }

  const sitemap = readFileSync(join(root, 'sitemap.xml'), 'utf8');
  const urls = new Set(Array.from(sitemap.matchAll(/<loc>([^<]+)<\/loc>/g), (m) => m[1]));
  for (const guide of currentGuides) {
    const route = guide === 'index.md' ? '/' : '/' + guide.slice(0, -3);
    if (!pages.has(route)) errors.push('Missing stable guide ' + route);
  }
  for (const route of pages.keys()) {
    if (!urls.delete(origin + route)) errors.push('Missing from sitemap: ' + route);
  }
  for (const url of urls) errors.push('Unexpected sitemap URL: ' + url);
  const robots = readFileSync(join(root, 'robots.txt'), 'utf8');
  if (!robots.includes('Sitemap: ' + origin + '/sitemap.xml')) {
    errors.push('Missing sitemap in robots.txt');
  }
  if (errors.length) throw new Error('Stable docs checks failed:\n' + errors.join('\n'));
}
