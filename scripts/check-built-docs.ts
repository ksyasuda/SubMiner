/// <reference types="bun-types/html-rewriter" />
import { existsSync, readdirSync, readFileSync } from 'node:fs';
import { join } from 'node:path';

const origin = 'https://docs.subminer.moe';

// Checks the assembled deployment: the stable release at `/` and development docs at `/main/`.
// A release tag cannot be edited, so links need to pass here on `/main/` before tagging.
export function checkBuiltDocs(root: string) {
  const errors: string[] = [];
  const pages = new Map<string, Set<string>>();
  const links: { from: string; target: URL }[] = [];

  function readChannel(base: '/' | '/main/') {
    const dir = join(root, base);
    for (const file of readdirSync(dir)) {
      if (!file.endsWith('.html') || file === '404.html') continue;
      const route = base + (file === 'index.html' ? '' : file.slice(0, -5));
      const ids = new Set<string>();
      const canonicals: string[] = [];
      let noindex = false;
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
            noindex ||= /\b(noindex|none)\b/i.test(el.getAttribute('content') ?? '');
          },
        })
        .on('a[href], img[src], source[src], video[poster]', {
          element(el) {
            const href =
              el.getAttribute('href') ?? el.getAttribute('src') ?? el.getAttribute('poster');
            if (!href) return;
            const target = new URL(href, origin + route);
            // R2 serves archives. Stable pages must not depend on what `/main/` holds today.
            if (target.origin !== origin || target.pathname.startsWith('/v/')) return;
            if (base === '/' && target.pathname.startsWith('/main/')) return;
            links.push({ from: route, target });
          },
        })
        .transform(readFileSync(join(dir, file), 'utf8'));
      if (canonicals.length !== 1 || canonicals[0] !== origin + route) {
        errors.push(route + ' needs exactly one self-referencing canonical');
      }
      if (base === '/' && noindex) errors.push(route + ' disallows indexing');
      if (base === '/main/' && !noindex) errors.push(route + ' must disallow indexing');
    }
  }
  readChannel('/');
  readChannel('/main/');

  for (const { from, target } of links) {
    const ids = pages.get(target.pathname);
    if (ids && (!target.hash || ids.has(decodeURIComponent(target.hash.slice(1))))) continue;
    if (!ids && existsSync(join(root, target.pathname))) continue;
    errors.push(from + ' links to missing ' + target.pathname + target.hash);
  }

  const sitemap = readFileSync(join(root, 'sitemap.xml'), 'utf8');
  const urls = new Set(Array.from(sitemap.matchAll(/<loc>([^<]+)<\/loc>/g), (m) => m[1]));
  for (const route of pages.keys()) {
    if (route.startsWith('/main/')) continue;
    if (!urls.delete(origin + route)) errors.push('Missing from sitemap: ' + route);
  }
  for (const url of urls) errors.push('Unexpected sitemap URL: ' + url);
  const robots = readFileSync(join(root, 'robots.txt'), 'utf8');
  if (!robots.includes('Sitemap: ' + origin + '/sitemap.xml')) {
    errors.push('Missing sitemap in robots.txt');
  }
  if (errors.length) throw new Error('Built docs checks failed:\n' + errors.sort().join('\n'));
}
