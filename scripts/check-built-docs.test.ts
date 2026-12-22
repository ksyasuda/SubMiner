import { expect, test } from 'bun:test';
import { mkdirSync, mkdtempSync, rmSync, writeFileSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { checkBuiltDocs } from './check-built-docs';

const origin = 'https://docs.subminer.moe';

test('built docs reject broken links and wrong indexing on stable and development pages', () => {
  const root = mkdtempSync(join(tmpdir(), 'built-docs-'));
  const write = (route: string, body: string, head = '') => {
    const file = route.endsWith('/') ? route + 'index.html' : route + '.html';
    writeFileSync(
      join(root, file),
      `<link href="${origin + route}" rel="canonical">${head}${body}`,
    );
  };
  const noindex = '<meta name="robots" content="noindex,follow">';
  try {
    mkdirSync(join(root, 'main'));
    write('/', '<a href="/usage#play">Play</a><a href="/main/home">Development</a>');
    write('/usage', '<h2 id="play">Play</h2>');
    write('/main/', '<a href="/main/home#library">Home</a><a href="/usage">Stable</a>', noindex);
    write('/main/home', '<h2 id="library">Library</h2>', noindex);
    writeFileSync(join(root, 'robots.txt'), `Sitemap: ${origin}/sitemap.xml`);
    writeFileSync(
      join(root, 'sitemap.xml'),
      `<urlset><url><loc>${origin}/</loc></url><url><loc>${origin}/usage</loc></url></urlset>`,
    );
    checkBuiltDocs(root);

    write('/usage', '<h2 id="renamed">Play</h2>', noindex);
    write('/main/home', '<a href="/main/missing">Missing</a>');
    expect(() => checkBuiltDocs(root)).toThrow(
      [
        'Built docs checks failed:',
        '/ links to missing /usage#play',
        '/main/ links to missing /main/home#library',
        '/main/home links to missing /main/missing',
        '/main/home must disallow indexing',
        '/usage disallows indexing',
      ].join('\n'),
    );
  } finally {
    rmSync(root, { recursive: true, force: true });
  }
});
