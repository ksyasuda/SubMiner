import assert from 'node:assert/strict';
import { once } from 'node:events';
import net from 'node:net';
import test from 'node:test';
import { FAKE_ANKI_DECK, FAKE_ANKI_MODEL } from './harness/fake-anki';
import { FIXTURE_CUES } from './harness/fixtures';
import { OVERLAY_PAGE, startE2eSession } from './harness/session';
import { waitUntil } from './harness/wait';

// The proxy's default port may belong to the developer's own running SubMiner.
async function findFreePort(): Promise<number> {
  const server = net.createServer().listen(0, '127.0.0.1');
  await once(server, 'listening');
  const address = server.address();
  server.close();
  await once(server, 'close');
  if (!address || typeof address === 'string') throw new Error('Could not reserve a port');
  return address.port;
}

test(
  'mining from the Hachidori popup adds the word and SubMiner enriches the note',
  { timeout: 120_000 },
  async () => {
    const session = await startE2eSession({
      config: {
        dictionaryBackend: 'hachidori',
        ankiConnect: {
          proxy: { enabled: true, host: '127.0.0.1', port: await findFreePort() },
          behavior: { autoUpdateNewCards: true },
        },
      },
    });
    try {
      const overlay = await session.openPage(OVERLAY_PAGE);
      const cue = FIXTURE_CUES[0];
      await session.mpv.command('seek', cue.at, 'absolute+exact');
      const word = await overlay.waitFor<{ x: number; y: number } | false>(
        `(() => {
          const words = Array.from(document.querySelectorAll('#subtitleRoot .word'));
          const box = words.find((word) => word.textContent === '天気')?.getBoundingClientRect();
          return !!box && { x: box.x + box.width / 4, y: box.y + box.height / 2 };
        })()`,
        { description: `overlay to render "${cue.text}" tokenized` },
      );

      // The reader loads asynchronously and scans on movement, so keep moving until it reacts.
      let nudge = 0;
      await waitUntil(
        async () => {
          nudge = 1 - nudge;
          await overlay.send('Input.dispatchMouseEvent', {
            type: 'mouseMoved',
            x: word.x + nudge,
            y: word.y,
          });
          return overlay.evaluate<boolean>(
            `document.querySelector('[data-subminer-hachidori-popup-open="true"]') !== null`,
          );
        },
        { description: 'the Hachidori popup to open' },
      );
      const requests = (action: string) =>
        session.anki.requests.filter((request) => request.action === action);
      // The popup drops the command until it has finished checking Anki, so repeat it.
      await waitUntil(
        async () => {
          await overlay.evaluate(
            `window.dispatchEvent(new CustomEvent('subminer-yomitan-popup-command', {
              detail: { type: 'mineSelected' },
            }))`,
          );
          return requests('addNote').length > 0;
        },
        { description: 'the popup to add the note' },
      );
      const enriched = await waitUntil(
        () =>
          requests('updateNoteFields').find((request) =>
            JSON.stringify(request.params).includes('[sound:'),
          ),
        { description: 'SubMiner to add media to the mined note', timeoutMs: 30_000 },
      ).catch((error: unknown) => {
        throw new Error(`Anki requests: ${JSON.stringify(session.anki.requests)}`, {
          cause: error,
        });
      });

      assert.equal(requests('addNote').length, 1);
      const { note } = requests('addNote')[0]!.params as {
        note: { deckName: string; modelName: string; fields: Record<string, string> };
      };
      assert.equal(note.deckName, FAKE_ANKI_DECK);
      assert.equal(note.modelName, FAKE_ANKI_MODEL);
      assert.equal(note.fields.Expression, '天気');
      assert.equal(note.fields.ExpressionReading, 'てんき');
      assert.match(note.fields.MainDefinition ?? '', /weather/);

      const { fields } = (enriched.params as { note: { fields: Record<string, string> } }).note;
      assert.match(fields.SentenceAudio ?? '', /^\[sound:/);
      assert.match(fields.Picture ?? '', /<img /);
    } finally {
      await session.dispose();
    }
  },
);
