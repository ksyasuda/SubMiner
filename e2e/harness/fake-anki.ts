import { once } from 'node:events';
import http from 'node:http';
import type { AddressInfo } from 'node:net';

export type AnkiRequest = { action: string; params: Record<string, unknown> };

export type FakeAnki = {
  url: string;
  models: string[];
  /** Every AnkiConnect action received so far, with `multi` batches flattened. */
  requests: AnkiRequest[];
  stop: () => Promise<void>;
};

export const FAKE_ANKI_DECK = 'E2E';
export const FAKE_ANKI_MODEL = 'Lapis';

const MODEL_FIELDS = [
  'Expression',
  'ExpressionFurigana',
  'ExpressionReading',
  'ExpressionAudio',
  'SelectionText',
  'MainDefinition',
  'Sentence',
  'SentenceFurigana',
  'SentenceAudio',
  'Picture',
  'Glossary',
  'IsWordAndSentenceCard',
  'IsClickCard',
  'IsSentenceCard',
  'IsAudioCard',
  'MiscInfo',
];

function isRecord(value: unknown): value is Record<string, unknown> {
  return typeof value === 'object' && value !== null && !Array.isArray(value);
}

// A recording AnkiConnect stand-in: one deck and one Lapis-shaped note type.
// Added notes (with later `updateNoteFields` writes) are echoed back by `notesInfo`
// so the app can resolve their fields; scenarios still assert on `requests`.
export async function startFakeAnki(): Promise<FakeAnki> {
  const models = [FAKE_ANKI_MODEL];
  const requests: AnkiRequest[] = [];
  const addedNotes = new Map<number, Record<string, unknown>>();
  const noteDecks = new Map<number, unknown>();
  let nextNoteId = 1000;

  // AnkiConnect wraps each reply, `multi` entries included, unless that request
  // asks for version 4 or older. A missing version means 4.
  const reply = (body: unknown): unknown => {
    const result = handle(body);
    const version = isRecord(body) && typeof body.version === 'number' ? body.version : 4;
    return version <= 4 ? result : { result, error: null };
  };

  const handle = (body: unknown): unknown => {
    if (!isRecord(body) || typeof body.action !== 'string') return null;
    const params = isRecord(body.params) ? body.params : {};
    if (body.action === 'multi') {
      return Array.isArray(params.actions) ? params.actions.map(reply) : [];
    }
    requests.push({ action: body.action, params });
    switch (body.action) {
      case 'version':
        return 6;
      case 'deckNames':
        return [FAKE_ANKI_DECK];
      case 'modelNames':
        return models;
      case 'modelFieldNames':
        return MODEL_FIELDS;
      case 'addNote': {
        const noteId = nextNoteId++;
        const note = isRecord(params.note) ? params.note : {};
        addedNotes.set(noteId, isRecord(note.fields) ? { ...note.fields } : {});
        noteDecks.set(noteId, note.deckName);
        return noteId;
      }
      case 'updateNoteFields': {
        const note = isRecord(params.note) ? params.note : {};
        const fields = typeof note.id === 'number' ? addedNotes.get(note.id) : undefined;
        if (fields && isRecord(note.fields)) Object.assign(fields, note.fields);
        return null;
      }
      case 'notesInfo': {
        // Like AnkiConnect: one entry per requested id, `{}` for unknown notes.
        const ids = Array.isArray(params.notes) ? params.notes : [];
        return ids.map((id) => {
          const fields = typeof id === 'number' ? addedNotes.get(id) : undefined;
          if (!fields) return {};
          return {
            noteId: id,
            modelName: FAKE_ANKI_MODEL,
            tags: [],
            fields: Object.fromEntries(
              MODEL_FIELDS.map((name, order) => [
                name,
                { value: String(fields[name] ?? ''), order },
              ]),
            ),
          };
        });
      }
      case 'canAddNotesWithErrorDetail':
        return Array.isArray(params.notes) ? params.notes.map(() => ({ canAdd: true })) : [];
      case 'findNotes': {
        // Only the "are these notes in this deck" lookup matches; other searches find nothing.
        const lookup = /^"deck:([^"]+)" nid:([\d,]+)$/.exec(String(params.query));
        if (!lookup) return [];
        return lookup[2]!
          .split(',')
          .map(Number)
          .filter((id) => noteDecks.get(id) === lookup[1]);
      }
      case 'storeMediaFile':
        return params.filename ?? null;
      default:
        return null;
    }
  };

  const server = http.createServer((request, response) => {
    response.setHeader('content-type', 'application/json');
    // GET exposes the request log so the session CLI can read it from outside.
    if (request.method === 'GET') {
      response.end(JSON.stringify(requests));
      return;
    }
    const chunks: Buffer[] = [];
    request.on('data', (chunk: Buffer) => chunks.push(chunk));
    request.on('end', () => {
      let body: unknown = null;
      try {
        body = JSON.parse(Buffer.concat(chunks).toString('utf8'));
      } catch {
        // Malformed bodies get the same null result AnkiConnect gives unknown actions.
      }
      response.end(JSON.stringify(reply(body)));
    });
  });
  server.listen(0, '127.0.0.1');
  await once(server, 'listening');
  const { port } = server.address() as AddressInfo;

  return {
    url: `http://127.0.0.1:${port}`,
    models,
    requests,
    stop: async () => {
      server.closeAllConnections();
      server.close();
      await once(server, 'close');
    },
  };
}
