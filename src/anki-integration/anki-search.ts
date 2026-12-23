/** Escapes text for a quoted Anki search. Anki rejects escapes of any other punctuation. */
export function escapeAnkiSearchValue(value: string): string {
  return value.replace(/[\\":*_()]/g, '\\$&');
}

/** Search term that limits a query to one deck and its subdecks, or '' when no deck is set. */
export function deckSearchTerm(deck: string | null | undefined): string {
  const name = deck?.trim();
  return name ? `"deck:${escapeAnkiSearchValue(name)}"` : '';
}

/** Query for notes added today, limited to the configured deck. */
export function recentNotesQuery(deck: string | null | undefined): string {
  return `${deckSearchTerm(deck)} added:1`.trim();
}

/** Keeps the notes that have a card in the configured deck; all of them when no deck is set. */
export async function filterNoteIdsByDeck(
  noteIds: number[],
  deck: string | null | undefined,
  findNotes: (query: string) => Promise<number[]>,
): Promise<number[]> {
  const deckTerm = deckSearchTerm(deck);
  if (!deckTerm || noteIds.length === 0) return noteIds;
  const inDeck = new Set(await findNotes(`${deckTerm} nid:${noteIds.join(',')}`));
  return noteIds.filter((noteId) => inDeck.has(noteId));
}
