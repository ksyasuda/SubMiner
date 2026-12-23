type: fixed
area: anki

- Kiku and Senren grouping no longer deletes a card unless the other card holds its sentence, audio, image and MiscInfo. If something has no matching field, both cards stay and a notification says why.
- Hachidori's Overwrite only adds media and MiscInfo. It keeps the sentence and card type, and never groups or deletes the existing card.
- `ankiConnect.deck` now strictly limits duplicate checks, grouping and card filling to that deck and its subdecks. SubMiner tells you when a new card landed in another deck and was left alone.
- Duplicate checks work with deck names and words that contain `[`, `]`, `{`, `}` or `?`.
