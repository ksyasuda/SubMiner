import assert from 'node:assert/strict';
import test from 'node:test';
import {
  confirmBucketDelete,
  confirmDayGroupDelete,
  confirmEpisodeDelete,
  confirmSessionDelete,
  setDeleteConfirmPresenter,
} from './delete-confirm';

test('nothing is deleted when no confirmation dialog is mounted', async () => {
  const unregister = setDeleteConfirmPresenter(() => true);
  unregister();
  assert.equal(await confirmSessionDelete(), false);
});

const copyCases = [
  {
    name: 'confirmSessionDelete warns about associated data',
    ask: () => confirmSessionDelete(),
    message: 'Delete this session and all associated data?',
  },
  {
    name: 'confirmDayGroupDelete includes the day label and count',
    ask: () => confirmDayGroupDelete('Today', 3),
    message: 'Delete all 3 sessions from Today and all associated data?',
  },
  {
    name: 'confirmDayGroupDelete uses singular for one session',
    ask: () => confirmDayGroupDelete('Yesterday', 1),
    message: 'Delete this session from Yesterday and all associated data?',
  },
  {
    name: 'confirmBucketDelete names the episode and count for multiple sessions',
    ask: () => confirmBucketDelete('My Episode', 3),
    message: 'Delete all 3 sessions of "My Episode" from this day and all associated data?',
  },
  {
    name: 'confirmBucketDelete uses a clean singular form for one session',
    ask: () => confirmBucketDelete('Solo Episode', 1),
    message: 'Delete this session of "Solo Episode" from this day and all associated data?',
  },
  {
    name: 'confirmEpisodeDelete includes the episode title',
    ask: () => confirmEpisodeDelete('Episode 4'),
    message: 'Delete "Episode 4" and all its sessions?',
  },
];

for (const { name, ask, message } of copyCases) {
  test(`${name} and returns the user's answer`, async () => {
    for (const answer of [true, false]) {
      const messages: string[] = [];
      const unregister = setDeleteConfirmPresenter((shown) => {
        messages.push(shown);
        return answer;
      });
      try {
        assert.equal(await ask(), answer);
        assert.deepEqual(messages, [message]);
      } finally {
        unregister();
      }
    }
  });
}
