import assert from 'node:assert/strict';
import test from 'node:test';

const { withAppUuid } = require('./macos-executable-uuid.cjs') as {
  withAppUuid: (executable: Buffer, appId: string) => Buffer;
};

const UUID_OFFSET = 32 + 16 + 8;

// A Mach-O header, one unrelated load command, LC_UUID, then trailing code bytes.
function createExecutable(uuid: Buffer): Buffer {
  const header = Buffer.alloc(32);
  header.writeUInt32LE(0xfeedfacf, 0);
  header.writeUInt32LE(2, 16);
  const other = Buffer.alloc(16, 0xaa);
  other.writeUInt32LE(0x19, 0);
  other.writeUInt32LE(16, 4);
  const command = Buffer.alloc(8);
  command.writeUInt32LE(0x1b, 0);
  command.writeUInt32LE(24, 4);
  return Buffer.concat([header, other, command, uuid, Buffer.from('code')]);
}

const uuidOf = (executable: Buffer) =>
  executable.subarray(UUID_OFFSET, UUID_OFFSET + 16).toString('hex');

test('withAppUuid replaces only the UUID, with one unique to the app and Electron build', () => {
  const electron = createExecutable(Buffer.alloc(16, 1));
  const stamped = withAppUuid(electron, 'com.example.one');

  assert.notEqual(uuidOf(stamped), uuidOf(electron));
  assert.equal(uuidOf(withAppUuid(electron, 'com.example.one')), uuidOf(stamped));
  assert.notEqual(uuidOf(withAppUuid(electron, 'com.example.two')), uuidOf(stamped));
  assert.notEqual(
    uuidOf(withAppUuid(createExecutable(Buffer.alloc(16, 2)), 'com.example.one')),
    uuidOf(stamped),
  );

  electron.copy(stamped, UUID_OFFSET, UUID_OFFSET, UUID_OFFSET + 16);
  assert.deepEqual(stamped, electron);
});

test('withAppUuid rejects files it cannot stamp', () => {
  assert.throws(() => withAppUuid(Buffer.from('not a Mach-O file'), 'com.example'), /Mach-O/);
  const noUuid = createExecutable(Buffer.alloc(16));
  noUuid.writeUInt32LE(1, 16);
  assert.throws(() => withAppUuid(noUuid, 'com.example'), /no LC_UUID/);
});
