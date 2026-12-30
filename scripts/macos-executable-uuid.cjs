const { createHash } = require('node:crypto');
const { execFileSync } = require('node:child_process');
const fs = require('node:fs');
const os = require('node:os');
const path = require('node:path');

const MH_MAGIC_64 = 0xfeedfacf;
const LC_UUID = 0x1b;
const MACH_HEADER_64_SIZE = 32;

function findUuidOffset(executable) {
  if (executable.length < MACH_HEADER_64_SIZE || executable.readUInt32LE(0) !== MH_MAGIC_64) {
    throw new Error('Expected a single-architecture 64-bit Mach-O executable.');
  }
  const commandCount = executable.readUInt32LE(16);
  let offset = MACH_HEADER_64_SIZE;
  for (let index = 0; index < commandCount; index += 1) {
    if (executable.readUInt32LE(offset) === LC_UUID) return offset + 8;
    offset += executable.readUInt32LE(offset + 4);
  }
  throw new Error('The Mach-O executable has no LC_UUID.');
}

// Derived from Electron's own UUID, so it stays the same until Electron's executable changes.
function withAppUuid(executable, appId) {
  const offset = findUuidOffset(executable);
  const uuid = createHash('sha256')
    .update(appId)
    .update(executable.subarray(offset, offset + 16))
    .digest()
    .subarray(0, 16);
  uuid[6] = (uuid[6] & 0x0f) | 0x80; // RFC 9562 version 8: custom data
  uuid[8] = (uuid[8] & 0x3f) | 0x80;

  const result = Buffer.from(executable);
  uuid.copy(result, offset);
  return result;
}

/**
 * Every app built on the same Electron release ships the same executable UUID. macOS uses that UUID
 * to match a process to its Local Network permission, so SubMiner could be shown as, or blocked as,
 * another Electron app. See Apple TN3179 and electron/electron#55101.
 */
function stampMacOSExecutableUuid({ appBundlePath, appId }) {
  const name = path.basename(appBundlePath, '.app');
  const executablePath = path.join(appBundlePath, 'Contents', 'MacOS', name);
  // Signing in place would make codesign treat the path as the whole, still unsigned, bundle.
  const workspace = fs.mkdtempSync(path.join(os.tmpdir(), 'subminer-uuid-'));
  try {
    const stagedPath = path.join(workspace, name);
    fs.writeFileSync(stagedPath, withAppUuid(fs.readFileSync(executablePath), appId), {
      mode: 0o755,
    });
    // The edit invalidates Electron's ad hoc signature, and Apple silicon kills unsigned code.
    // Release signing replaces this one, but unsigned local builds keep it.
    execFileSync('codesign', ['--force', '--sign', '-', '--identifier', appId, stagedPath], {
      stdio: 'pipe',
    });
    fs.rmSync(executablePath);
    fs.copyFileSync(stagedPath, executablePath);
  } finally {
    fs.rmSync(workspace, { recursive: true, force: true });
  }
}

module.exports = { stampMacOSExecutableUuid, withAppUuid };
