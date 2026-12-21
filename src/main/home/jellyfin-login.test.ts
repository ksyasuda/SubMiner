import assert from 'node:assert/strict';
import test from 'node:test';
import { webLogin, webTarget } from './jellyfin-login';

const client = { deviceId: 'desktop', clientName: 'SubMiner', clientVersion: '1.0' };
const config = {
  enabled: true,
  serverUrl: 'https://media.example/jellyfin/',
  userId: 'one',
  accessToken: 'saved',
};
const target = webTarget({ config, client })!;

test('Jellyfin Web distinguishes users and never signs in to a disabled or non-HTTP target', () => {
  assert.equal(webTarget({ config: { ...config, enabled: false }, client }), null);
  assert.equal(webTarget({ config: { enabled: true, serverUrl: '' }, client }), null);
  assert.equal(webTarget({ config: { ...config, serverUrl: 'file:///tmp/a' }, client }), null);
  for (const change of [{ userId: 'two' }, { accessToken: 'changed' }]) {
    const other = webTarget({ config: { ...config, ...change }, client });
    assert.ok(other);
    assert.notEqual(other.key, target.key);
  }
});

test('forbidden Quick Connect approval leaves Jellyfin Web at manual sign-in', async () => {
  const request: typeof fetch = async (url) =>
    String(url).endsWith('/Initiate')
      ? Response.json({ Code: '123', Secret: 'challenge' })
      : new Response(null, { status: 403 });
  assert.equal(await webLogin(target, new AbortController().signal, request), null);
});

test('without Quick Connect only the verified account can resume the saved session', async () => {
  let user = 'one';
  const request: typeof fetch = async (url, init) => {
    assert.equal(init?.redirect, 'error');
    const auth = new Headers(init?.headers).get('Authorization');
    if (url === target.base + '/QuickConnect/Initiate') {
      assert.ok(!auth?.includes('saved'));
      return new Response(null, { status: 401 });
    }
    assert.equal(url, target.base + '/Users/Me');
    assert.equal(init?.method, 'GET');
    assert.ok(auth?.includes('Token="saved"'));
    if (!user) return new Response(null, { status: 401 });
    return Response.json({ ServerId: 'test', Id: user });
  };
  const signal = new AbortController().signal;
  const result = await webLogin(target, signal, request);
  assert.equal(result?.retryCast, undefined);
  const login = result?.login;
  assert.equal(login?.castPlayerId, undefined);
  assert.notEqual(login?.deviceId, client.deviceId);
  assert.equal(login?.server.AccessToken, config.accessToken);
  assert.equal(login?.server.ManualAddress, 'https://media.example/jellyfin');
  user = 'two';
  await assert.rejects(webLogin(target, signal, request), /Unexpected Jellyfin session/);
  user = '';
  assert.equal(await webLogin(target, signal, request), null);
});

test('shared-token login waits for the local controllable session and keeps Web distinct', async () => {
  const castTarget = { ...target, castSession: { isConnected: () => true } };
  const local = { DeviceId: client.deviceId, Client: client.clientName, UserId: config.userId };
  let attempts = 0;
  let webAuth = '';
  const request: typeof fetch = async (url, init) => {
    if (String(url).endsWith('/Initiate')) return new Response(null, { status: 403 });
    if (String(url).endsWith('/Users/Me')) return Response.json({ ServerId: 'test', Id: 'one' });
    attempts++;
    webAuth = new Headers(init?.headers).get('Authorization') ?? '';
    return Response.json([
      { ...local, Id: 'other-user', UserId: 'two' },
      { ...local, Id: 'other-device', DeviceId: 'tv' },
      { ...local, Id: 'other-client', Client: 'Jellyfin Web' },
      { ...local, Id: 'starting', SupportsRemoteControl: false },
      ...(attempts > 1 ? [{ ...local, Id: 'ready', SupportsRemoteControl: true }] : []),
    ]);
  };
  const result = await webLogin(castTarget, new AbortController().signal, request);
  assert.equal(result?.retryCast, undefined);
  const login = result?.login;
  assert.equal(login?.castPlayerId, 'ready');
  assert.notEqual(login?.deviceId, client.deviceId);
  assert.ok(webAuth.includes(`DeviceId="${login?.deviceId}"`));
});

test('a missed cast can retry with the same Web session without signing in again', async () => {
  const castTarget = { ...target, castSession: { isConnected: () => true } };
  let signIns = 0;
  const lookups: (string | null)[] = [];
  const request: typeof fetch = async (url, init) => {
    if (String(url).endsWith('/Initiate')) {
      signIns++;
      return new Response(null, { status: 403 });
    }
    if (String(url).endsWith('/Users/Me')) return Response.json({ ServerId: 'test', Id: 'one' });
    lookups.push(new Headers(init?.headers).get('Authorization'));
    if (lookups.length === 1) return new Response(null, { status: 503 });
    return Response.json([
      { DeviceId: client.deviceId, Client: client.clientName, UserId: 'one', Id: 'laptop' },
    ]);
  };
  const result = await webLogin(castTarget, new AbortController().signal, request);
  assert.ok(result?.retryCast);
  assert.equal(result.login.server.UserId, config.userId);
  assert.equal(result.login.castPlayerId, undefined);
  assert.equal(await result.retryCast(new AbortController().signal), 'laptop');
  assert.equal(signIns, 1);
  assert.equal(lookups[1], lookups[0]);
  assert.ok(lookups[1]?.includes(`DeviceId="${result.login.deviceId}"`));
});
