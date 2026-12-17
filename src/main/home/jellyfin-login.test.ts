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
  const login = await webLogin(target, signal, request);
  assert.equal(login?.server.AccessToken, config.accessToken);
  assert.equal(login?.server.ManualAddress, 'https://media.example/jellyfin');
  user = 'two';
  await assert.rejects(webLogin(target, signal, request), /Unexpected Jellyfin session/);
  user = '';
  assert.equal(await webLogin(target, signal, request), null);
});
