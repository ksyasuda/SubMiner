// Called by the isolated app-entry smoke for each bundled backend.
const { app, BrowserWindow, dialog } = require('electron');
const assert = require('node:assert/strict');
const path = require('node:path');
const fs = require('node:fs');
const { setTimeout: delay } = require('node:timers/promises');
const { writeStoredZip } = require('../dist/shared/stored-zip.js');

async function waitFor(read, description) {
  for (let i = 0; i < 150; i++) {
    const value = await read();
    if (value) return value;
    await delay(100);
  }
  throw new Error('Timed out waiting for ' + description);
}

module.exports = async function checkOnboarding(profile, backend, targetSession) {
  const root = process.cwd();
  const fixture = (title, bank, entries) => {
    const file = path.join(profile, title + '.zip');
    writeStoredZip(file, [
      {
        name: 'index.json',
        data: Buffer.from(
          JSON.stringify({
            title,
            revision: '1',
            format: 3,
            ...(title.startsWith('Jitendex')
              ? { indexUrl: 'https://jitendex.org/static/yomitan.json' }
              : {}),
          }),
        ),
      },
      { name: bank + '.json', data: Buffer.from(JSON.stringify(entries)) },
    ]);
    return file;
  };
  const ranks = fixture('Jiten', 'term_meta_bank_1', [['猫', 'freq', 42]]);
  const terms = fixture('Jitendex.org [2026-01-01]', 'term_bank_1', [
    ['猫', 'ねこ', '', '', 0, ['cat'], 1, ''],
  ]);
  const jmdict = fixture('JMdict [2026-01-01]', 'term_bank_1', [
    ['食べる', 'たべる', '', '', 0, ['to eat'], 1, ''],
  ]);
  dialog.showOpenDialog = async () => ({ canceled: false, filePaths: [ranks] });
  let downloads = 0;
  let failJMdict = true;
  let releaseDownload;
  const downloadGate = new Promise((resolve) => {
    releaseDownload = resolve;
  });
  const serve = async (url) => {
    if (url.endsWith('/JMdict_english.zip')) {
      if (failJMdict) return new Response(null, { status: 503 });
      return new Response(fs.readFileSync(jmdict));
    }
    if (!url.endsWith('/jitendex-yomitan.zip')) return new Response(null, { status: 404 });
    downloads++;
    if (downloads === 1) {
      await downloadGate;
      return new Response('unavailable', { status: 503 });
    }
    return new Response(fs.readFileSync(terms), {
      headers: { 'Content-Type': 'application/zip', 'Access-Control-Allow-Origin': '*' },
    });
  };
  globalThis.fetch = async (url) => serve(String(url));
  if (backend === 'hachidori')
    targetSession.protocol.handle('https', (request) => serve(request.url));
  app.emit('second-instance', {}, [process.execPath, root, '--settings'], root);
  const settings = await waitFor(
    () =>
      BrowserWindow.getAllWindows().find(
        (w) =>
          w.webContents.getURL().includes('/settings/index.html') && !w.webContents.isLoading(),
      ),
    'SubMiner Settings',
  );
  await waitFor(
    () =>
      settings.webContents.executeJavaScript(`
    [...document.querySelectorAll('.category-button')].find(b=>b.textContent.includes('Integrations'))?.click();
    !![...document.querySelectorAll('button')].find(b=>b.textContent==='Open dictionary setup')
  `),
    'dictionary setup shortcut',
  );
  await settings.webContents.executeJavaScript(
    `[...document.querySelectorAll('button')].find(b=>b.textContent==='Open dictionary setup').click()`,
  );
  const setup = await waitFor(
    () =>
      BrowserWindow.getAllWindows().find(
        (w) => w.getTitle().includes('First-Run Setup') && !w.webContents.isLoading(),
      ),
    'setup window',
  );
  const run = (code) => setup.webContents.executeJavaScript(code);
  setup.setContentSize(720, 480);
  await delay(150);
  const status = () => run("document.querySelector('#setup-status')?.innerText || ''");
  const waitForStatus = async (text) => {
    try {
      await waitFor(async () => (await status()).includes(text), text);
    } catch (error) {
      console.error(await status());
      throw error;
    }
  };
  await waitForStatus('Install selected');
  const recommendationsOpen = () => run("document.querySelector('.dictionary-options').open");
  assert.equal(await recommendationsOpen(), true);
  const finishDisabled = () => run("document.querySelector('[onclick*=finish]').disabled");
  assert.equal(await finishDisabled(), true);
  assert.equal(
    await run("document.querySelector('#setup-status button').textContent"),
    'Install selected',
  );
  assert.deepEqual(
    await run("[...document.querySelectorAll('input:checked[name=id]')].map(i=>i.value)"),
    ['jitendex', 'jiten'],
  );
  assert.equal(
    await run(
      "[...document.querySelectorAll('#setup-status button')].every(button=>button.getBoundingClientRect().bottom <= innerHeight)",
    ),
    true,
  );
  await run("document.querySelector('[onclick*=import-dictionary]').click()");
  await waitForStatus('Jiten installed.');
  await waitForStatus('Frequency only');
  assert.equal(await finishDisabled(), true);
  assert.equal(await run("document.querySelector('[value=jiten]').disabled"), true);
  await run("document.querySelector('.dictionary-options button[type=submit]').click()");
  await waitFor(() => downloads === 1, 'pending Jitendex download');
  try {
    assert.equal(
      await run("document.querySelector('[onclick*=open-config-settings]').disabled"),
      false,
    );
    assert.equal(
      await run(
        "Array.from(document.querySelectorAll('main button:enabled')).every(b => b.getAttribute('onclick')?.includes('open-config-settings') || b.getAttribute('onclick')?.includes('open-anki-setup'))",
      ),
      true,
    );
  } finally {
    releaseDownload();
  }
  await waitForStatus('Retry Jitendex');
  assert.equal(await finishDisabled(), true);
  assert.equal(await run("document.querySelectorAll('[data-dictionary-busy]').length"), 0);
  await run(
    "document.querySelector('.dictionary-options [onclick*=install-dictionaries]').click()",
  );
  await waitForStatus('Jitendex.org [2026-01-01] installed.');
  await waitForStatus('Found a definition for 猫');
  assert.equal(await finishDisabled(), false);
  assert.equal(await recommendationsOpen(), false);
  assert.equal(await run("!!document.querySelector('.dictionary-options + .actions')"), true);
  assert.equal(
    await run("document.querySelector('#setup-status button.primary').textContent"),
    'Finish setup',
  );
  assert.equal(downloads, 2);
  assert.equal(await run("document.querySelector('[value=jitendex]').disabled"), true);
  // Simulate turning definitions off in the backend, then repair from setup.
  const parser = BrowserWindow.getAllWindows().find(
    (w) =>
      !w.isVisible() &&
      w.webContents.session === targetSession &&
      w.webContents.getURL().endsWith(backend === 'yomitan' ? '/search.html' : '/settings.html'),
  );
  assert.ok(parser);
  if (backend === 'hachidori') {
    // A confirmation for a host that has since been unlinked must never fall
    // through to this local library, even for an in-progress upload.
    const rejected = await parser.webContents.executeJavaScript(`Promise.all(
      ['hd_setup_install', 'enable-dictionary', 'hd_import_begin', 'hd_import_chunk', 'hd_import_commit']
        .map(type => chrome.runtime.sendMessage({
          target: 'subminer-dictionary-setup', type, requestId: crypto.randomUUID(),
          destination: { address: 'localhost:8771', name: 'Former host' },
        }))
    )`);
    for (const reply of rejected) {
      assert.equal(reply.ok, false);
      assert.match(reply.error, /destination changed/);
    }
  }
  await parser.webContents.executeJavaScript(`(async () => {
    const invoke = (action, params) => new Promise((resolve,reject) => {
      const send = globalThis.__subminerDictionarySendMessage ?? chrome.runtime.sendMessage.bind(chrome.runtime);
      send({action,params}, reply=>reply.error ? reject(Error(reply.error.message)) : resolve(reply.result));
    });
    const value = await invoke('optionsGetFull');
    const dictionaries = value.profiles[value.profileCurrent].options.dictionaries;
    dictionaries.find(d=>d.name.startsWith('Jitendex')).enabled=false;
    await invoke('setAllSettings',{value,source:'smoke'});
  })()`);
  await run("document.querySelector('[onclick*=refresh]').click()");
  await waitForStatus('Term dictionaries are disabled');
  assert.equal(await finishDisabled(), true);
  assert.equal(await recommendationsOpen(), true);
  await run("document.querySelector('select[name=dictionary]').form.requestSubmit()");
  await waitForStatus('Found a definition for 猫');
  assert.equal(await finishDisabled(), false);
  await run("document.querySelector('.dictionary-options summary').click()");
  await waitForStatus('Install selected');
  await run("document.querySelector('[value=jmdict]').click()");
  await run("document.querySelector('.dictionary-options button[type=submit]').click()");
  await waitForStatus('Retry JMdict');
  assert.equal(await finishDisabled(), false);
  assert.equal(await recommendationsOpen(), true);
  failJMdict = false;
  await run(
    "document.querySelector('.dictionary-options [onclick*=install-dictionaries]').click()",
  );
  await waitForStatus('JMdict [2026-01-01] installed.');
  await waitForStatus('Found a definition for 食べる');
  assert.equal(await recommendationsOpen(), false);
  assert.equal(await run("document.querySelector('[value=jmdict]').disabled"), true);
  assert.equal(await run("document.querySelector('[value=jitendex]').disabled"), true);
  assert.equal(downloads, 2);
  console.log(
    'PASS ' +
      backend +
      ' settings shortcut, short setup, ZIP, frequency-only diagnosis, mock recommendation, enable and real lookup',
  );
};
