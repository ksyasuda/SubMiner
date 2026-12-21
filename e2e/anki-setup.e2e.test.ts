import assert from 'node:assert/strict';
import test from 'node:test';
import { startE2eSession } from './harness/session';

test(
  'Anki setup applies Lapis and Kiku without writing notes or discarding unrelated edits',
  { timeout: 120_000 },
  async () => {
    const session = await startE2eSession({
      config: { ankiConnect: { isLapis: { enabled: false } } },
    });
    try {
      await session.runAppCommand('--settings');
      const page = await session.openPage('settings/index.html');
      const click = (selector: string) =>
        page.evaluate(`document.querySelector('${selector}').click()`);
      await page.waitFor("document.querySelectorAll('.category-button').length > 2", {
        description: 'settings categories',
      });
      const search = (query: string) =>
        page.evaluate(`(() => {
          const input = document.getElementById('searchInput');
          input.value = ${JSON.stringify(query)};
          input.dispatchEvent(new Event('input'));
        })()`);
      const unrelated = 'subtitleStyle.autoPauseVideoOnHover';
      await search('Pause Video On Hover - Subtitles');
      assert.equal(await page.evaluate("document.querySelector('.field-row input').checked"), true);
      // Hold a focus refresh across setup so its error arrives after the new snapshot.
      const main = await session.mainProcess();
      await main.evaluate(`process.mainModule.require('electron').webContents.getAllWebContents()
        .find(contents => contents.getURL().endsWith('/settings/index.html'))
        .ipc.handleOnce('config:get-settings-snapshot', () => new Promise((_, reject) => {
          globalThis.failRefresh = () => reject(new Error('late refresh'));
        }))`);
      await page.evaluate("window.dispatchEvent(new Event('focus'))");
      await main.waitFor('Boolean(globalThis.failRefresh)', {
        description: 'pending Settings refresh',
      });
      await click('.field-row input');
      await search('');
      const saveLabel = "document.getElementById('saveButton').textContent";
      assert.equal(await page.evaluate(saveLabel), 'Save 1');
      // The first-run shortcut must use the existing Settings draft, even from another category.
      await session.runAppCommand('--setup');
      const setup = await session.openPage('data:text/html');
      await setup.evaluate("document.querySelector('[onclick*=open-anki-setup]').click()");
      await page.waitFor("document.querySelector('dialog.anki-setup[open]') !== null", {
        description: 'Set up Anki opens the assistant directly',
      });
      const status = "document.querySelector('.anki-setup [role=status]')";
      async function waitForCheck() {
        await page.waitFor(
          `${status}.classList.contains('error') || !document.querySelector('.anki-setup .primary-button').disabled`,
          { description: 'Anki setup' },
        );
        assert.equal(
          await page.evaluate(`${status}.classList.contains('error')`),
          false,
          await page.evaluate<string>(`${status}.textContent`),
        );
      }
      await waitForCheck();
      const mappingDetails = "document.querySelector('.setup-mappings')";
      const advanced = "document.querySelector('.setup-advanced')";
      assert.equal(await page.evaluate(`${mappingDetails}.open || ${advanced}.open`), false);
      assert.match(
        await page.evaluate<string>(
          "document.querySelector('.setup-destination label:last-child option:checked').textContent",
        ),
        /Lapis .*recommended/,
      );
      assert.match(
        await page.evaluate<string>("document.querySelector('.setup-sources').textContent"),
        /Yomitan.*Word.*SubMiner.*Sentence audio.*Screenshot/,
      );
      const before = await page.evaluate(
        'window.configSettingsAPI.getSnapshot().then(s => s.values)',
      );
      const setupButton = (name: string) =>
        `[...document.querySelectorAll('.anki-setup button')].find(b => b.textContent === ${JSON.stringify(name)})`;
      // Another discovery invalidates the current preview. Refresh is the recovery path.
      await page.evaluate("window.configSettingsAPI.ankiSetup({ action: 'discover' })");
      await page.evaluate(`${setupButton('Test setup')}.click()`);
      await page.waitFor(`${status}.classList.contains('error')`, { description: 'stale preview' });
      assert.match(await page.evaluate<string>(`${status}.textContent`), /Refresh/);
      assert.equal(
        await page.evaluate(
          `${setupButton('Test setup')}.disabled && ${setupButton('Apply')}.disabled`,
        ),
        true,
      );
      await page.evaluate(`${setupButton('Refresh')}.click()`);
      await waitForCheck();
      await page.evaluate(`${mappingDetails}.open = true`);
      const rows = await page.evaluate<Record<string, string[]>>(`Object.fromEntries(
        [...${mappingDetails}.querySelectorAll('.setup-row')].map(row => [
          row.querySelector('label > span').textContent,
          [row.querySelector('option:checked, output').textContent, row.querySelector(':scope > span').textContent],
        ])
      )`);
      assert.deepEqual(rows.Expression, ['{expression}', 'Yomitan']);
      assert.deepEqual(rows.ExpressionAudio, ['{audio}', 'Yomitan']);
      assert.deepEqual(rows.Sentence, ['Sentence', 'SubMiner']);
      assert.deepEqual(rows.SentenceAudio, ['Sentence Audio', 'SubMiner']);
      assert.deepEqual(rows.Picture, ['Picture', 'SubMiner']);
      assert.deepEqual(rows.IsWordAndSentenceCard, ['x', 'SubMiner']);
      assert.deepEqual(rows.IsClickCard, ['Blank', 'SubMiner']);
      const glossary = `[...${mappingDetails}.querySelectorAll('select')].find(select => select.labels[0].firstChild.textContent === 'Glossary')`;
      const groups = await page.evaluate<Record<string, string[]>>(`Object.fromEntries(
        [...${glossary}.querySelectorAll('optgroup')].map(group => [
          group.label, [...group.children].map(option => option.textContent),
        ])
      )`);
      assert.deepEqual(Object.keys(groups), ['Yomitan', 'SubMiner', 'Other']);
      assert.deepEqual(groups.SubMiner, ['Sentence', 'Sentence Audio', 'Picture', 'Metadata']);
      assert.ok(groups.Other?.includes('Leave blank'));
      const markers = groups.Yomitan!;
      assert.equal(markers.filter((marker) => marker === '{expression}').length, 1);
      assert.ok(!markers.includes('{sentence}'));
      assert.ok(markers.includes('{glossary-brief}'));
      assert.ok(markers.includes('{single-glossary-subminer-e2e-fixture}'));
      await page.evaluate(`(() => {
        const select = ${glossary};
        select.value = '{glossary-brief}';
        select.dispatchEvent(new Event('change'));
      })()`);
      assert.equal(await page.evaluate(`${glossary}.value`), '{glossary-brief}');
      await page.evaluate(`${setupButton('Test setup')}.click()`);
      await waitForCheck();
      assert.match(await page.evaluate<string>(`${status}.textContent`), /Passed/);
      assert.deepEqual(
        await page.evaluate('window.configSettingsAPI.getSnapshot().then(s => s.values)'),
        before,
      );
      async function apply() {
        await click('.anki-setup .primary-button');
        await page.waitFor(`!${status} || ${status}.classList.contains('error')`, {
          description: 'saving Anki setup',
        });
        assert.equal(await page.evaluate(`${status}?.textContent ?? ''`), '');
        assert.equal(await page.evaluate(saveLabel), 'Save 1');
        const banner = await page.evaluate<string>(
          "document.getElementById('statusBanner').textContent",
        );
        assert.match(banner, /Anki setup saved/);
        assert.doesNotMatch(banner, /restart/i);
      }
      await apply();
      await main.evaluate('globalThis.failRefresh(); true');
      // Wait for a second IPC round trip before checking the banner.
      await page.evaluate('window.configSettingsAPI.getSnapshot().then(() => true)');
      assert.match(
        await page.evaluate<string>("document.getElementById('statusBanner').textContent"),
        /Anki setup saved/,
      );
      const target = await page.evaluate<{
        model: string;
        enabled: boolean;
        fields: Record<string, { value: string }>;
      }>(
        `window.configSettingsAPI.ankiSetup({ action: 'discover' }).then(r => r.discovery.target)`,
      );
      assert.equal(target.enabled, true);
      assert.equal(target.model, 'Lapis');
      assert.equal(target.fields.ExpressionAudio?.value, '{audio}');
      assert.equal(target.fields.Sentence?.value, '{sentence}');
      assert.equal(target.fields.SentenceAudio?.value, '');
      assert.equal(target.fields.Glossary?.value, '{glossary-brief}');
      assert.equal(target.fields.IsWordAndSentenceCard?.value, 'x');
      session.anki.models.push('Kiku', 'Custom note');
      await click('.setup-entry button');
      await waitForCheck();
      const choose = (label: string, value: string) =>
        page.evaluate(`(() => {
        const select = [...document.querySelectorAll('.anki-setup select')].find(s => s.parentElement.firstChild.textContent === ${JSON.stringify(label)});
        select.value = ${JSON.stringify(value)};
        select.dispatchEvent(new Event('change'));
      })()`);
      await choose('Note type', 'Custom note');
      await waitForCheck();
      assert.equal(await page.evaluate(`${mappingDetails}.open && ${advanced}.open`), true);
      await choose('Note type', 'Kiku');
      await waitForCheck();
      assert.equal(await page.evaluate(`${mappingDetails}.open || ${advanced}.open`), false);
      await page.evaluate(`${mappingDetails}.open = ${advanced}.open = true`);
      await choose('Word card mode', 'none');
      await choose('IsClickCard', '{glossary-brief}');
      await choose('Word card mode', 'click');
      const flags = `[...${mappingDetails}.querySelectorAll('output')].map(output => output.value)`;
      assert.deepEqual(await page.evaluate(flags), ['Blank', 'x', 'Blank', 'Blank']);
      await choose('Word card mode', 'none');
      assert.deepEqual(await page.evaluate(flags), []);
      assert.equal(
        await page.evaluate(`[...${mappingDetails}.querySelectorAll('select')].find(
          select => select.labels[0].firstChild.textContent === 'IsClickCard'
        ).value`),
        '{glossary-brief}',
      );
      await choose('Word card mode', 'audio');
      assert.deepEqual(await page.evaluate(flags), ['Blank', 'Blank', 'Blank', 'x']);
      assert.equal(await page.evaluate("!!document.querySelector('.setup-delete')"), false);
      await choose('Duplicate field grouping', 'auto');
      assert.equal(
        await page.evaluate("document.querySelector('.setup-delete input').checked"),
        false,
      );
      await apply();
      const savedFlags =
        await page.evaluate(`window.configSettingsAPI.ankiSetup({ action: 'discover' })
        .then(r => ['IsWordAndSentenceCard', 'IsClickCard', 'IsSentenceCard', 'IsAudioCard']
          .map(name => r.discovery.target.fields[name].value))`);
      assert.deepEqual(savedFlags, ['', '', '', 'x']);
      await click('#saveButton');
      await page.waitFor(`${saveLabel} === 'Save'`, { description: 'saving the pending edit' });
      const values = await page.evaluate<Record<string, unknown>>(
        'window.configSettingsAPI.getSnapshot().then(s => s.values)',
      );
      assert.equal(values[unrelated], false);
      assert.equal(values['ankiConnect.isKiku.enabled'], true);
      assert.equal(values['ankiConnect.lapisKiku.wordCardKind'], 'audio');
      assert.equal(values['ankiConnect.isLapis.enabled'], false);
      assert.equal(values['ankiConnect.isKiku.fieldGrouping'], 'auto');
      assert.equal(values['ankiConnect.isKiku.deleteDuplicateInAuto'], false);
      assert.equal(
        session.anki.requests.some((r) =>
          ['addNote', 'addNotes', 'updateNoteFields', 'deleteNotes'].includes(r.action),
        ),
        false,
      );
    } finally {
      await session.dispose();
    }
  },
);
