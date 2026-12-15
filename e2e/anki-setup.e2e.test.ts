import assert from 'node:assert/strict';
import test from 'node:test';
import { startE2eSession } from './harness/session';

test(
  'Anki setup applies Lapis and Kiku without writing notes or discarding unrelated edits',
  { timeout: 120_000 },
  async () => {
    const session = await startE2eSession();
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
      await click('.field-row input');
      await search('');
      const saveLabel = "document.getElementById('saveButton').textContent";
      assert.equal(await page.evaluate(saveLabel), 'Save 1');
      await page.evaluate(
        `[...document.querySelectorAll('.category-button')].find(b => b.textContent.startsWith('Mining & Anki')).click()`,
      );
      await click('.setup-entry button');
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
      const before = await page.evaluate(
        'window.configSettingsAPI.getSnapshot().then(s => s.values)',
      );
      await page.evaluate(
        `[...document.querySelectorAll('.anki-setup button')].find(b => b.textContent === 'Test setup').click()`,
      );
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
      }
      await apply();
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
      assert.equal(target.fields.SentenceAudio?.value, '');
      session.anki.models.push('Kiku');
      await click('.setup-entry button');
      await waitForCheck();
      const choose = (label: string, value: string) =>
        page.evaluate(`(() => {
        const select = [...document.querySelectorAll('.anki-setup select')].find(s => s.parentElement.firstChild.textContent === ${JSON.stringify(label)});
        select.value = ${JSON.stringify(value)};
        select.dispatchEvent(new Event('change'));
      })()`);
      await choose('Note type', 'Kiku');
      await waitForCheck();
      assert.equal(await page.evaluate("!!document.querySelector('.setup-delete')"), false);
      await choose('Duplicate field grouping', 'auto');
      assert.equal(
        await page.evaluate("document.querySelector('.setup-delete input').checked"),
        false,
      );
      await apply();
      await click('#saveButton');
      await page.waitFor(`${saveLabel} === 'Save'`, { description: 'saving the pending edit' });
      const values = await page.evaluate<Record<string, unknown>>(
        'window.configSettingsAPI.getSnapshot().then(s => s.values)',
      );
      assert.equal(values[unrelated], false);
      assert.equal(values['ankiConnect.isKiku.enabled'], true);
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
