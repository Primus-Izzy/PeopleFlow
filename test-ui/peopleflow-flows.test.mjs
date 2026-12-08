// Browser test of PeopleFlow's main flows with real data: setup from the sidebar, adding an employee
// (checklist and welcome email), editing, the Onboard tab, the org chart, headcount, the guarded export,
// deleting, and the Settings dialog. The generic ui.test.mjs only clicks through an empty spreadsheet.
//
// Requires Playwright with Chromium: npx playwright install chromium
import { test } from 'node:test';
import assert from 'node:assert/strict';
import { fileURLToPath } from 'node:url';
import { createAddonRuntime } from '../tools/gas-mock/index.mjs';
import { loadPlaywright, bridgeScript } from '../tools/ui-harness.mjs';

const SRC = fileURLToPath(new URL('../src/', import.meta.url));
const pw = loadPlaywright();
const XSS_NAME = '<img src=x onerror="window.__xss=1">';

/** Open an rt.state.ui entry in Chromium with google.script.run wired to the mock runtime. */
async function openUi(browser, rt, ui, viewport) {
  const page = await browser.newPage({ viewport });
  const errors = [];
  page.on('pageerror', e => errors.push(`page error: ${e.message}`));
  page.on('console', m => m.type() === 'error' && errors.push(`console.error: ${m.text()}`));
  page.on('dialog', d => d.accept().catch(() => {}));
  await page.exposeBinding('__gasCall', async (_source, name, argsJson) => {
    try {
      const value = rt.callFromClient(name, ...JSON.parse(argsJson));
      for (const p of rt.state.clientProblems.splice(0)) errors.push(`unsendable: ${p.problems.join('; ')}`);
      return JSON.stringify({ ok: true, value: value === undefined ? null : value });
    } catch (e) {
      return JSON.stringify({ ok: false, error: e.message });
    }
  });
  await page.exposeBinding('__gasHost', async () => {});
  const bridge = `<script>${bridgeScript(rt.functionNames().filter(n => !n.endsWith('_')))}</script>`;
  await page.setContent(ui.html.replace(/<head[^>]*>/i, m => m + bridge), { waitUntil: 'load' });
  return { page, errors };
}

test('set up, add and edit an employee, send the welcome email, org chart, headcount, export, delete and Settings', { skip: !pw && 'playwright is not installed', timeout: 180000 }, async () => {
  const rt = createAddonRuntime(SRC, { spreadsheet: { name: 'HR', sheets: { Sheet1: [['Notes']] } }, timeZone: 'Pacific/Auckland' });
  rt.open('FULL');
  rt.call('openSidebar');
  const browser = await pw.chromium.launch();
  try {
    const { page, errors } = await openUi(browser, rt, rt.lastUi(), { width: 300, height: 900 });
    const message = () => page.textContent('#message-area');
    const waitMessage = pattern => page.waitForFunction(source => new RegExp(source).test(document.getElementById('message-area').textContent), pattern.source);
    const employees = () => rt.values('Employee Directory').slice(1);

    // First run: set up from the sidebar.
    await page.waitForSelector('#setup-card', { state: 'visible' });
    await page.click('#setup-button');
    await page.waitForFunction(() => document.getElementById('setup-card').style.display === 'none');
    assert.deepEqual(rt.sheetNames(), ['Sheet1', 'Employee Directory']);

    // Add an employee whose name tries to inject markup; the defaults send the welcome email and create the checklist.
    await page.click('.tab[data-tab="add"]');
    assert.ok(await page.isChecked('#sendWelcomeEmail'), 'welcome email is on by default');
    await page.fill('#firstName', 'Ada');
    await page.fill('#lastName', XSS_NAME);
    await page.fill('#email', 'ada@example.com');
    await page.fill('#phone', '0123456789');
    await page.fill('#startDate', '2027-02-01');
    await page.fill('#department', 'R&D');
    await page.fill('#manager', 'Grace Hopper');
    await page.fill('#salary', '55000');
    await page.click('#save-employee-btn');
    await waitMessage(/Welcome email sent to ada@example\.com/);
    assert.match(await message(), /added as EMP000001/);
    assert.equal(employees().length, 1);
    assert.equal(employees()[0][4], '0123456789');
    assert.equal(rt.state.emails.length, 1);
    assert.equal(rt.state.emails[0].service, 'MailApp');
    assert.ok(rt.sheetNames().some(name => name.startsWith('Onboarding - ')), 'the onboarding checklist sheet was created');

    // Clear Form, then add a second employee without email: exactly one more row, and the message says why no email.
    await page.click('#clear-form-btn');
    await page.fill('#firstName', 'Grace');
    await page.fill('#lastName', 'Hopper');
    await page.click('#save-employee-btn');
    await waitMessage(/Welcome email not sent \(no email address was entered\)/);
    assert.equal(employees().length, 2);

    // Directory: the name is shown as text; select, edit and update the same row.
    await page.click('.tab[data-tab="directory"]');
    const item = page.locator('#employee-list .employee-item[data-id="EMP000001"]');
    await item.waitFor();
    assert.ok((await item.textContent()).includes(XSS_NAME), 'the name is shown as text');
    await item.click();
    await page.click('#edit-btn');
    await page.waitForSelector('#form-title:has-text("Edit")');
    assert.equal(await page.inputValue('#salary'), '55000');
    await page.fill('#jobTitle', 'Analyst');
    await page.click('#save-employee-btn');
    await waitMessage(/was updated/);
    assert.equal(employees().length, 2, 'updating adds no row');
    assert.equal(employees()[0][5], 'Analyst');

    // Onboard tab: send the welcome email again.
    await page.click('.tab[data-tab="onboarding"]');
    await page.selectOption('#onboard-employee', 'EMP000001');
    await page.click('#welcome-btn');
    await waitMessage(/Welcome email sent to ada@example\.com\./);
    assert.equal(rt.state.emails.length, 2);

    // Reports tab: headcount, org chart, write to sheet.
    await page.click('.tab[data-tab="reports"]');
    await page.waitForFunction(() => /Employees on record/.test(document.getElementById('headcount-panel').textContent));
    assert.match(await page.textContent('#headcount-panel'), /Hires by year/);
    await page.click('#org-build-btn');
    await page.waitForSelector('#org-tree .org-node');
    assert.match(await page.textContent('#org-summary'), /Manager not found/);
    assert.ok((await page.textContent('#org-tree')).includes(XSS_NAME));
    await page.click('#org-write-btn');
    await waitMessage(/Org chart written to the "Org Chart" sheet/);
    assert.equal(rt.values('Org Chart').length, 3);

    // Export: sensitive columns are unchecked; ticking Salary names it in the confirmation.
    await page.click('#export-btn');
    await page.waitForSelector('#export-column-list input');
    assert.equal(await page.isChecked('.export-column[value="Salary"]'), false);
    assert.equal(await page.isChecked('.export-column[value="Email"]'), true);
    await page.check('.export-column[value="Salary"]');
    await page.click('#export-confirm-btn');
    await waitMessage(/Exported 2 employees to "PeopleFlow Exports"/);
    assert.match(rt.state.alerts.at(-1).prompt, /WILL include these personal fields:\n  Salary/);
    assert.equal(rt.state.created.filter(created => created.type === 'driveFile').length, 1);

    // Delete the selected employee: that row only.
    await page.click('.tab[data-tab="directory"]');
    await page.locator('#employee-list .employee-item[data-id="EMP000002"]').click();
    await page.click('#delete-btn');
    await waitMessage(/was deleted/);
    assert.deepEqual(employees().map(row => row[0]), ['EMP000001']);

    assert.equal(await page.evaluate(() => window.__xss), undefined, 'no injected script ran');
    assert.deepEqual(errors, []);

    // The Settings dialog loads, validates and saves.
    rt.call('openSettings');
    const settings = await openUi(browser, rt, rt.lastUi(), { width: 460, height: 540 });
    await settings.page.waitForFunction(() => !document.getElementById('companyName').disabled);
    await settings.page.fill('#companyName', 'Acme');
    await settings.page.fill('#hrEmail', 'hr@acme.example');
    await settings.page.uncheck('#sendWelcomeEmail');
    await settings.page.click('#save-button');
    await settings.page.waitForSelector('.alert-success');
    assert.deepEqual(rt.callFromClient('getSettings'), { companyName: 'Acme', hrEmail: 'hr@acme.example', sendWelcomeEmail: false, autoCreateOnboarding: true });
    assert.deepEqual(settings.errors, []);
  } finally {
    await browser.close();
  }
});
