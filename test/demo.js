/* The pane in a browser without a window, on made-up data (serve.py --demo). For pane_test.js and pictures/make.js.
   Needs Playwright with its Chromium, and Python with the packages of server/requirements.txt (.venv, or the one in PYTHON). */
const { chromium } = require('playwright'), { spawn } = require('child_process'), fs = require('fs'), path = require('path');
const url = 'http://localhost:47831', own = path.join(__dirname, '..', '.venv', 'Scripts', 'python.exe');

/* work(browser, server address), then everything is closed again */
async function demo(work) {
  if (await fetch(url).then(() => true, () => false)) throw 'Port 47831 is in use. Stop the assistant first: setup/stop.ps1';
  const server = spawn(process.env.PYTHON || (fs.existsSync(own) ? own : 'python'), [path.join(__dirname, 'serve.py'), '--demo'], { stdio: ['ignore', 'inherit', 'inherit'] });
  const browser = await chromium.launch();
  try {
    for (let i = 0; ; i++) { try { await fetch(url); break; } catch (e) { if (i > 150) throw e; await new Promise(r => setTimeout(r, 200)); } }
    return await work(browser, url);
  } finally { await browser.close(); server.kill(); }
}

/* Start from a Databricks connection that is there, or not there */
const connect = (page, on) => page.evaluate(async on => {
  const dbx = more => call('databricks', { with: more });
  await dbx({ do: 'forget' });
  if (on) { await dbx({ do: 'token', host: 'adb-1234567890123456.7.azuredatabricks.net', token: 'dapi-good' }); await dbx({ do: 'save', path: '/sql/1.0/warehouses/a', name: 'Finance' }); }
}, on);

/* Two plans of one person, on the first of December 2026 of the pictures. used: how much of the 5-hour limit of the first one */
const plans = (page, used = 37) => page.evaluate(used => {
  const at = t => Date.parse(`2026-12-${t}:00Z`) / 1000, limits = (five, week) => [{ kind: 'five_hour', name: '5-hour limit', percent: five, resets: at('01T10:00') }, { kind: 'seven_day', name: 'Weekly limit', percent: week, resets: at('04T07:00') }];
  const one = (id, name, more) => ({ id, name, short: name.split(',')[0], email: 'lan.nguyen@example.com', use: id === 'main', main: id === 'main', out: false, ...more });
  window.told ||= on.accounts; on.accounts = () => {};  // the server has another clock
  told({ items: [one('main', 'Team plan, Example Co', { limits: limits(used, 28) }), one('a2', 'Pro plan, personal', { limits: limits(12, 8) })] });
}, used);

/* Another workbook that is open with this pane in it: a page next to `page`, which has the name `name`. rows: what is in its only sheet, from A1 */
async function another(page, name, { file, tab, rows }) {
  const other = await page.context().browser().newPage(); await other.goto(url + '/mock'); await other.waitForFunction(() => ready);
  await other.evaluate(async ({ file, tab, rows }) => { const { wb } = Mock, s = wb.sheets[0]; wb.name = file; wb.sheets.length = 1; wb.tables.length = 0; s.cells.clear(); s.name = tab; wb.active = s; await XL.run('write', { sheet: tab, cell: 'A1', values: rows }); Mock.press('workbook'); }, { file, tab, rows });
  await page.evaluate(name => { Mock.wb.name = name; Mock.press('workbook'); }, name); await page.waitForFunction(() => !document.getElementById('linked').hidden);
  return other;
}

module.exports = { demo, connect, plans, another };
