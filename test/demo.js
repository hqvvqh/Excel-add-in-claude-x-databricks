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

module.exports = { demo, connect };
