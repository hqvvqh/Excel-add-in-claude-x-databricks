/* node test/fill_test.js        the checks of test/fill_cases.js and test/edit_cases.js on the stand-in for Excel
   node test/fill_test.js addin  test/fill_cases.js and test/real_cases.js through the C# code of the add-in, on a made-up Excel (needs the .NET SDK)
   node test/fill_test.js excel  all of them on the real Excel of this computer, without the pane. A window of its own that nobody sees.
                                 With "comma" after it: as on a computer that writes 0,5 and =IF(A1;1;2) */
const fs = require('fs'), os = require('os'), path = require('path'), vm = require('vm');
const [, , where = 'mock', ...more] = process.argv, addin = where !== 'mock' && require('./addin_host.js')(where === 'excel', more.includes('comma'));
const read = f => fs.readFileSync(path.join(__dirname, '..', f), 'utf8'), store = new Map();
const w = { console, setTimeout, clearTimeout, performance, addEventListener() {}, UI: {}, Pick: { dmy: d => d.split('-').reverse().join('/') },
  localStorage: { getItem: k => store.get(k) ?? null, setItem: (k, v) => store.set(k, v), removeItem: k => store.delete(k) } };
w.window = w; vm.createContext(w);
if (addin) w.chrome = { webview: addin.webview };
vm.runInContext(read('pane/app.js').match(/^function friendly[\s\S]*?^}/m)[0], w);
const load = f => vm.runInContext(read(f).replace(/^const (\w+) = \(\(\) =>/m, 'var $1 = (() =>'), w, { filename: f });
for (const f of [...(addin ? [] : ['test/mock-excel.js']), 'pane/bridge.js', 'pane/excel.js', 'pane/edit.js', 'pane/check.js', 'pane/ranges.js', 'pane/auto.js', 'test/fill_cases.js', 'test/edit_cases.js', 'test/check_cases.js', 'test/range_cases.js']) load(f);
(async () => {
  await w.XL.start({ onSelection() {}, onQuote() {}, onGo() {}, onWorkbook() {}, onBusy() {} });
  const said = [], only = more.find(x => x !== 'comma'), data = !only || only === 'data';  // e.g. "pivot": only the checks of edit_cases.js with that name, or "data": all except those
  if (data) said.push('Tables: ' + await w.fillCases({ where, tell: where === 'addin' && addin.tell }));
  if (addin && data) { load('test/real_cases.js'); while (!w.caseResult) await new Promise(r => setTimeout(r, 50)); said.push('Hard cases: ' + w.caseResult); }
  const folder = where === 'excel' && fs.mkdtempSync(path.join(os.tmpdir(), 'claude-test-'));
  const budget = folder && (how => { const file = path.join(folder, 'Budget 2027.xlsx'); addin.tell(`!budget ${how} ${file}`); return file; });  // another workbook, see addin/test-excel
  if (only !== 'data' && where !== 'addin') said.push('Edits: ' + await w.editCases({ where, only, budget }));
  if (data && where === 'addin') said.push('Edits: ' + await w.editCases({ where, only: 'goal seek|PowerPoint', tell: addin.tell }));
  if (only !== 'data') said.push('Checks: ' + await w.checkCases({ where, only }));
  if (only !== 'data' && where !== 'addin') said.push('Ranges: ' + await w.rangeCases({ where, only }));
  if (addin && await addin.close()) said.push('Excel: several sheets were left selected together, or it did not close well');
  if (folder) fs.rmSync(folder, { recursive: true, force: true });
  console.log(said.join('\n')); process.exit(said.every(x => /^[^:]+: PASS/.test(x)) ? 0 : 1);
})().catch(async e => { console.log('CRASH', e.stack); if (addin) await addin.close(); process.exit(1); });
