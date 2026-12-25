/* node test/fill_test.js        the checks of test/fill_cases.js on the stand-in for Excel
   node test/fill_test.js addin  the same and test/real_cases.js through the C# code of the add-in, on a made-up Excel (needs the .NET SDK) */
const fs = require('fs'), path = require('path'), vm = require('vm');
const read = f => fs.readFileSync(path.join(__dirname, '..', f), 'utf8'), store = new Map(), addin = process.argv[2] === 'addin' && require('./addin_host.js');
const w = { console, setTimeout, clearTimeout, performance, addEventListener() {}, UI: {}, Pick: { dmy: d => d.split('-').reverse().join('/') },
  localStorage: { getItem: k => store.get(k) ?? null, setItem: (k, v) => store.set(k, v), removeItem: k => store.delete(k) } };
w.window = w; vm.createContext(w);
if (addin) w.chrome = { webview: addin.webview };
vm.runInContext(read('pane/app.js').match(/^function friendly[\s\S]*?^}/m)[0], w);
for (const f of [...(addin ? [] : ['test/mock-excel.js']), 'pane/bridge.js', 'pane/excel.js', 'pane/auto.js', 'test/fill_cases.js']) vm.runInContext(read(f).replace(/^const (\w+) = \(\(\) =>/m, 'var $1 = (() =>'), w, { filename: f });
(async () => {
  await w.XL.start({ onSelection() {}, onQuote() {}, onGo() {}, onWorkbook() {}, onBusy() {} });
  const said = [await w.fillCases({ where: addin ? 'addin' : 'mock', tell: addin?.tell })];
  if (addin) { vm.runInContext(read('test/real_cases.js'), w, { filename: 'real_cases.js' }); while (!w.caseResult) await new Promise(r => setTimeout(r, 50)); said.push(w.caseResult); }
  console.log(said.join('\n')); process.exit(said.every(x => /^PASS/.test(x)) ? 0 : 1);
})().catch(e => { console.log('CRASH', e.stack); process.exit(1); });
