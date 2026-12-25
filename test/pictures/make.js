/* Makes the pictures of the README and the guides again:   node test/pictures/make.js [name ...]
   The pane in them is the real page on made-up data. The windows around it are drawn, see windows.js.
   Needs what test/demo.js needs, and sharp:   npm install --no-save playwright sharp */
const fs = require('fs'), path = require('path'), sharp = require('sharp'), { demo, connect } = require('../demo.js'), W = require('./windows.js');
const OUT = path.join(__dirname, '../../docs/images'), only = process.argv.slice(2), { mark, svg } = W;

/* ---------- the made-up workbook ---------- */
const MONTH = [['North', 'Chairs', 14820, 14200], ['North', 'Desks', 12640, 12300], ['North', 'Lamps', 10910, 10700], ['Centre', 'Chairs', 9480, 9300], ['Centre', 'Desks', 8750, 8600],
  ['Centre', 'Lamps', 7330, 7400], ['South', 'Chairs', 15930, 15600], ['South', 'Desks', 13260, 13400], ['South', 'Lamps', 8920, 12500]];
const REGIONS = ['North', 'Centre', 'South'], total = (i, region) => MONTH.filter(r => !region || r[0] === region).reduce((sum, r) => sum + r[i], 0);
const pct = (a, b) => `${a < b ? '−' : '+'}${(Math.abs(a / b - 1) * 100).toFixed(1)}%`, num = v => v.toLocaleString('en-US');
const HEADERS = ['Region', 'Category', 'Net sales', 'Budget', 'Difference', '%'], row = r => [...r, r[2] - r[3], pct(r[2], r[3])];
const cells = { A1: ['Net sales against budget, November 2026', 'title'] };
[HEADERS, ...MONTH.map(row), ['Total', '', ...row(['', '', total(2), total(3)]).slice(2)]].forEach((r, i) => r.forEach((v, j) => {
  cells['ABCDEF'[j] + (i + 3)] = [typeof v === 'number' && v < 0 ? '−' + num(-v) : v, [i ? i === 10 ? 'sum' : i % 2 ? '' : 'band' : 'h', j > 1 ? 'n' : '', i && j > 3 && String(v)[0] !== '+' && (v < 0 || v[0] === '−') && i !== 10 && r[0] === 'South' && r[1] === 'Lamps' ? 'bad' : ''].join(' ')];
}));
const COLS = [82, 92, 84, 84, 88, 68, 98, 98, 98], south = { net: total(2, 'South'), budget: total(3, 'South') }, baby = MONTH[8];
const chart = (left, top) => W.columns({ title: 'Net sales against budget', names: REGIONS, series: [{ name: 'Net sales', values: REGIONS.map(r => total(2, r)) }, { name: 'Budget', values: REGIONS.map(r => total(3, r)) }], note: ['', '', pct(south.net, south.budget)], width: 498, height: 218, left, top });

/* ---------- the pane ---------- */
let browser, url;
async function pane(width, height, work, { on = true, arg } = {}) {
  const page = await browser.newPage({ viewport: { width, height }, deviceScaleFactor: 2, timezoneId: 'UTC', locale: 'en-GB', reducedMotion: 'reduce' });
  page.on('pageerror', e => { throw e; });
  await page.clock.setFixedTime(new Date('2026-12-01T08:02:00Z'));
  await page.goto(url + '/mock'); await page.waitForFunction(() => ready); await connect(page, on);
  await page.evaluate(async ({ month, headers }) => {  // the workbook of the pictures in place of the one of the tests
    document.documentElement.style.setProperty('--serif', 'Georgia, Gelasio, serif');  // the free look-alike, for computers without Georgia
    const { wb } = Mock, sheet = (name, rows, at = 0) => { const s = { name, cells: new Map(), charts: [], visibility: 'Visible', locked: false }; rows.forEach((r, i) => r.forEach((x, j) => x !== '' && s.cells.set((at + i) * 20000 + j, { x, nf: 'General' }))); wb.sheets.push(s); return s; };
    Object.assign(wb, { name: 'Sales report.xlsx', sheets: [], tables: [] });
    const main = sheet('November', [headers.slice(0, 4), ...month], 2);
    const table = (tab, name, head, first) => { const s = sheet(tab, [head, first]); wb.tables.push({ name, s, r: 0, c: 0, nr: 2, nc: head.length }); };
    table('Regions', 'tblRegions', ['Month', 'Region', 'Category', 'Net sales'], ["'2026-10", 'North', 'Chairs', 14110]); table('Daily', 'tblDaily', ['Date', 'Region', 'Net sales'], [46326, 'North', 1240]); table('Orders', 'tblOrders', ['Date', 'Region', 'Category', 'Net sales', 'Quantity'], [46326, 'North', 'Desks', 310.5, 2]);
    wb.active = main; wb.sel = { s: main, r: 3, c: 0, nr: 1, nc: 1 };
    window.talk = (...lines) => {
      clearLog(); busy = true;
      for (const [who, a, b] of lines) {
        if (who === 'me') addMine(a, b || []);
        if (who === 'tool') on.tool({ id: a, name: a, input: b });
        if (who === 'say') { on.block({ kind: 'text' }); on.text({ text: a }); }
        if (who === 'change') UI.changed({ text: a, ref: b, undo: async () => {} });
      }
    };
    window.choose = (r, c, nr, nc) => Excel.run(async ctx => { ctx.workbook.worksheets.getItem('November').getRangeByIndexes(r, c, nr, nc).select(); await ctx.sync(); });
    window.frames2 = () => new Promise(r => requestAnimationFrame(() => requestAnimationFrame(r)));
    window.until = async f => { while (!f()) await new Promise(r => setTimeout(r, 20)); };
    await choose(3, 0, 1, 1);
  }, { month: MONTH, headers: HEADERS });
  await work(page, arg);
  await page.evaluate(() => { document.activeElement?.blur(); $('toast').className = ''; $('toast').hidden = true; return frames2(); }); await page.waitForTimeout(120);
  const png = await page.screenshot(); await page.close();
  return 'data:image/png;base64,' + png.toString('base64');
}
const page = (width, height, work, more) => pane(width, height, p => p.evaluate(work, more?.arg), more);

/* ---------- the pictures ---------- */
const QUESTION = 'Which region missed its budget, and why?';
const ANSWER = `**South** is the only region below budget: ${num(south.budget - south.net)} short, or ${pct(south.net, south.budget).slice(1)}. The gap is **Lamps**, ${num(baby[3] - baby[2])} under budget (\`November!E12\`).

| Region | Net sales | vs budget |
|---|---|---|
${REGIONS.map(r => `| ${r} | ${num(total(2, r))} | ${pct(total(2, r), total(3, r))} |`).join('\n')}`;

const ZIP = 'claude-x-databricks-main';
const alone = (src, w) => ({ html: W.pane(src, w, 'alone'), bare: true });
const steps = (list, w) => ({ html: list.map((src, i) => `<div class="step"><span class="no">${i + 1}</span>${W.pane(src, w, 'alone')}</div>`).join('') });
const jobs = async run => {  // three auto tables, in the page
  for (const [name, value] of [['from_date', 'prev_month_start'], ['to_date', 'prev_month_end']]) await XL.saveParam({ name, type: 'date', value });
  const from = 'from main.sales.orders where order_date between :from_date and :to_date', job = (key, name, table, sql, map) => XL.saveJob({ key, name, table, sql, map, mode: 'key', keys: [Object.values(map)[0]] });
  await job('a', 'Sales by region', 'tblRegions', `select substr(order_date, 1, 7) as month, region, category, round(sum(net_sales)) as net_sales ${from} group by 1, 2, 3`, { month: 'Month', region: 'Region', category: 'Category', net_sales: 'Net sales' });
  await job('b', 'Daily sales', 'tblDaily', `select order_date, region, round(sum(net_sales)) as net_sales ${from} group by 1, 2`, { order_date: 'Date', region: 'Region', net_sales: 'Net sales' });
  await job('c', 'Orders of the month', 'tblOrders', `select * ${from}`, { order_date: 'Date', region: 'Region', category: 'Category', net_sales: 'Net sales', quantity: 'Quantity' });
  tab('data'); await Auto.show();
  if (run) { $('run-all').click(); await until(() => !Auto.isRunning()); $('auto-log').replaceChildren(); await Auto.show(); }
};
const SQL = `SELECT substr(order_date, 1, 7) AS month,
  region, category,
  SUM(net_sales) AS net_sales
FROM main.sales.orders
WHERE order_date BETWEEN :from_date AND :to_date
GROUP BY 1, 2, 3`;
const HOST = 'https://adb-1234567890123456.7.azuredatabricks.net/sql/warehouses';
/* "Connect to Databricks" up to the given point, in the page */
const connecting = async ({ way, says, host, token, go, list, path }) => {
  await fetch(`/fake?says=${says || 'yes'}&no_list=${path ? 'True' : 'False'}`); tab('data'); Dbx.open(way);
  const page = $('connect'), fill = (i, v) => { i.value = v; i.dispatchEvent(new Event('input')); }, inputs = () => [...page.querySelectorAll('.line input')];
  fill(inputs()[0], host); if (token) fill(inputs()[1], token);
  if (go) { page.querySelector('.btn.main').click(); await until(() => path ? !page.querySelector('fieldset') : list ? page.querySelector('select') : page.querySelector('.going')); }
  if (path) fill(inputs()[0], path);
  await frames2(); page.scrollTop = 0;
};
const FLOW = {
  en: { you: ['Your computer', 'Excel and Claude x Databricks'], db: ['Databricks', 'Your company’s data. The add-in can only read it, with your own rights.'], ai: ['Claude', 'Your own Claude account answers your questions.'],
    rows: 'Rows for your tables go straight into Excel', ask: 'Your queries', send: 'Your question, and the cells needed to answer it', back: 'Answers, and changes that you approve',
    stays: ['Rows that auto tables load', 'Your Databricks sign-in, encrypted', 'Your settings'], kept: 'Stays here:' },
  vi: { you: ['Máy tính của bạn', 'Excel và Claude x Databricks'], db: ['Databricks', 'Dữ liệu của công ty bạn. Add-in chỉ đọc được, và chỉ trong quyền của bạn.'], ai: ['Claude', 'Tài khoản Claude của chính bạn trả lời câu hỏi.'],
    rows: 'Dữ liệu cho các bảng đi thẳng vào Excel', ask: 'Câu truy vấn của bạn', send: 'Câu hỏi của bạn, và các ô cần để trả lời', back: 'Câu trả lời, và các thay đổi bạn đã đồng ý',
    stays: ['Dữ liệu mà Auto tables tải về', 'Đăng nhập Databricks, đã mã hóa', 'Các cài đặt của bạn'], kept: 'Ở lại máy này:' },
};
const flow = t => {
  const to = svg('140 10', '<path d="M1 5h136M131 1l6 4-6 4"/>', 'preserveAspectRatio="none"'), from = svg('140 10', '<path d="M139 5H3M9 1L3 5l6 4"/>', 'preserveAspectRatio="none"');
  return { html: `<div class="flow"><div class="node">${svg('30 30', '<ellipse cx="15" cy="7" rx="10" ry="4"/><path d="M5 7v16c0 2.200 4.500 4 10 4s10-1.800 10-4V7M5 15c0 2.200 4.500 4 10 4s10-1.800 10-4"/>')}<b>${t.db[0]}</b><p>${t.db[1]}</p></div>
    <div class="way"><div>${t.ask}${from}</div><div>${t.rows}${to}</div></div>
    <div class="node you">${W.ICON}<b>${t.you[0]}</b><p>${t.you[1]}</p><p>${t.kept}</p><ul>${t.stays.map(x => `<li>${x}</li>`).join('')}</ul></div>
    <div class="way"><div>${t.send}${to}</div><div>${t.back}${from}</div></div>
    <div class="node">${svg('30 30', '<path d="M5 6h20a2 2 0 012 2v12a2 2 0 01-2 2H14l-6 5v-5H5a2 2 0 01-2-2V8a2 2 0 012-2z"/><path d="M9 12h12M9 16.500h8"/>')}<b>${t.ai[0]}</b><p>${t.ai[1]}</p></div></div>` };
};

const PICTURES = {
  /* what it does */
  async overview() {
    const height = 636, src = await page(372, height - 31, async ({ q, a }) => {
      talk(['me', q], ['tool', 'excel_overview', {}], ['tool', 'excel_read', { sheet: 'November', range: 'A3:F13' }], ['say', a], ['me', 'Show it in a chart below the table'], ['change', 'Added chart “Net sales against budget”', 'November!A15:F27']); finish(); await frames2();
    }, { arg: { q: QUESTION, a: ANSWER } });
    return { html: W.excel({ title: 'Sales report.xlsx', name: 'A4', formula: 'North', width: 1120, height, tab: 'November', body: W.sheet({ cols: COLS, rows: 31, cells, sel: [0, 3, 0, 3], inner: chart(30, 306) }), side: W.pane(src, 372) }) };
  },
  async approve() {
    return alone(await page(372, 566, async values => {
      talk(['me', 'Raise every budget by 3%'], ['tool', 'excel_read', { sheet: 'November', range: 'D3:D12' }]);
      XL.run('write', { sheet: 'November', cell: 'D4', values }); await until(() => document.querySelector('#log .card')); closeSteps(); await frames2();
    }, { arg: MONTH.map(r => [Math.round(r[3] * 1.03)]) }), 372);
  },
  'auto-tables': async () => alone(await page(372, 566, jobs, { arg: true }), 372),
  'two-ways': async () => alone(await page(372, 566, async () => { tab('data'); await frames2(); }, { on: false }), 372),
  'data-flow.en': async () => flow(FLOW.en),
  'data-flow.vi': async () => flow(FLOW.vi),

  /* installing */
  async unblock() {
    const f = (k, v) => `<span>${k}</span><div>${v}</div>`;
    return { html: W.dialog(`${ZIP}.zip Properties`, 372, `<div class="body" style="background:#fff;margin:10px 12px 0;border:1px solid #DDD"><div class="field">${f('Type of file:', 'Compressed (zipped) Folder')}${f('Location:', 'C:\\Users\\you\\Downloads')}</div><div class="line"></div>
      <div class="field">${f('Security:', `This file came from another computer and might be blocked to help protect this computer.<div style="margin-top:9px">${mark(1, `<span style="display:flex;gap:7px;align-items:center;padding:0 3px">${W.TICK}Unblock</span>`)}</div>`)}</div></div><div class="btns">${mark(2, W.button('OK', 'main'))}${W.button('Cancel')}${W.button('Apply')}</div>`) };
  },
  async install() {
    const list = [...['addin', 'docs', 'pane', 'server', 'setup'].map(n => [W.FOLDER, n, 'File folder']), [W.ICON, 'Claude x Databricks', 'Microsoft Excel XLL Add-In'], [W.SCRIPT, 'Install', 'Windows Command Script'], [W.FILE, 'LICENSE', 'File'], [W.FILE, 'README.md', 'MD File'], [W.SCRIPT, 'Uninstall', 'Windows Command Script']];
    return { html: `<div class="win" style="width:440px;background:#fff">${W.bar(ZIP, W.CTL, W.FOLDER)}<div style="border-top:1px solid #E3E3E3;padding-bottom:6px">${W.files(list, 'Install')}</div></div>
      <div class="win console" style="width:596px"><div class="bar"><b>Claude x Databricks - install</b><i></i>${W.CTL}</div><pre>1/4  Python
2/4  Packages (the first time this takes a few minutes)
3/4  Excel and the Start menu
4/4  Starting the assistant

<em>Done. Now add it to Excel. You do this only once:</em>
  1. In Excel: File > Options > Add-ins. At the bottom,
     next to "Excel Add-ins", click Go...
  2. Click Browse..., paste this path and press Enter:
     <u>C:\\Users\\you\\${ZIP}\\Claude x Databricks.xll</u>
  3. Click OK. "Claude x Databricks" is now on the Home tab,
     and stays there.
     (The path is already copied: press Ctrl+V.)</pre></div>` };
  },
  async options() {
    const side = ['General', 'Formulas', 'Data', 'Proofing', 'Save', 'Language', 'Accessibility', 'Advanced', 'Customize Ribbon', 'Quick Access Toolbar', 'Add-ins', 'Trust Center'];
    const names = [['Analysis ToolPak', 'Excel Add-in'], ['Analysis ToolPak - VBA', 'Excel Add-in'], ['Euro Currency Tools', 'Excel Add-in'], ['Solver Add-in', 'Excel Add-in']];
    return { html: `<div class="win dialog" style="width:640px">${W.bar('Excel Options', W.X)}<div style="display:flex;height:330px;border-top:1px solid #DDD"><div style="width:158px;padding:8px 0;background:#F7F7F7;border-right:1px solid #DDD">${side.map(t => t === 'Add-ins' ? `<div style="padding:4px 14px;background:#D6E6DC;font-weight:600">${mark(1, t, 'right')}</div>` : `<div style="padding:4px 14px">${t}</div>`).join('')}</div>
      <div style="flex:1;padding:14px 18px;background:#fff"><p style="font-size:13px;margin-bottom:12px">View and manage Microsoft Office Add-ins.</p><b>Add-ins</b><table class="files" style="border:1px solid #DDD;margin-top:8px"><tr><th>Name</th><th>Type</th></tr>${names.map(([a, b]) => `<tr><td style="height:22px">${a}</td><td>${b}</td></tr>`).join('')}</table>
      <div style="display:flex;align-items:center;gap:10px;margin-top:74px">Manage:<div class="box" style="width:150px;height:24px">Excel Add-ins</div>${mark(2, W.button('Go...'), 'right')}</div></div></div><div class="btns" style="border-top:1px solid #DDD">${W.button('OK')}${W.button('Cancel')}</div></div>` };
  },
  async addins() {
    const names = ['Analysis ToolPak', 'Analysis ToolPak - VBA', 'Claude x Databricks', 'Euro Currency Tools', 'Solver Add-in'];
    return { html: W.dialog('Add-ins', 372, `<div class="body"><p style="margin-bottom:5px">Add-ins available:</p><div style="display:flex;gap:14px"><div class="list" style="flex:1">${names.map(n => n === 'Claude x Databricks' ? `<div class="on" data-ring="2">${W.TICK}${n}</div>` : `<div>${W.EMPTY}${n}</div>`).join('')}</div><div style="display:grid;gap:8px;align-content:start">${[mark(3, W.button('OK', 'main'), 'right'), W.button('Cancel'), mark(1, W.button('Browse...'), 'right'), W.button('Automation...')].join('')}</div></div>
      <div style="border:1px solid #D0D0D0;margin-top:14px;padding:8px 10px 26px"><b>Claude x Databricks</b></div></div>`) };
  },
  async ribbon() {
    return { html: `<div class="win" style="width:1000px;height:164px">${W.top('Sales report.xlsx', W.OURS)}</div>` };
  },
  setup: async () => alone(await page(372, 530, async () => { showSetup({ installed: false, loggedIn: false }); await frames2(); }), 372),

  /* connecting to Databricks */
  async 'connect-sso'() {
    const [w, h] = [336, 622], shot = arg => page(w, h, connecting, { on: false, arg: { way: 'sso', host: HOST, ...arg } });
    return steps([await shot({}), await shot({ says: 'nothing', go: true }), await shot({ go: true, list: true })], w);
  },
  async 'connect-token'() {
    const [w, h] = [336, 660], shot = arg => page(w, h, connecting, { on: false, arg: { way: 'token', host: HOST, token: 'dapi-good', ...arg } });
    return steps([await shot({}), await shot({ go: true, path: '/sql/1.0/warehouses/1234567890abcdef' })], w);
  },

  /* using it */
  async quote() {
    const height = 500, menu = ['Cut', 'Copy', 'Paste Special...', '', 'Insert...', 'Delete...', 'Clear Contents', '', 'New Comment', 'Format Cells...', '']; let box;
    const src = await pane(372, height - 31, async p => {
      await p.evaluate(async () => { talk(); finish(); await choose(9, 0, 3, 4); await addQuote(); input.value = 'Why are Lamps so far below budget?'; sync(); await frames2(); });
      box = await p.locator('#quotes').boundingBox();
    });
    const over = `<div class="menu" style="left:392px;top:352px">${menu.map(t => t ? `<div>${svg('17 17', '')}${t}</div>` : '<hr>').join('')}<div style="background:#EFEDE6" data-ring="2" data-side="right">${W.ICON}<b>Quote to Claude x Databricks</b></div></div>`;
    const quoted = `<div data-ring="3" style="position:absolute;left:${box.x}px;top:${box.y + 31}px;width:${box.width}px;height:${box.height}px"></div>`;
    return { html: `<div style="position:relative">${W.excel({ title: 'Sales report.xlsx', name: 'A10', formula: 'South', width: 1120, height, tab: 'November', body: W.sheet({ cols: COLS, rows: 24, cells, sel: [0, 9, 3, 11], ring: 'data-ring="1"' }), side: `<div style="position:relative">${W.pane(src, 372)}${quoted}</div>` })}${over}</div>` };
  },
  async 'auto-form'() {
    const [w, h] = [372, 674], open = async ({ sql, second }) => {
      await jobs2(); await Auto.edit(); const page = $('form'), names = [...page.querySelectorAll('input')]; names[0].value = 'Sales by region'; names[0].oninput();
      const q = page.querySelector('.sql'); q.value = sql; q.oninput();
      if (second) { await page.querySelector('.check').test(); await until(() => page.dataset.examples === 'ready'); await frames2(); page.scrollTop = page.querySelector('.after').offsetTop - 4; } else page.scrollTop = 0;
      await frames2();
    };
    const shot = second => pane(w, h, async p => { await p.evaluate(`window.jobs2 = async () => { tab('data'); Mock.wb.active = Mock.wb.sheets.find(s => s.name === 'Regions'); Mock.wb.sel = { s: Mock.wb.active, r: 0, c: 0, nr: 1, nc: 1 }; }`); await p.evaluate(open, { sql: SQL, second }); });
    return steps([await shot(false), await shot(true)], w);
  },
  async skills() {
    return alone(await page(372, 570, async () => {
      on.caps({ models: [], skills: [['monthly-report', 'Finance team', 'Builds the monthly sales report in the house style'], ['variance-check', 'Finance team', 'Explains the biggest differences against budget'], ['tidy-table', 'This computer', 'Cleans up a table that was pasted from a PDF'], ['board-summary', 'claude.ai', 'Writes a one-page summary for the board']].map(([label, source, text]) => ({ name: label, label, source, text })) });
      talk(); finish(); input.value = '/'; sync(); Skills.show(); await frames2();
    }), 372);
  },
  async settings() {
    return alone(await page(372, 700, async () => {
      on.caps({ skills: [], models: [{ value: 'default', name: 'Default (recommended)', note: '', efforts: ['low', 'medium', 'high'] }] });
      setPrefs({ instructions: 'Show amounts in thousands. Revenue always means net of returns.' }); send({ t: 'remember', text: 'Our budget year starts in April' }); await until(() => prefs.memory.length); $('btn-settings').click(); await frames2();
    }), 372);
  },
};

(async () => {
  fs.mkdirSync(OUT, { recursive: true });
  await demo(async (b, u) => {
    [browser, url] = [b, u];
    const names = Object.keys(PICTURES).filter(n => !only.length || only.includes(n)), css = fs.readFileSync(path.join(__dirname, 'windows.css'), 'utf8');
    for (const name of names) {
      const { html, bare } = await PICTURES[name]();
      const page = await browser.newPage({ viewport: { width: 1400, height: 1000 }, deviceScaleFactor: 2 });
      await page.goto(url + '/app.css'); await page.setContent(`<base href="${url}/"><style>${css}</style><div id="pic"${bare ? ' class="bare"' : ''}>${html}</div>`, { waitUntil: 'networkidle' });
      await page.evaluate(async () => {
        await document.fonts.ready;
        const pic = document.querySelector('#pic'), o = pic.getBoundingClientRect();
        for (const e of document.querySelectorAll('[data-ring]')) {
          const r = e.getBoundingClientRect(), ring = Object.assign(document.createElement('div'), { className: `ring ${e.dataset.side || ''}`, innerHTML: e.dataset.ring && `<span class="no">${e.dataset.ring}</span>` });
          ring.style.cssText = `left:${r.left - o.left - 5}px;top:${r.top - o.top - 5}px;width:${r.width + 10}px;height:${r.height + 10}px`; pic.append(ring);
        }
      });
      const png = await page.locator('#pic').screenshot({ omitBackground: true }); await page.close();
      const file = path.join(OUT, `${name}.png`), { width, height, size } = await sharp(png).png({ palette: true, quality: 92, effort: 8 }).toFile(file);
      console.log(`${name}.png  ${width / 2} x ${height / 2}  ${Math.round(size / 1024)} KB`);
    }
  });
})().catch(e => { console.error(e); process.exit(1); });
