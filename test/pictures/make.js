/* Makes the pictures of the README and the guides again:   node test/pictures/make.js [name ...]      The moving ones: gif.js
   The pane in them is the real page on made-up data. The windows around it are drawn, see windows.js.
   Needs what test/demo.js needs, and sharp:   npm install --no-save playwright sharp */
const fs = require('fs'), path = require('path'), sharp = require('sharp'), { demo, connect, plans, another } = require('../demo.js'), W = require('./windows.js'), Monthly = require('./monthly.js');
const OUT = path.join(__dirname, '../../docs/images'), only = process.argv.slice(2), { mark, svg } = W;

/* ---------- the made-up workbook ---------- */
const MONTH = [['North', 'Chairs', 14820, 14200], ['North', 'Desks', 12640, 12300], ['North', 'Lamps', 10910, 10700], ['Centre', 'Chairs', 9480, 9300], ['Centre', 'Desks', 8750, 8600],
  ['Centre', 'Lamps', 7330, 7400], ['South', 'Chairs', 15930, 15600], ['South', 'Desks', 13260, 13400], ['South', 'Lamps', 8920, 12500]];
const total = i => MONTH.reduce((sum, r) => sum + r[i], 0);
const pct = (a, b) => `${a < b ? '−' : '+'}${(Math.abs(a / b - 1) * 100).toFixed(1)}%`, num = v => v.toLocaleString('en-US');
const HEADERS = ['Region', 'Category', 'Net sales', 'Budget', 'Difference', '%'], row = r => [...r, r[2] - r[3], pct(r[2], r[3])];
const cells = { A1: ['Net sales against budget, November 2026', 'title'] };
[HEADERS, ...MONTH.map(row), ['Total', '', ...row(['', '', total(2), total(3)]).slice(2)]].forEach((r, i) => r.forEach((v, j) => {
  cells['ABCDEF'[j] + (i + 3)] = [typeof v === 'number' && v < 0 ? '−' + num(-v) : v, [i ? i === 10 ? 'sum' : i % 2 ? '' : 'band' : 'h', j > 1 ? 'n' : '', i && j > 3 && String(v)[0] !== '+' && (v < 0 || v[0] === '−') && i !== 10 && r[0] === 'South' && r[1] === 'Lamps' ? 'bad' : ''].join(' ')];
}));
const COLS = [82, 92, 84, 84, 88, 68, 98, 98, 98];

/* ---------- the pane ---------- */
let browser, url;
async function pane(width, height, work, { on = true, arg } = {}) {
  const page = await browser.newPage({ viewport: { width, height }, deviceScaleFactor: 2, timezoneId: 'UTC', locale: 'en-GB', reducedMotion: 'reduce' });
  page.on('pageerror', e => { throw e; });
  await page.clock.setFixedTime(new Date('2026-12-01T08:02:00Z'));
  await page.goto(url + '/mock'); await page.waitForFunction(() => ready); await connect(page, on); await plans(page);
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
/* A pane with the report of monthly.js in its workbook. ask: the card that saves the auto range is open */
const ranged = (width, height, work, { ask } = {}) => pane(width, height, async p => {
  await p.evaluate(async () => { for (const [name, value] of [['from_date', 'prev_month_start'], ['to_date', 'prev_month_end']]) await XL.saveParam({ name, type: 'date', value }); });
  await p.evaluate(Monthly.add, { sql: Monthly.SQL, name: Monthly.NAME, ref: Monthly.REF, months: ['2026-08', '2026-09', '2026-10'], period: { at: '2026-11-02' }, ask });
  if (ask) await p.evaluate(() => until(() => document.querySelector('.card .btn.main')));
  await work(p);
});
const page = (width, height, work, more) => pane(width, height, p => p.evaluate(work, more?.arg), more);

/* ---------- the pictures ---------- */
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
    stays: ['Rows that auto tables and ranges load', 'Your Databricks sign-in, encrypted', 'Your settings'], kept: 'Stays here:' },
  vi: { you: ['Máy tính của bạn', 'Excel và Claude x Databricks'], db: ['Databricks', 'Dữ liệu của công ty bạn. Add-in chỉ đọc được, và chỉ trong quyền của bạn.'], ai: ['Claude', 'Tài khoản Claude của chính bạn trả lời câu hỏi.'],
    rows: 'Dữ liệu cho các bảng đi thẳng vào Excel', ask: 'Câu truy vấn của bạn', send: 'Câu hỏi của bạn, và các ô cần để trả lời', back: 'Câu trả lời, và các thay đổi bạn đã đồng ý',
    stays: ['Dữ liệu mà Auto tables, Auto ranges tải về', 'Đăng nhập Databricks, đã mã hóa', 'Các cài đặt của bạn'], kept: 'Ở lại máy này:' },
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
    return { html: W.dialog('Claude-x-Databricks.zip Properties', 372, `<div class="body" style="background:#fff;margin:10px 12px 0;border:1px solid #DDD"><div class="field">${f('Type of file:', 'Compressed (zipped) Folder')}${f('Location:', 'C:\\Users\\you\\Downloads')}</div><div class="line"></div>
      <div class="field">${f('Security:', `This file came from another computer and might be blocked to help protect this computer.<div style="margin-top:9px">${mark(1, `<span style="display:flex;gap:7px;align-items:center;padding:0 3px">${W.TICK}Unblock</span>`)}</div>`)}</div></div><div class="btns">${mark(2, W.button('OK', 'main'))}${W.button('Cancel')}${W.button('Apply')}</div>`) };
  },
  async install() {
    const list = [...['addin', 'docs', 'pane', 'server', 'setup'].map(n => [W.FOLDER, n, 'File folder']), [W.ICON, 'Claude x Databricks', 'Microsoft Excel XLL Add-In'], [W.SCRIPT, 'Install', 'Windows Command Script'], [W.FILE, 'LICENSE', 'File'], [W.FILE, 'README.md', 'MD File'], [W.SCRIPT, 'Uninstall', 'Windows Command Script']];
    return { html: `<div class="win" style="width:440px;background:#fff">${W.bar('Claude x Databricks', W.CTL, W.FOLDER)}<div style="border-top:1px solid #E3E3E3;padding-bottom:6px">${W.files(list, 'Install')}</div></div>
      <div class="win setup" style="width:540px">${W.bar('Excel Add-in: Claude x Databricks', W.CTL, W.ICON)}<div>
        <h1>Setting up Excel Add-in: Claude x Databricks</h1><p>This usually takes 1 to 3 minutes. You can go on working: this window tells you when it is ready.</p>
        <ul><li class="done">✓<span>Check this computer</span></li><li class="now">●<span>Download the parts it needs</span></li><li>○<span>Set it up for Excel</span></li><li>○<span>Start the assistant</span></li></ul>
        <div class="track"><div></div></div><footer><span>Downloading: 41 of 64 MB</span><span>46%&nbsp; &nbsp;0:42</span></footer><div class="button">Cancel</div></div></div>` };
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

  async update() {
    const shot = state => page(336, 520, async state => {
      const real = ws.send; ws.send = x => { if (!/"version"|"update/.test(x)) real.call(ws, x); };  // nothing is really updated
      const now = { version: '2.3.0', to: '2.4.0', got: 0, latest: { version: '2.4.0', date: '2026-12-01T08:00:00Z', size: 3.9e6, notes: '- **Pivot tables** from an auto table\n- Charts keep their colours\n- Faster loading of large tables' } };
      clearLog(); on.version({ ...now, state: 'waiting' }); if (state !== 'line') document.querySelector('#news .link').click();
      if (state === 'going') on.version({ ...now, state: 'installing' });
      await frames2();
    }, { arg: state });
    return steps([await shot('line'), await shot('sheet'), await shot('going')], 336);
  },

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
  /* the box at the cells, and two ranges that have their own request in the message */
  async quote() {
    const height = 520; let box;
    const src = await pane(372, height - 31, async p => {
      await p.evaluate(async () => {
        talk(); finish(); await choose(9, 0, 3, 6); const quote = async (areas, text) => { Mock.press('quote', { sheet: 'November', areas, text }); await until(() => quotes.length && quotes.at(-1).ask === text); };
        await quote(['A4:F6'], 'Which category beat its budget most?'); await quote(['A10:F12'], 'Why are Lamps so far below budget?'); await frames2();
      });
      box = await p.locator('#quotes').boundingBox();
    });
    const at = { x: 30 + COLS.slice(0, 6).reduce((a, w) => a + w, 0) - 300, y: 20 + 12 * 20 + 8 };  // under the last cell, the right sides in line
    const ask = W.quoteBox({ name: 'November!A10:F12', count: '18 cells', text: 'Why are Lamps so far below budget?', style: `left:${at.x}px;top:${at.y}px`, more: 'data-ring="2"' });
    const quoted = `<div data-ring="3" style="position:absolute;left:${box.x}px;top:${box.y + 31}px;width:${box.width}px;height:${box.height}px"></div>`;
    return { html: W.excel({ title: 'Sales report.xlsx', name: 'A10', formula: 'South', width: 1120, height, tab: 'November', body: W.sheet({ cols: COLS, rows: 25, cells, sel: [0, 9, 5, 11], ring: 'data-ring="1"', inner: ask }), side: `<div style="position:relative">${W.pane(src, 372)}${quoted}</div>` }) };
  },
  /* a long request: what is done, and a message that waits */
  async tasks() {
    return alone(await page(372, 566, async () => {
      talk(['me', 'Make the November report, with the chart'], ['tool', 'databricks_to_excel', { name: 'Sales by region' }], ['say', 'The sales of November are in: 1,284 rows. Now I add the month to `Summary!H4`.'], ['tool', 'excel_rows_columns', { action: 'insert', sheet: 'Summary', range: 'H:H' }]);
      on.tasks({ items: ['Load the sales of November', 'Add November to Summary', 'Colour what is below budget', 'Draw the chart again'].map((text, i) => ({ text, state: ['completed', 'in_progress'][i] || 'pending' })) });
      ws.send = () => {};  // nothing goes to Claude
      submit('Leave out the channel Internal'); await until(() => document.querySelector('.wait')); await frames2(); toBottom(true); await frames2();
    }), 372);
  },
  /* files in a sentence: an icon and a name */
  async 'file-names'() {
    return alone(await page(372, 470, async () => {
      const at = 'C:\\Users\\lan\\Documents\\';
      talk(['me', `Compare "${at}Budget October.xlsx" with "${at}Budget November.xlsx" and mark what is different`], ['tool', 'excel_compare', {}], ['say', 'Three of the 48 rows are different. They are yellow in the sheet `November`.']);
      finish(); input.value = Paths.short(`Now put the prices of "${at}Price list.xlsx" next to the amounts in "${at}Contract.pdf"`); sync(); await frames2();
    }), 372);
  },
  /* a script in the background: what it wrote last, and how long it runs */
  async background() {
    return alone(await page(372, 566, async () => {
      talk(['me', 'Read the sales files of all stores, then make a short version of the report'], ['tool', 'Bash', { description: 'Reading the sales files' }], ['say', 'I am reading the files of all stores now. The short version is next.']);
      on.background({ items: [{ id: 'w', tool: null, text: 'Reading the sales files', start: Date.now() - 252500, last: 'Store 12 of 31 read', at: Date.now() - 5200 }] });
      on.tasks({ items: ['Newest sales of all stores', 'Short version of the report', 'Totals checked'].map((text, i) => ({ text, state: i ? 'pending' : 'in_progress' })) });
      finish(); await frames2(); toBottom(true); await frames2();
    }), 372);
  },
  async plan() {
    return alone(await page(372, 566, async () => {
      on.caps({ skills: [], models: [{ value: 'default', name: 'Default (recommended)', note: '', efforts: ['low', 'medium', 'high'] }] }); on.prefs({ prefs: { ...prefs, edits: 'plan' } });
      talk(['me', 'Make the November report'], ['tool', 'excel_overview', {}]); sync();
      UI.plan({ title: 'Report for November', steps: ['Load the sales of November from Databricks into `Data!A1286`', 'Add the column November to `Summary!H4:H28`, with the formulas of October', 'Colour the regions below budget red', 'Draw the chart again, with November'], note: '`Summary!H4:H28` holds numbers now. They are overwritten.' }); await frames2();
    }), 372);
  },
  async powerpoint() {
    const height = 520, title = 'South missed its November budget by 8%', SUMS = ['North', 'Centre', 'South'].map(r => [2, 3].map(i => MONTH.filter(m => m[0] === r).reduce((a, m) => a + m[i], 0)));
    const src = await page(372, height + 36, async title => {
      talk(['me', 'Put this chart on a slide of the board pack, with the reason beside it'], ['tool', 'powerpoint', { action: 'look' }], ['tool', 'powerpoint', { action: 'add', title }], ['change', `Added slide 4 “${title}” to “Board pack.pptx”`], ['say', 'Slide 4 is in **Board pack.pptx**, with a chart that you can still edit. Lamps are the reason: 8,920 against a budget of 12,500.\n\nSave the presentation when you are happy with it.']); finish(); await frames2(); await frames2();
    }, { arg: title });
    const chart = (width, high, left, top) => W.columns({ title: 'Net sales against budget', names: ['North', 'Centre', 'South'], series: [{ name: 'Net sales', values: SUMS.map(s => s[0]) }, { name: 'Budget', values: SUMS.map(s => s[1]) }], note: [], width, height: high, left, top });
    return { html: `${W.pane(src, 372, 'alone')}${W.powerpoint({ title: 'Board pack.pptx', slide: title, before: ['Board meeting, December 2026', 'Agenda', 'Net sales grew 8% in November'], chart, lines: ['Lamps: 8,920 against a budget of 12,500', 'Chairs were 2% above budget', 'Desks were 1% short'], width: 760, height })}` };
  },
  /* how much of a plan is used, and going on with another one when it is full */
  async usage() {
    const [w, h] = [336, 566], chat = () => { talk(['me', 'Make the November report, with the chart'], ['say', 'The sales of November are in: 1,284 rows. Now I add the month to `Summary!H4`.']); };
    const full = async p => {
      await p.evaluate(chat); await plans(p, 100);
      await p.evaluate(async () => {
        on.tasks({ items: ['Load the sales of November', 'Add November to Summary', 'Colour what is below budget', 'Draw the chart again', 'Check the totals'].map((text, i) => ({ text, state: i < 2 ? 'completed' : 'pending' })) });
        on.hit({ account: 'main', kind: 'five_hour', resets: Date.parse('2026-12-01T10:00:00Z') / 1000 }); finish(); ws.send = () => {}; await frames2();
      });
    };
    return steps([
      await pane(w, h, async p => { await p.evaluate(chat); await p.evaluate(() => finish()); await p.click('#used'); await p.evaluate(() => frames2()); }), await pane(w, h, full),
      await pane(w, h, async p => { await full(p); await p.evaluate(async () => {
        document.querySelector('.limit .btn.main').click(); on.tool({ id: 'x', name: 'excel_format', input: { sheet: 'Summary', range: 'H4:H28' } });
        on.tasks({ items: ['Load the sales of November', 'Add November to Summary', 'Colour what is below budget', 'Draw the chart again', 'Check the totals'].map((text, i) => ({ text, state: ['completed', 'completed', 'in_progress'][i] || 'pending' })) }); await frames2(); });
        await p.evaluate(() => { const items = [['main', 'Team plan, Example Co', 100, 28], ['a2', 'Pro plan, personal', 13, 8]].map(([id, name, five, week]) => ({ id, name, short: name.split(',')[0], email: 'lan.nguyen@example.com', use: id === 'a2', main: id === 'main', out: false, limits: [{ kind: 'five_hour', name: '5-hour limit', percent: five }, { kind: 'seven_day', name: 'Weekly limit', percent: week }] })); told({ items }); toBottom(true); return frames2(); }); }),
    ], w);
  },
  async memory() {
    return alone(await page(372, 500, async () => {
      talk(['me', 'Compare the three years by region'], ['tool', 'databricks_query', {}]); on.computer({ level: 'full', percent: 96, used: 15.4, total: 16, processor: 71, programs: [{ name: 'Google Chrome', gb: 5.2 }, { name: 'Excel', gb: 3.4 }, { name: 'Claude, 3 chats', gb: 1.1 }], idle: 2, most: { percent: 96, at: '10:42' } }); await frames2();
    }), 372);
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
  /* auto ranges: the tab after a run, setting one up, and a new month */
  'auto-ranges': async () => alone(await ranged(372, 566, async p => p.evaluate(async () => {
    const list = Mock.wb.sheets.find(s => s.name === 'Orders'), used = [{ name: 'from_date', type: 'date', value: '2026-10-01' }, { name: 'to_date', type: 'date', value: '2026-10-31' }];
    await XL.saveJob({ key: 'r2', name: 'Budget by store', sql: 'select 1', kind: 'list', ref: 'Budget!A1:D25', map: {}, heads: [], at: Date.parse('2026-11-02T08:04:00Z'), rows: 24, used, by: 'Minh Tran' }); Mock.wb.sheets.push({ ...list, name: 'Budget', cells: new Map() });
    tab('ranges'); await Auto.show(); document.querySelector('#auto-list .item .btn').click(); await until(() => document.querySelector('.card .btn.main')); document.querySelector('.card .btn.main').click(); await until(() => !Auto.isRunning()); $('data').scrollTop = 0; await frames2();
  })), 372),
  async 'range-setup'() {
    const SETUP = 'Set up these cells as an auto range: net sales by region and category, in thousands', [w, h] = [336, 640], select = () => Excel.run(async c => { c.workbook.worksheets.getItem('Monthly').getRange('A4:E13').select(); await c.sync(); });
    const first = await ranged(w, h, async p => { await p.evaluate(select); await p.evaluate(async text => { talk(); finish(); Mock.press('quote', { sheet: 'Monthly', areas: ['A4:E13'], text }); await until(() => quotes[0]?.ask); await frames2(); }, SETUP); }, { ask: true });
    const second = await ranged(w, h, async p => { await p.evaluate(select); await p.evaluate(async text => { const card = document.querySelector('#log .card'); talk(['me', text]); $('log').append(card); $('log').scrollTop = 1e6; await frames2(); }, SETUP); }, { ask: true });
    return steps([first, second], w);
  },
  async 'range-month'() {
    const height = 610; let sheet;
    const src = await ranged(372, height - 31, async p => {
      await p.evaluate(async () => { tab('ranges'); await Auto.show(); document.querySelector('#auto-list .item .btn').click(); await until(() => document.querySelector('.card .btn.main')); $('data').scrollTop = $('auto-log').offsetTop - 60; await frames2(); });
      sheet = await p.evaluate(Monthly.look);
    });
    const after = { ...Monthly.cells(sheet.values) };
    return { html: W.excel({ title: 'Sales report.xlsx', name: 'E4', formula: 'Total', width: 904, height, tab: 'Monthly', body: W.sheet({ cols: [100, 76, 76, 76, 76, 98], rows: 29, cells: after, sel: [4, 3, 4, 12], ring: 'data-ring=""' }), side: W.pane(src, 372) }) };
  },
  /* another workbook that is open: what is read there, and the list of these files */
  async 'other-files'() {
    const height = 560, file = 'Budget 2026.xlsx', rows = [['Region', 'Category', 'November'], ...MONTH.map(r => [r[0], r[1], r[0] === 'South' && r[1] === 'Lamps' ? 9200 : r[3]])]; let other, box;
    const src = await pane(372, height - 31, async p => {
      other = await another(p, 'Sales report.xlsx', { file, tab: 'Budget', rows });
      await p.evaluate(async file => { await choose(11, 3, 1, 1); await until(() => $('ctx').innerText.includes('D12')); talk(['me', `Compare the budgets with ${file}`], ['tool', 'excel_overview', { workbook: file }], ['tool', 'excel_read', { workbook: file, sheet: 'Budget', range: 'A1:C10' }], ['say', `Eight of the nine budgets are the same. The other one is **South, Lamps**:\n\n- Here: 12,500 (\`November!D12\`)\n- There: 9,200 (\`[${file}]Budget!C10\`)\n\nWith 9,200, sales are 3.0% short instead of 28.6%.`]); finish(); document.querySelector('.steps').open = true; await frames2(); }, file);
      box = await p.locator('#linked').boundingBox();
    });
    await other.close();
    const there = Object.fromEntries(rows.flatMap((r, i) => r.map((v, j) => ['ABC'[j] + (i + 1), [v, `${i ? i % 2 ? '' : 'band' : 'h'}${j === 2 ? ' n' : ''}${i === 9 && j === 2 ? ' bad' : ''}`]])));
    const ring = `<div data-ring="" style="position:absolute;left:${box.x}px;top:${box.y + 31}px;width:${box.width}px;height:${box.height}px"></div>`;
    return { html: `<div style="position:relative">${W.excel({ title: 'Sales report.xlsx', name: 'D12', formula: '12500', width: 1000, height, tab: 'November', body: W.sheet({ cols: COLS, rows: 27, cells, sel: [3, 11, 3, 11] }), side: `<div style="position:relative">${W.pane(src, 372)}${ring}</div>` })}
      ${W.second({ title: file, tab: 'Budget', width: 400, height: 241, style: 'left:112px;top:470px', cols: [96, 104, 104, 90], rows: 11, cells: there, sel: null })}</div>` };
  },
  async skills() {
    return alone(await page(372, 570, async () => {
      on.caps({ models: [], skills: [['monthly-report', 'Finance team', 'Builds the monthly sales report in the house style'], ['variance-check', 'Finance team', 'Explains the biggest differences against budget'], ['tidy-table', 'This computer', 'Cleans up a table that was pasted from a PDF'], ['board-summary', 'claude.ai', 'Writes a one-page summary for the board']].map(([label, source, text]) => ({ name: label, label, source, text })) });
      talk(); finish(); input.value = '/'; sync(); Skills.show(); await frames2();
    }), 372);
  },
  async edits() {
    return alone(await pane(372, 430, async p => {
      await p.evaluate(async () => {
        on.caps({ skills: [], models: [{ value: 'default', name: 'Default (recommended)', note: '', efforts: ['low', 'medium', 'high'] }] });
        talk(); finish(); await frames2();
      });
      await p.click('#edits');
    }), 372);
  },
  async settings() {
    const shot = second => page(336, 720, async second => {
      on.caps({ skills: [], models: [{ value: 'default', name: 'Default (recommended)', note: '', efforts: ['low', 'medium', 'high'] }] });
      setPrefs({ instructions: 'Show amounts in thousands. Revenue always means net of returns.' }); if (!prefs.memory.length) send({ t: 'remember', text: 'Our budget year starts in April' }); await until(() => prefs.memory.length); $('btn-settings').click(); await frames2();
      if (second) { const h = [...document.querySelectorAll('#settings h2')].find(h => h.textContent === 'Databricks'); $('settings').scrollTop = h.parentElement.offsetTop - 8; await frames2(); }
    }, { arg: second });
    return steps([await shot(false), await shot(true)], 336);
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
      const file = path.join(OUT, `${name}.png`), { width, height, size } = await sharp(png).png({ palette: true, quality: 100, effort: 10 }).toFile(file);
      console.log(`${name}.png  ${width / 2} x ${height / 2}  ${Math.round(size / 1024)} KB`);
    }
  });
})().catch(e => { console.error(e); process.exit(1); });
