/* Makes the moving pictures of the README and the films of the website again:   node test/pictures/gif.js [en|vi]
   The pane is the real page on made-up data: the clicks, the queries, the card and Undo really happen. Only the answers of Claude are written here,
   and Excel around the pane is drawn, see windows.js. Needs what test/demo.js needs, and ffmpeg */
const fs = require('fs'), path = require('path'), { execFileSync } = require('child_process');
const { demo, connect, plans, another } = require('../demo.js'), W = require('./windows.js'), Monthly = require('./monthly.js'), OUT = path.join(__dirname, '../../docs/images');

const TEXT = {
  en: { open: 'Your monthly report, in Excel', run: 'New month? Update every table with one click', rows: 'New rows come straight from Databricks', stay: 'Old months and your formulas stay', range: 'A report in your own layout? The new month gets a column', total: 'Formulas and totals come along', ask: 'A question about some cells? Ask it right there', file: 'Numbers in another open file? Claude reads them there', card: 'See every change before it happens', undo: 'Changed your mind? Undo it',
    q1: 'Which region missed its budget?', a1: '**South** is the only one: 38,110 against a budget of 41,500, or 8.2% short (`Sales!E13`).\n\n**North** and **Centre** are above budget.',
    q2: 'Is there a newer November budget in Budget 2026.xlsx?', a2: 'Yes, version 2 is lower: **South** has 39,000 instead of 41,500. It is still missed, but only by 2.3%.',
    q3: 'Use version 2 here', a3: 'The three November budgets now come from version 2.',
    end: ['Sign in to Databricks with SSO or a token', 'Read-only in Databricks: nothing there is changed', 'Works with your own skills and instructions'], free: 'Free and open source, for Excel on Windows' },
  vi: { open: 'Báo cáo hằng tháng của bạn, trong Excel', run: 'Sang tháng mới? Cập nhật mọi bảng bằng một nút', rows: 'Dòng mới đi thẳng từ Databricks vào bảng', stay: 'Tháng cũ và công thức vẫn còn nguyên', range: 'Báo cáo theo mẫu riêng? Tháng mới có cột mới', total: 'Công thức và cột tổng tự nối theo', ask: 'Hỏi về vài ô? Hỏi ngay tại chỗ', file: 'Số nằm ở file khác đang mở? Claude đọc được luôn', card: 'Xem trước mọi thay đổi rồi mới đồng ý', undo: 'Đổi ý? Bấm Undo',
    q1: 'Miền nào không đạt ngân sách?', a1: 'Chỉ có **South**: 38,110 so với ngân sách 41,500, thiếu 8.2% (`Sales!E13`).\n\n**North** và **Centre** đều vượt ngân sách.',
    q2: 'Budget 2026.xlsx có ngân sách tháng 11 mới hơn không?', a2: 'Có, bản 2 thấp hơn: **South** là 39,000 thay vì 41,500. Vẫn chưa đạt, nhưng chỉ còn thiếu 2.3%.',
    q3: 'Dùng bản 2 cho sheet này', a3: 'Ba dòng ngân sách tháng 11 giờ lấy theo bản 2.',
    end: ['Đăng nhập Databricks bằng SSO hoặc token', 'Chỉ đọc Databricks, không thay đổi gì ở đó', 'Dùng được skill và chỉ dẫn riêng của bạn'], free: 'Miễn phí, mã nguồn mở, cho Excel trên Windows' },
};

/* ---------- the made-up report ---------- */
const DATA = { '2026-09': [[36150, 35900], [24480, 24700], [40220, 39800]], '2026-10': [[37020, 36500], [25010, 25000], [40950, 40600]], '2026-11': [[38370, 37200], [25560, 25300], [38110, 41500]] };
const REGIONS = ['North', 'Centre', 'South'], rowsOf = m => DATA[m].map(([n, b], i) => [m, REGIONS[i], n, b]);
const SQL = `select * from (${Object.keys(DATA).flatMap(m => rowsOf(m).map(([, r, n, b]) => `select '${m}' as month, '${r}' as region, ${n} as net_sales, ${b} as budget`)).join(' union all ')}) where month between substr(:from_date, 1, 7) and substr(:to_date, 1, 7)`;
const DAILY = 'select order_date, region, round(sum(net_sales)) as net_sales from main.sales.orders where order_date between :from_date and :to_date group by 1, 2';
const REPORT = 'Sales report.xlsx', PLAN = { file: 'Budget 2026.xlsx', tab: 'November', rows: [['Region', 'Last year', 'Version 1', 'Version 2'], ['North', 35100, 37200, 36900], ['Centre', 24200, 25300, 25100], ['South', 39700, 41500, 39000]] };
const COLS = [78, 82, 94, 94, 94], PANE = 372, BODY = 492, WIDTH = 904, HEAD = 4;  // HEAD: the row of the headers, from 1

async function make(browser, url, lang) {
  const T = TEXT[lang], frames = [], dir = fs.mkdtempSync(path.join(require('os').tmpdir(), 'gif-'));
  const pane = await browser.newPage({ viewport: { width: PANE, height: BODY - 31 }, deviceScaleFactor: 2, timezoneId: 'UTC', locale: 'en-GB', reducedMotion: 'reduce' });
  pane.on('pageerror', e => { throw e; });
  await pane.clock.setFixedTime(new Date('2026-12-01T08:02:00Z'));
  await pane.goto(url + '/mock'); await pane.waitForFunction(() => ready); await connect(pane, true); await plans(pane);
  await pane.evaluate(async ({ first, head, sql, daily }) => {
    document.documentElement.style.setProperty('--serif', 'Georgia, Gelasio, serif');
    const { wb } = Mock, sheet = name => { const s = { name, cells: new Map(), charts: [], visibility: 'Visible', locked: false }; wb.sheets.push(s); return s; };
    const put = (s, r, c, x) => s.cells.set(r * 20000 + c, { x, nf: 'General' });
    Object.assign(wb, { name: 'Sales report.xlsx', sheets: [], tables: [] });
    const main = sheet('Sales'), day = sheet('Daily');
    put(main, 0, 0, 'Net sales against budget');
    [['Month', 'Region', 'Net sales', 'Budget', 'vs budget'], ...first.map((r, i) => ["'" + r[0], ...r.slice(1), `=C${head + 1 + i}/D${head + 1 + i}-1`])].forEach((r, i) => r.forEach((x, j) => put(main, head - 1 + i, j, x)));
    wb.tables.push({ name: 'tblSales', s: main, r: head - 1, c: 0, nr: first.length + 1, nc: 5 });
    [['Date', 'Region', 'Net sales'], ...Array.from({ length: 93 }, (_, i) => [46296 + Math.floor(i / 3), ['North', 'Centre', 'South'][i % 3], 900 + i * 37 % 700])].forEach((r, i) => r.forEach((x, j) => put(day, i, j, x)));
    wb.tables.push({ name: 'tblDaily', s: day, r: 0, c: 0, nr: 94, nc: 3 });
    wb.active = main; wb.sel = { s: main, r: head, c: 0, nr: 1, nc: 1 };
    for (const [name, value] of [['from_date', 'prev_month_start'], ['to_date', 'prev_month_end']]) await XL.saveParam({ name, type: 'date', value });
    const last = Date.parse('2026-11-02T08:04:00Z'), used = [{ name: 'from_date', type: 'date', value: '2026-10-01' }, { name: 'to_date', type: 'date', value: '2026-10-31' }];
    await XL.saveJob({ key: 'a', name: 'Sales by region', table: 'tblSales', sql, map: { month: 'Month', region: 'Region', net_sales: 'Net sales', budget: 'Budget' }, mode: 'key', keys: ['Month'], at: last, rows: 3, used });
    await XL.saveJob({ key: 'b', name: 'Sales by day', table: 'tblDaily', sql: daily, map: { order_date: 'Date', region: 'Region', net_sales: 'Net sales' }, mode: 'replace', keys: [], at: last, rows: 93, used });
    window.until = async f => { while (!f()) await new Promise(r => setTimeout(r, 20)); };
    window.settle = () => new Promise(r => requestAnimationFrame(() => requestAnimationFrame(r)));
    window.look = () => Excel.run(async c => {
      const r = c.workbook.worksheets.getItem('Sales').getRange('A1:E14'); r.load('values,formulas'); await c.sync(); const s = wb.sel;
      return { values: r.values, formulas: r.formulas, sel: s.s.name === 'Sales' ? [s.c, s.r, s.c + s.nc - 1, s.r + s.nr - 1] : null };
    });
  }, { first: [...rowsOf('2026-09'), ...rowsOf('2026-10')], head: HEAD, sql: SQL, daily: DAILY });

  /* ---------- the stage: Excel around the pane, a line of text above it, and the mouse ---------- */
  const stage = await browser.newPage({ viewport: { width: WIDTH + 40, height: 800 }, deviceScaleFactor: 2 });
  await stage.goto(url + '/app.css');
  await stage.setContent(`<base href="${url}/"><style>${fs.readFileSync(path.join(__dirname, 'windows.css'), 'utf8')}
    [hidden] { display: none !important; } body { width: auto; } #stage { position: relative; width: ${WIDTH + 40}px; padding: 0 20px 22px; background: var(--oat); overflow: hidden; }
    #say { display: flex; align-items: center; justify-content: center; gap: 12px; height: 66px; font: 600 23px "Be Vietnam Pro", sans-serif; color: var(--slate); }
    #say i { display: grid; place-items: center; width: 30px; height: 30px; border-radius: 50%; background: var(--clay); color: #fff; font: 600 16px "Be Vietnam Pro", sans-serif; }
    .c.new { background: rgb(16 124 65 / var(--glow)) !important; } .c.minus { color: #A33A2C; font-weight: 700; } .hot { background: #E6EFEA; border-radius: 5px; box-shadow: 0 0 0 4px #E6EFEA; }
    #mouse { position: absolute; width: 22px; height: 26px; z-index: 9; } #ring { position: absolute; z-index: 8; border: 2.5px solid var(--clay); border-radius: 50%; }
    #end { position: absolute; inset: 0; z-index: 20; display: grid; place-content: center; justify-items: center; gap: 14px; background: var(--ivory); color: var(--slate); font: 400 19px/1.5 "Be Vietnam Pro", sans-serif; }
    #end img { width: 92px; } #end h1 { font: 400 44px/1.2 Georgia, Gelasio, serif; margin: 4px 0 8px; } #end ul { list-style: none; display: grid; gap: 9px; } #end li { display: flex; gap: 11px; align-items: center; } #end li svg { width: 19px; height: 19px; fill: none; stroke: var(--clay); stroke-width: 2.4; } #end p { margin-top: 14px; color: var(--slate-3); font-size: 16px; }
    </style><div id="stage"><div id="say"></div>${W.excel({ title: 'Sales report.xlsx', name: '<span id="cell"></span>', formula: '', width: WIDTH, height: BODY, tab: 'Sales', body: '<div id="grid" style="display:flex;flex:1"></div>', side: '<div id="side"></div>' })}
    <div id="ring" hidden></div><svg id="mouse" viewBox="0 0 22 26"><path d="M2 1.500v19l4.800-4.300 3.100 7.200 3.700-1.600-3.100-7h6.600z" fill="#111" stroke="#fff" stroke-width="1.600" stroke-linejoin="round"/></svg>
    <div id="end" hidden><img src="icons/app.ico" alt=""><h1>Claude x Databricks</h1><ul>${T.end.map(t => `<li><svg viewBox="0 0 20 20"><path d="M3.500 10.500l4.300 4.500 8.700-10"/></svg>${t}</li>`).join('')}</ul><p>${T.free}</p></div></div>`, { waitUntil: 'networkidle' });
  await stage.evaluate(() => { document.querySelector('.status').remove(); document.querySelector('.foot b').insertAdjacentHTML('afterend', '<span>Monthly</span><span>Daily</span>'); [...document.querySelectorAll('.group .big')].at(-1).id = 'ours'; return document.fonts.ready; });

  let view = 'Sales', open = false, mouse = [430, 560], glow = 0, fresh = new Set(), box = null;  // box: what is typed in the box at the cells
  const pct = v => `${v < 0 ? '−' : '+'}${Math.abs(v * 100).toFixed(1)}%`;
  async function draw() {
    if (view === 'Monthly') { const { values } = await pane.evaluate(Monthly.look); return paint({ cells: Monthly.cells(values, glow > 0 && fresh), cols: [96, ...Array(5).fill(74), 90], sel: null, inner: '', cell: 'A4', fx: 'Month' }); }
    const { values, formulas, sel } = await pane.evaluate(() => look()), cells = { A1: [values[0][0], 'title'] }, sums = {};
    values.slice(HEAD - 1).forEach((r, i) => { if (r[0] === '') return; r.forEach((v, j) => {
      const a = 'ABCDE'[j] + (HEAD + i), n = fresh.has(i) && (fresh.cols ? fresh.cols.includes(j) : true) && glow > 0;
      cells[a] = [i && j === 4 ? pct(v) : v, [i ? i % 2 ? '' : 'band' : 'h', j > 1 ? 'n' : '', i && j === 4 && v < -.02 ? 'minus' : '', n ? 'new' : ''].join(' ')]; });
      if (i) { const s = sums[r[0]] ||= [0, 0]; s[0] += r[2]; s[1] += r[3]; } });
    const months = Object.keys(sums), chart = W.columns({ title: 'Net sales against budget', names: months.map(m => ({ '09': 'Sep', 10: 'Oct', 11: 'Nov' })[m.slice(5)]), series: [{ name: 'Net sales', values: months.map(m => sums[m][0]) }, { name: 'Budget', values: months.map(m => sums[m][1]) }], note: [], width: 442, height: 176, left: 30, top: 20 + 14 * 20 + 6, max: 125000 });
    const asked = box === null ? '' : W.quoteBox({ name: 'Sales!A11:E13', count: '15 cells', text: box + '<span style="border-left:1.5px solid"></span>', style: `left:${30 + COLS.reduce((a, w) => a + w, 0) - 300}px;top:${20 + 13 * 20 + 8}px` });
    await paint({ cells, cols: [...COLS, ...Array(open ? 2 : 6).fill(94)], sel, inner: chart + asked, cell: sel ? 'ABCDE'[sel[0]] + (sel[1] + 1) : '', fx: sel ? String(formulas[sel[1]]?.[sel[0]] ?? '').replace(/^'/, '') : '' });
  }
  async function paint({ cells, cols, sel, inner, cell, fx }) {
    const shot = open ? 'data:image/png;base64,' + (await pane.screenshot()).toString('base64') : '';
    await stage.evaluate(async ({ grid, side, glow, mouse, cell, fx }) => {
      const $ = i => document.getElementById(i); $('grid').innerHTML = grid; $('stage').style.setProperty('--glow', glow); $('cell').textContent = cell; document.querySelector('.fx > div:last-child').textContent = fx;
      if (side) { if (!$('side').firstChild) $('side').innerHTML = side.html; const i = $('side').querySelector('img:last-of-type'); i.src = side.shot; await i.decode(); }
      $('mouse').style.left = mouse[0] - 2 + 'px'; $('mouse').style.top = mouse[1] - 1 + 'px';
    }, { grid: W.sheet({ cols, rows: 24, cells, sel, inner }), side: open && { html: W.pane('', PANE), shot }, glow, mouse, cell, fx });
  }
  async function frame(ms) {
    await draw(); const png = await stage.locator('#stage').screenshot(), last = frames.at(-1);
    if (last && last.png.equals(png)) { last.ms += ms; return; }
    frames.push({ png, ms });
  }
  const turnTo = name => { view = name; fresh = new Set(); return stage.evaluate(name => { const foot = document.querySelector('.foot'), all = [...foot.children].slice(0, 3).map(x => x.textContent); foot.replaceChildren(...all.map(t => Object.assign(document.createElement(t === name ? 'b' : 'span'), { textContent: t })), foot.lastElementChild); }, name); };
  const say = (n, text) => { if (!text) throw 'No text for step ' + n; return stage.evaluate(([n, text]) => { document.getElementById('say').innerHTML = (n ? `<i>${n}</i>` : '') + text; }, [n, text]); };
  const ease = t => t < .5 ? 2 * t * t : 1 - (2 - 2 * t) ** 2 / 2;
  async function move(to, steps = 8) { const from = mouse; for (let i = 1; i <= steps; i++) { const e = ease(i / steps); mouse = [0, 1].map(k => Math.round(from[k] + (to[k] - from[k]) * e)); await frame(45); } }
  const ring = r => stage.evaluate(([r, x, y]) => { const e = document.getElementById('ring'); e.hidden = !r; e.style.cssText = `left:${x - r}px;top:${y - r}px;width:${2 * r}px;height:${2 * r}px;opacity:${r > 14 ? .45 : 1}`; }, [r, ...mouse]);
  /* Where something in the pane is on the stage */
  const spot = async (find, part = .5) => { const b = await find.boundingBox(), o = await stage.locator('#side img').last().boundingBox(); return [Math.round(o.x + b.x + b.width * part), Math.round(o.y + b.y + b.height / 2)]; };
  async function click(find, after, part) { await move(await spot(find, part)); await ring(8); await frame(70); await find.evaluate(e => e.click()); await ring(17); await pane.evaluate(() => settle()); await frame(80); await ring(0); if (after) await frame(after); }
  async function type(text) { for (let i = 3; i < text.length + 3; i += 3) { await pane.evaluate(t => { input.value = t; sync(); }, text.slice(0, i)); await frame(60); } await frame(350); }
  async function ask(text) {
    await click(pane.locator('#input'), 0, .86); await type(text); await move(await spot(pane.locator('#send')), 5); await ring(8); await frame(70);
    await pane.evaluate(t => { input.value = ''; busy = true; sync(); addMine(t); document.activeElement.blur(); }, text); await ring(0);
  }
  const step = async (id, name, input, ms) => { await pane.evaluate(([id, name, input]) => on.tool({ id, name, input }), [id, name, input]); await frame(ms); };
  async function answer(text) { await pane.evaluate(() => on.block({ kind: 'text' })); const parts = text.match(/\S+\s*/g); for (let i = 0; i < parts.length; i += 3) { await pane.evaluate(async t => { on.text({ text: t }); await settle(); }, parts.slice(i, i + 3).join('')); await frame(70); } }
  async function light(rows, cols) { fresh = typeof rows === 'string' ? rows : new Set(rows); if (cols) fresh.cols = cols; for (const [g, ms] of [[.2, 1700], [.14, 80], [.09, 80], [.04, 80], [0, 0]]) { glow = g; if (ms) await frame(ms); } }

  /* ---------- the story ---------- */
  await say('', T.open); await frame(1500);
  const ours = await stage.locator('#ours').boundingBox(); await move([ours.x + ours.width / 2, ours.y + 22].map(Math.round), 10);
  await stage.evaluate(() => document.getElementById('ours').classList.add('hot')); await ring(8); await frame(90); open = true; await ring(17); await frame(90); await ring(0); await stage.evaluate(() => document.getElementById('ours').classList.remove('hot')); await frame(500);
  await say(1, T.run); await click(pane.locator('#tab-data'), 1000);
  await click(pane.locator('#run-all'), 350, .74);
  await pane.evaluate(() => until(() => !Auto.isRunning())); await pane.evaluate(async () => { const log = $('auto-log'); if (!log.firstChild.textContent.startsWith('Sales by region')) log.append(log.firstChild); $('data').scrollTop = 0; await settle(); });
  await say(1, T.rows); await light([7, 8, 9]);
  await pane.evaluate(() => { $('toast').className = ''; $('toast').hidden = true; }); await say(1, T.stay); await frame(2100);

  await pane.evaluate(Monthly.add, { sql: Monthly.SQL, name: Monthly.NAME, ref: Monthly.REF, months: ['2026-08', '2026-09', '2026-10'], period: { at: '2026-11-02' } });
  await say(2, T.range); await click(pane.locator('#tab-ranges'), 60); await turnTo('Monthly'); await frame(1100);
  await click(pane.locator('#auto-list .item .btn').first()); await pane.evaluate(async () => { await until(() => document.querySelector('#auto-log .card')); document.activeElement.blur(); $('data').scrollTop = $('auto-log').offsetTop - 58; await settle(); }); await frame(1900);
  await pane.evaluate(async () => { const b = document.querySelector('#auto-log .btn.main'); b.scrollIntoView({ block: 'end' }); $('data').scrollTop += 14; await settle(); }); await frame(300);
  await click(pane.locator('#auto-log .card .btn.main')); await pane.evaluate(async () => { await until(() => !Auto.isRunning()); $('toast').className = ''; $('toast').hidden = true; $('data').scrollTop = 0; await settle(); });
  await say(2, T.total); await light('2026-11'); await frame(900);

  await say(3, T.ask); await click(pane.locator('#tab-chat')); await turnTo('Sales'); await frame(300);
  const at = async (x, y) => { const g = await stage.locator('#grid').boundingBox(); return [Math.round(g.x + x), Math.round(g.y + y)]; }, right = 30 + COLS.reduce((a, w) => a + w, 0);
  await move(await at(40, 20 + 10 * 20 + 10)); for (let i = 1; i <= 3; i++) { await pane.evaluate(i => Excel.run(async c => { c.workbook.worksheets.getItem('Sales').getRangeByIndexes(10, 0, i, 5).select(); await c.sync(); }), i); mouse = await at(40 + (right - 70) * i / 3, 20 + (10 + i) * 20 - 8); await frame(130); }
  await frame(300); box = ''; await frame(600); for (let i = 3; i < T.q1.length + 3; i += 3) { box = T.q1.slice(0, i); await frame(60); }
  await move(await at(right - 55, 20 + 13 * 20 + 8 + 95)); await ring(8); await frame(400); box = null;
  await pane.evaluate(async text => { Mock.press('quote', { sheet: 'Sales', areas: ['A11:E13'], text }); await until(() => quotes.length && quotes[0].ask); document.activeElement.blur(); await settle(); }, T.q1); await ring(0); await frame(1300);
  await move(await spot(pane.locator('#send')), 6); await ring(8); await frame(70);
  await pane.evaluate(() => { const list = quotes.map(({ card, ...q }) => q); quotes = []; showQuotes(); busy = true; sync(); addMine('', list); }); await ring(0);
  await step('a', 'excel_overview', {}, 500); await step('b', 'excel_read', { sheet: 'Sales', range: 'A4:E13' }, 600); await answer(T.a1); await pane.evaluate(async () => { finish(); await settle(); }); await frame(900);
  await click(pane.locator('#log .reply .ref').first(), 1500);

  const other = await another(pane, REPORT, { file: PLAN.file, tab: PLAN.tab, rows: PLAN.rows });
  await stage.evaluate(html => document.getElementById('grid').insertAdjacentHTML('afterend', html), W.second({ title: PLAN.file, tab: PLAN.tab, width: 424, height: 101, style: 'left:52px;top:518px;z-index:5', cols: [92, 100, 100, 100], rows: 4, cells: Object.fromEntries(PLAN.rows.flatMap((r, i) => r.map((v, j) => ['ABCD'[j] + (i + 1), [v, `${i ? i % 2 ? '' : 'band' : 'h'}${j ? ' n' : ''}`]]))) }));
  await say(4, T.file); await frame(900); await click(pane.locator('#linked'), 1500); await pane.evaluate(() => document.querySelector('.files').hidePopover()); await ask(T.q2);
  await step('c', 'excel_overview', { workbook: PLAN.file }, 500); await step('d', 'excel_read', { workbook: PLAN.file, sheet: PLAN.tab, range: 'A1:D4' }, 700); await answer(T.a2); await pane.evaluate(async () => { finish(); await settle(); }); await frame(1500);

  await say(5, T.card); await ask(T.q3);
  await pane.evaluate(({ name, input }) => { on.tool({ id: 'e', name: 'excel_copy_from', input }); window.done = fetch(`/tool?in=${encodeURIComponent(name)}&name=excel_copy_from`, { method: 'POST', body: JSON.stringify(input) }); }, { name: REPORT, input: { workbook: PLAN.file, sheet: PLAN.tab, range: 'D2:D4', to_sheet: 'Sales', to_cell: 'D11' } });
  await pane.evaluate(async () => { await until(() => document.querySelector('#log .card')); closeSteps(); document.activeElement.blur(); await settle(); }); await frame(1900);
  await click(pane.locator('#log .card .btn.main')); await pane.evaluate(async () => { await done; await settle(); }); await light([7, 8, 9], [3, 4]);
  await answer(T.a3); await pane.evaluate(async () => { finish(); await settle(); }); await frame(700);
  await say(5, T.undo); await click(pane.locator('#log .change .link').last()); await pane.evaluate(async () => { await until(() => document.querySelector('#log .undone')); await settle(); }); await frame(1700);
  await stage.evaluate(() => { document.getElementById('end').hidden = false; }); await frame(3200);

  /* ---------- frames -> GIF ---------- */
  const list = frames.map((f, i) => { const n = path.join(dir, `${String(i).padStart(4, '0')}.png`); fs.writeFileSync(n, f.png); return `file '${n}'\nduration ${(f.ms / 1000).toFixed(3)}`; }); list.push(`file '${path.join(dir, String(frames.length - 1).padStart(4, '0') + '.png')}'`);
  fs.writeFileSync(path.join(dir, 'list.txt'), list.join('\n')); const file = path.join(OUT, `demo.${lang}.gif`);
  execFileSync('ffmpeg', ['-y', '-v', 'error', '-f', 'concat', '-safe', '0', '-i', path.join(dir, 'list.txt'), '-fps_mode', 'vfr', '-filter_complex', '[0]split[a][b];[a]palettegen=max_colors=200:stats_mode=full:reserve_transparent=1[p];[b][p]paletteuse=dither=none:diff_mode=rectangle', '-loop', '0', file]);
  const film = path.join(OUT, `../site/demo.${lang}`);  // the same for the website: a film is sharper than a GIF of that size, and can be paused
  execFileSync('ffmpeg', ['-y', '-v', 'error', '-f', 'concat', '-safe', '0', '-i', path.join(dir, 'list.txt'), '-vf', 'fps=25,scale=1416:-2:flags=lanczos,format=yuv420p', '-c:v', 'libx264', '-preset', 'slow', '-crf', '23', '-movflags', '+faststart', film + '.mp4']);
  execFileSync('ffmpeg', ['-y', '-v', 'error', '-ss', '23', '-i', film + '.mp4', '-frames:v', '1', '-q:v', '4', film + '.jpg']);
  fs.rmSync(dir, { recursive: true }); await other.close(); await pane.close();
  console.log(`demo.${lang}.gif  ${(frames.reduce((a, f) => a + f.ms, 0) / 1000).toFixed(1)} s  ${Math.round(fs.statSync(file).size / 1024)} KB`);
}

demo(async (browser, url) => { for (const lang of process.argv[2] ? [process.argv[2]] : ['en', 'vi']) await make(browser, url, lang); }).catch(e => { console.error(e); process.exit(1); });
