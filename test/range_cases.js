/* Auto ranges: cells in the user's own layout that a query fills (pane/ranges.js). node test/fill_test.js runs these on the stand-in for Excel, node test/fill_test.js excel ranges on the real one. */
globalThis.rangeCases = async ({ where, only }) => {
  const isReal = where === 'excel', changes = [], asked = [], old = [], own = { ...UI };
  let answer = true, fails = 0, count = 0, group = '', turn = 0;
  const log = [], is = (what, a, b) => { count++; const x = JSON.stringify(a), y = JSON.stringify(b); if (x !== y) { fails++; log.push(`FAIL ${group}: ${what}\n  got  ${x}\n  want ${y}`); } };
  Object.assign(UI, { approve: async q => { asked.push(q); return typeof answer === 'function' ? answer(q) : answer; }, changed: c => { changes.push(c); }, stillOld: x => { old.push(x); } });
  const X = f => Excel.run(f), S = 'Monthly', L = 'List';
  const cells = (addr, what = 'formulas', sheet = S) => X(async c => { const r = c.workbook.worksheets.getItem(sheet).getRange(addr); r.load(what); await c.sync(); return r[what]; });
  const set = (addr, v, sheet = S) => X(async c => { c.workbook.worksheets.getItem(sheet).getRange(addr).formulas = v; await c.sync(); });
  const on = (sheet, f) => X(async c => { await f(c.workbook.worksheets.getItem(sheet), c); await c.sync(); });
  const looks = (addr, name, sheet = S) => X(async c => { const l = c.workbook.worksheets.getItem(sheet).getRange(addr).getLooks([name]); await c.sync(); return l.value[name].map(b => b[4]); });
  const names = () => X(async c => { const l = c.workbook.names; l.load('items/name,items/formula'); await c.sync(); return l.items.filter(n => n.name.startsWith('AutoRange_')).map(n => n.formula); });
  const saved = name => XL.store().jobs.find(j => j.name === name), last = () => changes.at(-1), undo = () => changes.pop().undo();
  const PERIOD = (a, b = a) => [{ name: 'from_date', type: 'date', value: a + '-01' }, { name: 'to_date', type: 'date', value: b + '-28' }];
  const load = async (job, columns, kinds, rows, used = []) => { const id = 'r' + ++turn; await XL.run('load_start', { load: id, job, used, columns, kinds, by: 'Lan Nguyen' }); await XL.run('load_rows', { load: id, rows }); return id; };
  const COLS = ['month', 'category', 'channel', 'net_sales'], KINDS = ['text', 'text', 'text', 'number'], G = ['Furniture', 'Lighting'];
  const month = (m, v) => v.map((x, i) => [m, G[i >> 1], ['Stores', 'Online'][i % 2], x]).filter(r => r[3] !== null);
  const NOV = month('2026-11', [44100, 15180, 20890, 8240]), DEC = month('2026-12', [47950, 17220, 21640, 8910]);
  const M = { name: 'Net sales by channel', kind: 'months', ref: 'Monthly!A4:E11', sql: 'SELECT 1', cols: { month: 'month', group: 'category', name: 'channel', value: 'net_sales' } };
  const save = async (d, rows, { columns = COLS, kinds = KINDS, used = PERIOD('2026-11') } = {}) => XL.run('range_save', { loads: [await load(d, columns, kinds, rows, used)] });
  const run = async (name, rows, used, { columns = COLS, kinds = KINDS } = {}) => XL.run('load_end', { load: await load(saved(name), columns, kinds, rows, used) }).catch(e => ({ error: e.message, stop: e.stop }));
  const wrong = p => p.then(() => 'no error', e => e.message);
  /* The report of the guide: months next to each other, groups in bold with a subtotal, a total row and a total column */
  const GRID = [
    ["'Month", "'2026-09", "'2026-10", "'2026-11", 'Total'],
    ['Furniture', '=B6+B7', '=C6+C7', '=D6+D7', '=SUM(B5:D5)'], ['Stores', 41250, 42800, 44100, '=SUM(B6:D6)'], ['Online', 12400, 13950, 15180, '=SUM(B7:D7)'],
    ['Lighting', '=B9+B10', '=C9+C10', '=D9+D10', '=SUM(B8:D8)'], ['Stores', 18200, 19050, 20890, '=SUM(B9:D9)'], ['Online', 6900, 7420, 8240, '=SUM(B10:D10)'],
    ['Total', '=B5+B8', '=C5+C8', '=D5+D8', '=SUM(B11:D11)']];
  const LIST = [['Month', 'Store', 'Product', 'Units', 'Net sales', 'Price'], ["'2026-11", 'S1', 'Desk', 4, 800, '=E2/D2'], ["'2026-11", 'S2', 'Lamp', 10, 250, '=E3/D3'], ["'2026-11", 'S3', 'Chair', 6, 540, '=E4/D4']];
  const LCOLS = ['month', 'store', 'product', 'units', 'net_sales'], LKINDS = ['text', 'text', 'text', 'number', 'number'];
  const D = { name: 'Sales by store', kind: 'list', ref: 'List!A1:F4', sql: 'SELECT 2', map: { net_sales: 'Net sales' } }, LNOV = [['2026-11', 'S1', 'Desk', 4, 800], ['2026-11', 'S2', 'Lamp', 10, 250], ['2026-11', 'S3', 'Chair', 6, 540]];
  const listRun = (rows, used = PERIOD('2026-12')) => run('Sales by store', rows, used, { columns: LCOLS, kinds: LKINDS }), listSave = (d = D, rows = LNOV) => save(d, rows, { columns: LCOLS, kinds: LKINDS });
  const fresh = async () => {
    for (const j of XL.store().jobs) await XL.unlink(j);
    await X(async c => {
      for (const n of [S, L, 'Summary']) { const o = c.workbook.worksheets.getItemOrNullObject(n); await c.sync(); if (!o.isNullObject) o.delete(); }
      const w = c.workbook.worksheets.add(S), d = c.workbook.worksheets.add(L), s = c.workbook.worksheets.add('Summary');
      w.getRange('A1').formulas = [['Monthly report']]; w.getRange('A4:E11').formulas = GRID; w.getRange('A13').formulas = [['In thousands']]; w.getRange('B5:E11').numberFormat = '#,##0'; w.getRange('D4').look({ fill: '#1F4E79' });
      d.getRange('A1:F4').formulas = LIST; s.getRange('A1:B1').formulas = [['All', '=SUM(List!E2:E4)']]; await c.sync();
    });
    changes.length = asked.length = old.length = 0; answer = true;
  };
  const T = async (name, f) => { if (only && !new RegExp(only).test('ranges ' + name)) return; group = name; try { await fresh(); await f(); } catch (e) { fails++; log.push(`CRASH ${name}: ${e.stack || e}`); } if (isReal) console.log(`ranges ${name}`); };
  const { month: read, findRows, forNext, mapRefs } = XL.ranges;

  await T('months as people write them', async () => {
    const to = (v, ym, format, year) => { const m = read(v, format, year); return m && [m.ym, m.write(ym)]; };
    for (const [v, want] of [['2026-11', '2027-02'], ['2026/11', '2027/02'], ['11/2026', '02/2027'], ['202611', '202702'], ['Nov-26', 'Feb-27'], ['NOV 2026', 'FEB 2027'], ['November 2026', 'February 2027'], ['nov.26', 'feb.27'], ['T11/2026', 'T2/2027'], ['Tháng 11/2026', 'Tháng 2/2027'], ['Th11-26', 'Th2-27'], ['2026-11-01', '2027-02-01'], ['2026-11-30', '2027-02-28'], [202611, 202702]]) is(String(v), to(v, '2027-02'), ['2026-11', want]);
    is('May is short and long', [to('May 2026', '2026-06'), to('May-26', '2026-06')], [['2026-05', 'Jun 2026'], ['2026-05', 'Jun-26']]);
    is('a date', to(46327, '2026-12', 'mmm-yy'), ['2026-11', 46357]); is('the last day', to(46356, '2027-02', 'dd/mm/yyyy'), ['2026-11', 46446]);
    is('a number that is no date', [read(46327, '#,##0'), read(2026, 'General'), read(12, 'General')], [null, null, null]);
    is('no month', ['Total', 'YTD 2026-11', '2026', '2026-13', 'Nov', 'T11', 'Plan Nov-26', '', null, '1/2', 'Mayor'].map(v => read(v)), Array(11).fill(null));
    is('without a year', [to('T11', '2026-12', '', 2026), to('Nov', '2026-12', '', 2026), to('T11', '2027-01', '', 2026)], [['2026-11', 'T12'], ['2026-11', 'Dec'], ['2026-11', null]]);
  });

  await T('formulas', async () => {
    is('what moves along', forNext('=D5/D$11', '=C5/C$11', 1), '=E5/E$11'); is('what stays', forNext('=D5/$H$2+H3', '=C5/$H$2+H3', 1), '=E5/$H$2+H3');
    is('last month in it', forNext('=D5/C5-1', '=C5/B5-1', 1), '=E5/D5-1'); is('other sheets', forNext("='Plan 26'!D5*2", "='Plan 26'!C5*2", 1), "='Plan 26'!E5*2");
    is('no month before it', forNext('=D6+D7', null, 1), '=E6+E7'); is('text and names', mapRefs('=IF(A1="A1",Rate_A1,LOG10(B2))', ({ a }) => ({ a: { ...a, c: a.c + 1 } })), '=IF(B1="A1",Rate_A1,LOG10(C2))');
    is('whole columns', mapRefs('=SUM(B:C)+Data!$A$1', ({ a, b }) => b && ({ a, b: { ...b, c: b.c + 1 } })), '=SUM(B:D)+Data!$A$1');
  });

  await T('names on the rows', async () => {
    const at = (labels, paths, seen, learn) => Object.fromEntries([...findRows(labels.map(x => [x].flat()), paths, seen, learn).at].map(([k, v]) => [k.replace('\u0001', '>'), v]));
    const A = ['Month', 'Furniture', 'Stores', 'Online', 'Lighting', 'Stores', 'Online', 'Total'], P = [['Furniture', 'Stores'], ['Lighting', 'Stores']];
    is('by group', [at(A, P)['furniture>stores'], at(A, P)['lighting>stores']], [[2], [5]]);
    is('a group without data', at(['', 'Furniture', 'Stores', 'Textile', 'Stores'], [['Furniture', 'Stores']], undefined, true)['furniture>stores'], [2]);
    is('group in its own column', at([['Group', 'Name'], ['Furniture', 'Stores'], ['', 'Online'], ['Lighting', 'Stores']], [['Furniture', 'Online']])['furniture>online'], [2]);
    is('spaces, capitals and dashes', at(['', ' Furniture ', '- stores'], [['furniture', 'STORES']])['furniture>stores'], [2]);
  });

  await T('set up', async () => {
    const r = await save(M, NOV); is('saved', [r.saved, r.ranges], [true, [{ name: M.name, address: 'Monthly!A4:E11', check: { period: '2026-11', compared: 4, same: 4, unit: 'cell', different: [] } }]]);
    const q = asked[0]; is('card', [q.title, q.yes, q.safe, q.good, q.facts], ['Save this auto range?', 'Save', true, 'All 4 cells are the same', [['Name', M.name], ['Where', { ref: 'Monthly!A4:E11' }], ['Column', 'The month in row 4, such as 2026-11'], ['Row', 'The group and name in column A, such as Furniture, Stores'], ['Kept', 'Formulas']]]);
    is('check table', q.tables[0].rows[0], ['Furniture, Stores', '44,100', '44,100']); is('its place', await names(), ['=Monthly!$A$4:$E$11']); is('nothing written', await cells('A4:E11'), GRID.map(r => r.map(v => String(v)[0] === "'" ? v.slice(1) : v)));
    is('in the list', (await XL.run('auto_list')).auto_ranges.map(j => [j.name, j.kind, j.address, j.at]), [[M.name, 'month_table', 'Monthly!A4:E11', 'never run']]); is('not an auto table', (await XL.run('auto_list')).auto_tables.length, 0);
    is('in the context', (await XL.context()).auto_ranges, [{ name: M.name, kind: 'month_table', address: 'Monthly!A4:E11' }]); is('its name is not shown', JSON.stringify(await XL.run('overview')).includes('AutoRange_'), false);
    await undo(); is('undo', [XL.store().jobs.length, await names()], [0, []]);
    answer = false; is('no', (await save(M, NOV)).saved, false); is('nothing saved', [XL.store().jobs.length, await names()], [0, []]);
  });

  await T('set up with differences', async () => {
    const r = await save({ ...M, ref: 'Monthly!A1:F13' }, NOV.map((x, i) => i ? x : [...x.slice(0, 3), 44000])); is('address and check', [r.ranges[0].address, r.ranges[0].check.same, r.ranges[0].check.different], ['Monthly!A4:F13', 3, [{ cell: 'Monthly!D6', what: 'Furniture, Stores', sheet: 44100, databricks: 44000 }]]);
    is('card', [asked[0].warn, asked[0].tables[0].rows], ['1 of 4 cells is different. The data may have changed since those numbers were made.', [['Furniture, Stores', '44,100', '44,000']]]);
  });

  await T('set up that does not fit', async () => {
    is('no months', await wrong(save({ ...M, ref: 'Monthly!A5:E11' }, NOV)), 'No row in Monthly!A5:E11 holds months, such as 2026-11 or Nov-26');
    is('no such sheet', await wrong(save({ ...M, ref: 'Nope!A4:E11' }, NOV)), 'There is no sheet named Nope'); is('no sheet given', await wrong(save({ ...M, ref: 'A4:E11' }, NOV)), 'Give the cells with the sheet, such as Monthly!A4:F11');
    is('a name without a row', /“Lighting, Live shopping” has no row/.test(await wrong(save(M, [...NOV, ['2026-11', 'Lighting', 'Live shopping', 5]]))), true);
    is('names that come twice', /“Stores” has 2 rows/.test(await wrong(save({ ...M, cols: { month: 'month', name: 'channel', value: 'net_sales' } }, NOV.slice(0, 1)))), true);
    is('in an Excel table', /auto table/.test(await wrong(save({ ...M, ref: 'Data!A1:E5' }, NOV))), true); is('nothing saved', XL.store().jobs.length, 0);
  });

  await T('a month that has a column', async () => {
    await save(M, NOV); const r = await run(M.name, month('2026-11', [45000, 15200, null, 0]), PERIOD('2026-11'));
    is('result', [r.written, r.cells, r.address, r.months, r.emptied], [true, 3, 'Monthly!D4:D11', ['2026-11'], 1]);
    is('cells', await cells('D4:D11'), [['2026-11'], ['=D6+D7'], [45000], [15200], ['=D9+D10'], [''], [0], ['=D5+D8']]); is('others are left alone', await cells('B4:C11'), GRID.map(r => r.slice(1, 3).map(v => String(v)[0] === "'" ? v.slice(1) : v)));
    is('nobody was asked', asked.length, 1); is('text', [last().text, last().ref], ['Net sales by channel: filled 3 cells for 2026-11. 1 cell emptied: no data any more', 'Monthly!D4:D11']);
    is('last run', [saved(M.name).rows, saved(M.name).by, saved(M.name).used[0].value], [3, 'Lan Nguyen', '2026-11-01']);
    await undo(); is('undo', await cells('D4:D11'), GRID.map(r => [String(r[3])[0] === "'" ? r[3].slice(1) : r[3]])); is('undo of the last run', saved(M.name).at, undefined);
    await run(M.name, NOV, PERIOD('2026-11')); await run(M.name, NOV, PERIOD('2026-11')); is('twice gives the same', await cells('D4:D11', 'values'), [['2026-11'], [59280], [44100], [15180], [29130], [20890], [8240], [88410]]);
    await run(M.name, [...month('2026-10', [1, 2, 3, 4]), ...NOV], PERIOD('2026-10', '2026-11')); is('two months at once', await cells('C6:D7'), [[1, 44100], [2, 15180]]); is('its text', last().text, 'Net sales by channel: filled 8 cells for 2026-10, 2026-11');
  });

  await T('a new month', async () => {
    await save(M, NOV); const setup = JSON.stringify(XL.setupOf(saved(M.name))), r = await run(M.name, DEC, PERIOD('2026-12')), q = asked[1];
    is('card', [q.title, q.yes, q.safe, q.say, q.warn], ['Add a column for 2026-12?', 'Add and fill', undefined, ['It goes', ' after 2026-11, at ', { ref: 'Monthly!E4:E11' }, ', with the same look.'], undefined]);
    is('copied formulas', q.tables[0], { title: 'Formulas copied from 2026-11', head: ['Cell', '2026-11', '2026-12'], rows: [['E5', '=D6+D7', '=E6+E7'], ['E8', '=D9+D10', '=E9+E10'], ['E11', '=D5+D8', '=E5+E8']], more: 0 });
    is('totals', q.tables[1], { title: 'Totals that will include 2026-12', head: ['Cell', 'Now', 'Will be'], rows: [['F5', '=SUM(B5:D5)', '=SUM(B5:E5)'], ['F6', '=SUM(B6:D6)', '=SUM(B6:E6)'], ['F7', '=SUM(B7:D7)', '=SUM(B7:E7)']], more: 4 });
    is('result', [r.written, r.cells, r.added, r.address], [true, 4, ['2026-12'], 'Monthly!E4:E11']);
    is('column', await cells('E4:F11'), [['2026-12', 'Total'], ['=E6+E7', '=SUM(B5:E5)'], [47950, '=SUM(B6:E6)'], [17220, '=SUM(B7:E7)'], ['=E9+E10', '=SUM(B8:E8)'], [21640, '=SUM(B9:E9)'], [8910, '=SUM(B10:E10)'], ['=E5+E8', '=SUM(B11:E11)']]);
    is('sum', await cells('F11', 'values'), [[41250 + 12400 + 18200 + 6900 + 42800 + 13950 + 19050 + 7420 + 88410 + 95720]]); is('same look', [await looks('E4', 'fill'), await cells('E6', 'numberFormat')], [['#1F4E79'], [['#,##0']]]);
    is('place and setup', [await names(), JSON.stringify(XL.setupOf(saved(M.name))) === setup, saved(M.name).ref], [['=Monthly!$A$4:$F$11'], true, 'Monthly!A4:F11']); is('text', last().text, 'Net sales by channel: added 2026-12 and filled 4 cells');
    await undo(); is('undo', await cells('A4:F11'), GRID.map(r => [...r.map(v => String(v)[0] === "'" ? v.slice(1) : v), ''])); is('undo of the place', [await names(), asked.length], [['=Monthly!$A$4:$E$11'], 2]);
    await run(M.name, DEC, PERIOD('2026-12')); await run(M.name, DEC, PERIOD('2026-12')); is('the second run only fills', [asked.length, await cells('F4:G4')], [3, [['Total', '']]]);
    await set('E6', [[1]]); answer = q => !/changed since/.test(q.title); changes.pop(); is('undo after a change asks', await undo(), false); is('and leaves it', await cells('E6'), [[1]]);
  });

  await T('no to a new month', async () => {
    await save(M, NOV); answer = false; const r = await run(M.name, DEC, PERIOD('2026-12')); is('nothing written', [r.written, r.note, await cells('E4:F4')], [false, 'You said no, so no column was added for 2026-12', [['Total', '']]]); is('no last run', saved(M.name).at, undefined);
  });

  await T('what changes while the question is open', async () => {
    await save(M, NOV); await listSave(); let done; const open = () => new Promise(r => { done = r; }), until = async f => { for (let i = 0; !f() && i < 100; i++) await new Promise(r => setTimeout(r, 20)); };
    answer = q => /^Add a column/.test(q.title) ? open() : true; const p = run(M.name, DEC, PERIOD('2026-12')); await until(() => asked.length > 2);
    is('another range goes on', (await listRun(LNOV.map(r => ['2026-12', ...r.slice(1)]))).rows, 3); await on(S, w => w.getRange('2:2').insert());  // someone adds a row above it
    const first = done; first(true); await until(() => asked.length > 3); is('asks again, with the new place', [asked[2].say[2].ref, asked[3].say[2].ref], ['Monthly!E4:E11', 'Monthly!E5:E12']); is('nothing yet', await cells('E5:F5'), [['Total', '']]);
    done(true); await p; is('then it goes to the right cells', await cells('E5:F7'), [['2026-12', 'Total'], ['=E7+E8', '=SUM(B6:E6)'], [47950, '=SUM(B7:E7)']]);
  });

  await T('two tables above each other get the same new month', async () => {
    await set('A20:E24', [["'Units", "'2026-09", "'2026-10", "'2026-11", 'Total'], ...['North', 'South'].map((g, i) => [g, 1 + i, 2 + i, 3 + i, `=SUM(B${21 + i}:D${21 + i})`]), ['Total', '=SUM(B21:B22)', '=SUM(C21:C22)', '=SUM(D21:D22)', '=SUM(B23:D23)'], ['', '', '', '', '']]);
    const U = { name: 'Units', kind: 'months', ref: 'Monthly!A20:E23', sql: 'SELECT 3', cols: { month: 'month', name: 'region', value: 'units' } }, as = { columns: ['month', 'region', 'units'], kinds: ['text', 'text', 'number'] };
    await save(M, NOV); await save(U, [['2026-11', 'North', 3], ['2026-11', 'South', 4]], as);
    const r = await Promise.all([run(M.name, DEC, PERIOD('2026-12')), run('Units', [['2026-12', 'North', 7], ['2026-12', 'South', 8]], PERIOD('2026-12'), as)]);
    is('both are filled', [r.map(x => x.cells ?? x), asked.slice(2).map(q => q.say[2].ref)], [[4, 2], ['Monthly!E4:E11', 'Monthly!E20:E23']]);
    is('one column each, no gap', [await cells('E4:G6'), await cells('D20:G23')], [[['2026-12', 'Total', ''], ['=E6+E7', '=SUM(B5:E5)', ''], [47950, '=SUM(B6:E6)', '']], [['2026-11', '2026-12', 'Total', ''], [3, 7, '=SUM(B21:E21)', ''], [4, 8, '=SUM(B22:E22)', ''], ['=SUM(D21:D22)', '=SUM(E21:E22)', '=SUM(B23:E23)', '']]]);
    await undo(); await undo(); is('undo of both', [await cells('E4:F5'), await cells('D20:F21')], [[['Total', ''], ['=SUM(B5:D5)', '']], [['2026-11', 'Total', ''], [3, '=SUM(B21:D21)', '']]]);
  });

  await T('two new months, into a new year', async () => {
    await save(M, NOV); const r = await run(M.name, [...DEC, ...month('2027-01', [1, 2, 3, 4])], PERIOD('2026-12', '2027-01'));
    is('card', [asked[1].title, asked[1].warn, asked[1].say[2]], ['Add 2 columns: 2026-12, 2027-01?', 'This is a new year. Check that the totals below may include it.', { ref: 'Monthly!E4:F11' }]);
    is('cells', await cells('E4:G6'), [['2026-12', '2027-01', 'Total'], ['=E6+E7', '=F6+F7', '=SUM(B5:F5)'], [47950, 1, '=SUM(B6:F6)']]); is('result', r.cells, 8); await undo(); is('undo', await cells('E4:F4'), [['Total', '']]);
  });

  await T('a month that was skipped', async () => {
    await save(M, NOV); await set('D4', [["'2026-12"]]); const r = await run(M.name, NOV, PERIOD('2026-11')); is('goes in between', [r.written, await cells('A4:F4')], [true, [['Month', '2026-09', '2026-10', '2026-11', '2026-12', 'Total']]]);
    is('the total has it already', [asked[1].tables.length, await cells('F6')], [1, [['=SUM(B6:E6)']]]);
    const early = await run(M.name, month('2026-07', [1, 1, 1, 1]), PERIOD('2026-07')); is('before the first month', [early.stop?.title, early.error.includes('Nothing was written')], ['2026-07 has no column', true]);
  });

  await T('free columns, no total', async () => {
    await X(async c => { const r = c.workbook.worksheets.getItem(S).getRange('E4:E11'); r.clear(); await c.sync(); }); await set('H1', [['Beside']]);
    await save({ ...M, ref: 'Monthly!A4:G11' }, NOV); const r = await run(M.name, DEC, PERIOD('2026-12')); is('uses the empty column', [r.address, await cells('H1'), await cells('E4:E6')], ['Monthly!E4:E11', [['Beside']], [['2026-12'], ['=E6+E7'], [47950]]]);
    is('the place stays', await names(), ['=Monthly!$A$4:$G$11']); await undo(); is('undo', await cells('E4:E11'), Array(8).fill([''])); is('undo of the look', await looks('E4', 'fill'), [null]);
  });

  await T('no gap in what stands above or below', async () => {
    await set('A15:F16', [['Store', 'A', 'B', 'C', 'D', 'E'], ['S1', 1, 2, 3, 4, 5]]); await save(M, NOV); const r = await run(M.name, DEC, PERIOD('2026-12'));
    is('only the cells of the table move', [r.written, await cells('A15:F16'), await cells('E4:F4')], [true, [['Store', 'A', 'B', 'C', 'D', 'E'], ['S1', 1, 2, 3, 4, 5]], [['2026-12', 'Total']]]); is('and it says so', asked[1].say.at(-1).includes('Only the cells of this table move to the right'), true); is('totals', await cells('F5:F6'), [['=SUM(B5:E5)'], ['=SUM(B6:E6)']]);
    await undo(); is('undo', [await cells('E4:F5'), await cells('E15:F15')], [[['Total', ''], ['=SUM(B5:D5)', '']], [['D', 'E']]]);
  });

  await T('other kinds of totals', async () => {
    await set('E5:F11', [['=B5+C5+D5', '=D5/C5-1'], ['=SUM($B6:D6)', '=D6'], ['=AVERAGE(B7:D7)', '=SUM(C7:D7)'], ['=SUM(B8:C8)', '=SUM(D8:D8)'], ...Array(3).fill(['', ''])]); await save({ ...M, ref: 'Monthly!A4:F11' }, NOV); const r = await run(M.name, DEC, PERIOD('2026-12'));
    is('extended', await cells('F5:G8'), [['=B5+C5+D5+E5', '=D5/C5-1'], ['=SUM($B6:E6)', '=D6'], ['=AVERAGE(B7:E7)', '=SUM(C7:E7)'], ['=SUM(B8:C8)', '=SUM(D8:D8)']]); is('the rest is told', r.may_still_end_at_the_old_month.formulas, ['Monthly!G5', 'Monthly!G6']);
  });

  await T('charts and formulas elsewhere', async () => {
    await on('Summary', s => { s.getRange('A3:A5').formulas = [['=SUM(Monthly!B11:D11)'], ['=Monthly!D11'], ['=SUM(Monthly!B11:C11)']]; }); await on(S, s => { s.getRange('A14').formulas = [['=SUM(B6:D6)']]; s.charts.add('ColumnClustered', s.getRange('A4:D7')).set({ name: 'Net sales by month' }); });
    await save(M, NOV); const r = await run(M.name, DEC, PERIOD('2026-12')); is('told', r.may_still_end_at_the_old_month, { charts: ['Net sales by month'], formulas: ['Monthly!A14', 'Summary!A3'] }); is('and shown', [old.length, old[0].from, old[0].to], [1, '2026-11', '2026-12']);
  });

  await T('months from new to old', async () => {
    await set('B4:D4', [["'2026-11", "'2026-10", "'2026-09"]]); await save(M, month('2026-11', [41250, 12400, 18200, 6900])); await run(M.name, DEC, PERIOD('2026-12'));
    is('in front', await cells('A4:F6'), [['Month', '2026-12', '2026-11', '2026-10', '2026-09', 'Total'], ['Furniture', '=B6+B7', '=C6+C7', '=D6+D7', '=E6+E7', '=SUM(B5:E5)'], ['Stores', 47950, 41250, 42800, 44100, '=SUM(B6:E6)']]); await undo(); is('undo', await cells('A4:F5'), [['Month', '2026-11', '2026-10', '2026-09', 'Total', ''], ['Furniture', '=B6+B7', '=C6+C7', '=D6+D7', '=SUM(B5:D5)', '']]);
  });

  await T('hidden column', async () => {
    await on(S, s => { s.getRange('D1').getEntireColumn().look({ columnHidden: true }); }); await save(M, NOV); await run(M.name, NOV, PERIOD('2026-11')); is('shown again', [await looks('D4', 'columnHidden'), /A hidden column is shown again/.test(last().text)], [[false], true]); await undo(); is('undo hides it', await looks('D4', 'columnHidden'), [true]);
  });

  await T('real dates and formulas in the headings', async () => {
    await set('B4:D4', [[46266, '=EDATE(B4,1)', '=EDATE(C4,1)']]); await on(S, s => { s.getRange('B4:D4').numberFormat = 'mmm-yy'; }); is('September', read(46266, 'mmm-yy').ym, '2026-09');
    const K = ['date', 'text', 'text', 'number'], d = rows => rows.map(r => [Date.parse(r[0] + '-01') / 864e5 + 25569, ...r.slice(1)]); await save(M, d(NOV), { kinds: K }); const r = await run(M.name, d(DEC), PERIOD('2026-12'), { kinds: K });
    is('heading', [r.added, await cells('E4'), await cells('E4', 'values')], [['2026-12'], [['=EDATE(D4,1)']], [[46357]]]);
  });

  await T('headings without a year', async () => {
    await set('B4:D4', [['T9', 'T10', 'T11']]); is('needs the year', await wrong(save(M, NOV)), 'The months in Monthly!A4:E11 have no year. Give year'); await save({ ...M, year: 2026 }, NOV); await run(M.name, DEC, PERIOD('2026-12')); is('December', await cells('E4'), [['T12']]);
    const r = await run(M.name, month('2027-01', [1, 1, 1, 1]), PERIOD('2027-01')); is('not another year', [r.stop?.title, asked.length], ['2027-01 is in another year', 2]);
  });

  await T('last months only', async () => {
    const rows = m => m.flatMap((x, i) => month(x, [i + 1, 2, 3, 4])); await save({ ...M, roll: true }, rows(['2026-09', '2026-10', '2026-11']), { used: PERIOD('2026-09', '2026-11') }); is('card', asked[0].facts.find(f => f[0] === 'New month')[1], 'The headings move on, the oldest month drops out');
    const r = await run(M.name, rows(['2026-10', '2026-11', '2026-12']), PERIOD('2026-10', '2026-12')); is('headings move', [r.written, r.cells, await cells('A4:F6')], [true, 12, [['Month', '2026-10', '2026-11', '2026-12', 'Total', ''], ['Furniture', '=B6+B7', '=C6+C7', '=D6+D7', '=SUM(B5:D5)', ''], ['Stores', 1, 2, 3, '=SUM(B6:D6)', '']]]); is('nobody is asked', asked.length, 1);
    await undo(); is('undo', await cells('B4:D6'), [['2026-09', '2026-10', '2026-11'], ['=B6+B7', '=C6+C7', '=D6+D7'], [41250, 42800, 44100]]); is('too many', (await run(M.name, rows(['2026-08', '2026-09', '2026-10', '2026-11']), PERIOD('2026-08', '2026-11'))).stop?.title, 'The query returns 4 months, and there are 3 columns');
  });

  await T('a name without a row', async () => {
    await save(M, NOV); const before = await cells('A4:F11'), r = await run(M.name, [...DEC, ['2026-12', 'Furniture', 'Live shopping', 3480]], PERIOD('2026-12'));
    is('stops', r.stop, { title: '“Furniture, Live shopping” has no row', text: 'Databricks has 3,480 for it in 2026-12. Without a row the total would be too low, so nothing was written.', fix: { add: ['“Furniture, Live shopping”'] } }); is('nothing written, nobody asked', [await cells('A4:F11'), asked.length], [before, 1]);
    is('zero is no reason', (await run(M.name, [...NOV, ['2026-11', 'Furniture', 'Live shopping', 0]], PERIOD('2026-11'))).written, true);
    is('a new group', (await run(M.name, [...NOV, ['2026-11', 'Textile', 'Stores', 9]], PERIOD('2026-11'))).stop?.title, '“Textile, Stores” has no row');
    await on(S, s => { s.getRange('8:8').insert(); }); await set('A8', [['Live shopping']]); is('after the row was added', [(await run(M.name, [...DEC, ['2026-12', 'Furniture', 'Live shopping', 3480]], PERIOD('2026-12'))).written, await cells('E8:E9')], [true, [[3480], ['=E10+E11']]]);
  });

  await T('rows of other names', async () => {
    await save(M, NOV); await on(S, s => { s.getRange('8:8').insert(); }); await set('A8', [['Textile']]);
    is('a new text that may be a group', (await run(M.name, NOV, PERIOD('2026-11'))).written, true); is('rows still right', await cells('D6:D11'), [[44100], [15180], [''], ['=D10+D11'], [20890], [8240]]);
    await set('A9', [['Lamps']]); is('a group with another name', (await run(M.name, NOV, PERIOD('2026-11'))).stop, { title: '2 names have no row', text: 'Databricks has “Lighting, Stores”: 20,890 in 2026-11, “Lighting, Online”: 8,240 in 2026-11. Without a row the total would be too low, so nothing was written.', fix: { add: ['“Lighting, Stores”', '“Lighting, Online”'] } });
    await set('A9', [['Lighting']]); await on(S, s => { s.getRange('7:7').insert(); }); await set('A7', [['Outlet']]); is('a name or a group?', (await run(M.name, NOV, PERIOD('2026-11'))).stop, { title: '“Outlet” in A7 is new', text: 'It can be a group or a name, so it is not certain to which group the rows below it belong. Nothing was written.', fix: { row: 'A7' } });
  });

  await T('the query', async () => {
    await save(M, NOV); const t = async (rows, o) => (await run(M.name, rows, PERIOD('2026-11'), o)).stop?.title;
    is('twice the same', await t([...NOV, NOV[0]]), 'The query returns “Furniture, Stores” twice for 2026-11'); is('no month', await t([['x', ...NOV[0].slice(1)]]), '“x” is not a month'); is('a column less', await t(NOV, { columns: ['month', 'category', 'channel', 'sales'] }), 'The query no longer returns “net_sales”');
    is('no rows', (await run(M.name, [], PERIOD('2026-11'))).note, 'The query returned no rows, so the cells were left as they were');
    await set('D6', [['=C6*2']]); is('a formula in the way', await t(NOV), 'D6 holds a formula'); await set('D6', [[1]]); await set('C4', [["'2026-11"]]); is('a month twice', await t(NOV), '2026-11 comes twice');
  });

  await T('moved, renamed and gone', async () => {
    await save(M, NOV); await on(S, s => { s.getRange('2:3').insert(); s.getRange('A:A').insert(true); s.name = 'Monthly 26'; }); const r = await run(M.name, DEC, PERIOD('2026-12')); is('follows', [r.address, r.error], ["'Monthly 26'!F6:F13", undefined]); is('the total', await cells('G8', 'formulas', 'Monthly 26'), [['=SUM(C8:F8)']]);
    is('where', await XL.ranges.places([saved(M.name)]), { [saved(M.name).key]: "'Monthly 26'!B6:G13" }); await undo(); is('undo on the renamed sheet', await cells('F6:G6', 'formulas', 'Monthly 26'), [['Total', '']]);
    await on('Monthly 26', (s, c) => { c.workbook.worksheets.add(S); s.delete(); }); const gone = await run(M.name, NOV, PERIOD('2026-11')); is('gone', gone.stop?.title, 'The cells of this range are gone'); is('in the list', (await XL.run('auto_list')).auto_ranges[0].address, 'its cells are gone');
  });

  await T('protected sheet and errors halfway', async () => {
    await save(M, NOV); await on(S, s => s.protect()); is('protected', (await run(M.name, NOV, PERIOD('2026-11'))).stop?.title, 'The sheet is protected'); await on(S, s => s.unprotect());
    if (isReal) return;
    const before = await cells('A4:F11'), set2 = XL.kit.withMerged; const steps = Mock.wb, lock = UI.approve; UI.approve = async q => { setTimeout(() => {}, 0); return lock(q); };
    Mock.fail = (name, o) => name === 'range.set' && o.c === 4 && o.nr === 8; const r = await run(M.name, DEC, PERIOD('2026-12')); Mock.fail = null; UI.approve = lock;
    is('told', /The cells were put back as they were\.$/.test(r.error), true); is('put back', await cells('A4:F11'), before); is('place', await names(), ['=Monthly!$A$4:$E$11']);
  });

  await T('a colleague changed the setup', async () => {
    await save(M, NOV); const theirs = JSON.parse(JSON.stringify(XL.store())); await run(M.name, DEC, PERIOD('2026-12')); is('the query and the other jobs stay', [saved(M.name).sql, saved(M.name).cols], [theirs.jobs[0].sql, theirs.jobs[0].cols]);
  });

  await T('set up again', async () => {
    await save(M, NOV); await run(M.name, NOV, PERIOD('2026-11')); const key = saved(M.name).key; await save({ ...M, name: 'net sales BY channel', sql: 'SELECT 3' }, NOV); is('changes the same one', [asked.at(-1).title, XL.store().jobs.length, saved('net sales BY channel').key === key, saved('net sales BY channel').sql], ['Change this auto range?', 1, true, 'SELECT 3']); await undo(); is('undo', saved(M.name).sql, 'SELECT 1');
    is('the name of a table', await (async () => { await XL.saveJob({ key: 'tt', name: 'Taken', sql: 'x', table: 'tblSales', mode: 'replace', keys: [], map: {} }); return wrong(save({ ...M, name: 'taken' }, NOV)); })(), 'There is an auto table with this name. Choose another name');
    await XL.run('auto_remove', { name: M.name }); is('unlinked', [saved(M.name), await names()], [undefined, []]); await undo(); is('undo of that', [saved(M.name).sql, await names()], ['SELECT 1', ['=Monthly!$A$4:$E$11']]);
  });

  await T('two at once', async () => {
    const r = await XL.run('range_save', { loads: [await load(M, COLS, KINDS, NOV, PERIOD('2026-11')), await load(D, LCOLS, LKINDS, LNOV.map((x, i) => i ? x : [...x.slice(0, 4), 801]), PERIOD('2026-11'))] }), q = asked[0];
    is('card', [q.title, q.yes, q.tables[0], q.warn, q.tables[1]], ['Save 2 auto ranges?', 'Save both', { head: ['Check: 2026-11', 'The same'], number: true, rows: [[M.name, '4 of 4 cells'], [D.name, '2 of 3 rows']] }, '1 difference. The data may have changed since those numbers were made.', { head: ['Cell', 'In the sheet', 'Databricks'], number: true, after: true, rows: [[{ ref: 'List!E2' }, '800', '801']], more: 0 }]);
    is('saved', [r.saved, XL.store().jobs.map(j => j.name)], [true, [M.name, D.name]]); await undo(); is('undo', [XL.store().jobs.length, await names()], [0, []]);
  });

  await T('list', async () => {
    const r = await listSave(); is('saved', [r.ranges[0].address, r.ranges[0].check.compared, r.ranges[0].check.same], ['List!A1:F4', 3, 3]); is('card', [asked[0].good, asked[0].facts.slice(1)], ['All 3 rows are the same', [['Where', { ref: 'List!A1:F4' }], ['Rows', 'Old rows make way for the new ones'], ['Columns', '5 filled by heading'], ['Kept', 'Formulas in Price']]]);
    const NEW = ['S1', 'S2', 'S3', 'S4', 'S5'].map((s, i) => ['2026-12', s, 'Desk', i + 1, 100 * (i + 1)]), g = await listRun(NEW);
    is('grows', [g.rows, g.removed, g.address, await cells('A1:F7', 'formulas', L)], [5, 3, 'List!A1:F6', [LIST[0], ...NEW.map((r, i) => [...r, `=E${i + 2}/D${i + 2}`]), Array(6).fill('')]]); is('the sum elsewhere grows along', await cells('B1', 'formulas', 'Summary'), [['=SUM(List!E2:E6)']]); is('text', last().text, 'Sales by store: 3 old rows replaced by 5 new rows'); is('nobody is asked', asked.length, 1);
    is('place', [await names(), saved('Sales by store').ref, saved('Sales by store').rows], [['=List!$A$1:$F$6'], 'List!A1:F6', 5]); await undo(); is('undo', [await cells('A1:F5', 'formulas', L), await names(), await cells('B1', 'formulas', 'Summary')], [[...LIST.map(r => r.map(v => String(v)[0] === "'" ? v.slice(1) : v)), Array(6).fill('')], ['=List!$A$1:$F$4'], [['=SUM(List!E2:E6)']]]);  // nothing is below the list, so its rows are emptied, not removed: the sum is the same
    await listRun(NEW.slice(0, 2)); is('shrinks', [await cells('A1:F5', 'formulas', L), saved('Sales by store').ref], [[LIST[0], ...NEW.slice(0, 2).map((r, i) => [...r, `=E${i + 2}/D${i + 2}`]), Array(6).fill(''), Array(6).fill('')], 'List!A1:F3']);
    await listRun(NEW.slice(0, 1)); is('one row', [await cells('A2:F3', 'formulas', L), saved('Sales by store').ref, saved('Sales by store').rows], [[[...NEW[0], '=E2/D2'], Array(6).fill('')], 'List!A1:F3', 1]); await listRun(NEW); is('grows again', [await cells('A2:A7', 'formulas', L), await cells('F6', 'formulas', L), last().text], [[...NEW.map(r => [r[0]]), ['']], [['=E6/D6']], 'Sales by store: 1 old row replaced by 5 new rows']);
    is('no rows', (await listRun([])).note, 'The query returned no rows, so the list was left as it was');
  });

  await T('list with something below it', async () => {
    await set('A6:B6', [['Note', 'Checked by Lan Nguyen']], L); await set('H3:H4', [['Beside'], ['it']], L); await listSave(); const NEW = Array.from({ length: 5 }, (_, i) => ['2026-12', 'S' + i, 'Desk', 1, 10]);
    await listRun(NEW); is('moves down', [await cells('A8:B8', 'formulas', L), await cells('H3:H4', 'formulas', L)], [[['Note', 'Checked by Lan Nguyen']], [['Beside'], ['it']]]); await listRun(NEW.slice(0, 2)); is('moves up', [await cells('A5:B5', 'formulas', L), await cells('A4', 'formulas', L)], [[['Note', 'Checked by Lan Nguyen']], [['']]]);
    is('total row in it', /Row 4 holds formulas/.test(await wrong((async () => { await set('A4:F4', [['Total', '', '', '=SUM(D2:D3)', '=SUM(E2:E3)', '']], L); return listSave({ ...D, name: 'Other' }); })())), true);
  });

  await T('headings of a list', async () => {
    await listSave(); await set('E1', [['Revenue']], L); const r = await listRun(LNOV); is('changed', r.stop, { title: 'The heading “Net sales” is gone', text: 'E1 now says “Revenue”. Nothing was written.', fix: { heading: 'Net sales', now: 'Revenue' } });
    await set('E1', [['Net sales']], L); await on(L, s => { s.getRange('C:C').insert(true); }); await set('C1:C4', [['Remark'], ['a'], ['b'], ['c']], L); await listRun([...LNOV].reverse()); is('moved, with a remark beside it', await cells('A2:G4', 'formulas', L), [['2026-11', 'S3', 'c', 'Chair', 6, 540, '=F2/E2'], ['2026-11', 'S2', 'b', 'Lamp', 10, 250, '=F3/E3'], ['2026-11', 'S1', 'a', 'Desk', 4, 800, '=F4/E4']]);
    is('none fits', /No query column matches a heading/.test(await wrong(save({ ...D, name: 'x', map: {} }, [[1]], { columns: ['zzz'], kinds: ['number'] }))), true);
  });

  await T('empty list', async () => {
    await on(L, s => { s.getRange('A2:F4').clear(); }); const r = await listSave({ ...D, ref: 'List!A1:F2' }); is('nothing to compare', [r.ranges[0].check.note, asked[0].note, asked[0].good], ['The cells are still empty, so there is nothing to compare', 'The cells are still empty, so there is nothing to compare', undefined]);
    await listRun(LNOV); is('filled', [await cells('A2:E5', 'formulas', L), last().text], [[...LNOV, Array(5).fill('')], 'Sales by store: 3 rows added']);
  });

  await T('list under a filter and merged cells', async () => {
    if (isReal) return; await listSave(); Mock.wb.sheets.find(s => s.name === L).filtered = true; await listRun(LNOV); is('filter', [last().text.includes('The filters on the list were cleared'), Mock.wb.sheets.find(s => s.name === L).filtered], [true, false]);
    Mock.wb.sheets.find(s => s.name === L).merged = ['A8:H8']; await set('A8', [['A wide note']], L); await set('G3', [['x']], L); const r = await listRun([...LNOV, ...LNOV]); is('no room', r.stop?.title ?? r, 'There is no room for this list'); await set('G3', [['']], L); is('room', (await listRun([...LNOV, ...LNOV.map(r => ['2026-12', ...r.slice(1)])])).written, true);
  });

  await T('deleting the sheet tells', async () => { await save(M, NOV); answer = false; await XL.run('sheet', { sheet: S, action: 'delete' }); is('names the range', asked.at(-1).note.includes('Auto ranges on it: Net sales by channel.'), true); });

  await fresh().catch(() => {}); for (const n of [S, L, 'Summary']) await X(async c => { const o = c.workbook.worksheets.getItemOrNullObject(n); await c.sync(); if (!o.isNullObject) o.delete(); await c.sync(); });
  Object.assign(UI, own);
  return (fails ? `${fails} of ${count} FAILED\n` + log.join('\n') : `PASS (${count} checks)`);
};
