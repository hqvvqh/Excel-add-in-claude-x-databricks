/* What the page does in a workbook: rows into tables, undo, search, looks, charts. The same checks run in three places:
     node test/fill_test.js         on the stand-in for Excel (test/mock-excel.js)
     node test/fill_test.js addin   through the C# code of the add-in, on a made-up Excel (addin/test)
     python test/self_test.py       in the real Excel, in the workbook "Sales pack Nov-26.xlsx" with the empty sheets Data and Report
   where: 'mock', 'addin' or 'excel'. tell: only for the made-up Excel. Returns what to print. */
globalThis.fillCases = async ({ where, tell }) => {
  const isMock = where === 'mock', isReal = where === 'excel', changes = [], asked = [], own = { approve: UI.approve, changed: UI.changed };
  let answer = true, fails = 0, count = 0, n = 0;
  const log = [], is = (what, a, b) => { count++; const x = JSON.stringify(a), y = JSON.stringify(b); if (x !== y) { fails++; log.push(`FAIL ${what}\n  got  ${x}\n  want ${y}`); } };
  UI.approve = async q => { asked.push(q); return answer; }; UI.changed = c => { changes.push(c); };
  try { await cases(); } catch (e) { fails++; log.push(`CRASH after ${count} checks: ${e.stack || e}`); }
  Object.assign(UI, own);
  return `${fails ? `${fails} of ${count} FAILED` : `PASS ${count} checks`}${log.map(x => '\n' + x).join('')}`;

  async function cases() {
  const cols = ['month', 'store', 'net_sales'], kinds = ['text', 'text', 'number'], used = [{ name: 'from_date', type: 'date', value: '2026-11-01' }];
  const run = async (job, data, c = cols, k = kinds) => { n++; await XL.run('load_start', { load: n, job, used, columns: c, kinds: k, by: 'Lan' }); await XL.run('load_rows', { load: n, rows: JSON.parse(JSON.stringify(data)) }); return XL.run('load_end', { load: n }); };
  const job = () => XL.store().jobs.find(j => j.table === 'tblSales'), as = o => XL.saveJob({ ...job(), at: 1, ...o });
  const undo = () => changes.at(-1).undo().then(() => changes.pop());

  /* looking at the workbook and typing in it */
  const at = (c, name) => c.workbook.worksheets.getItem(name);
  const dump = name => Excel.run(async c => { const u = at(c, name).getUsedRangeOrNullObject(); u.load('rowIndex,columnIndex,rowCount,columnCount'); await c.sync(); const r = at(c, name).getRangeByIndexes(0, 0, u.rowIndex + u.rowCount, u.columnIndex + u.columnCount); r.load('formulas'); await c.sync(); return r.formulas; });
  const type = (name, row, column, rows) => Excel.run(async c => { at(c, name).getRangeByIndexes(row, column, rows.length, rows[0].length).formulas = rows.map(r => r.map(v => typeof v === 'string' && v && v[0] !== '=' ? "'" + v : v)); });
  const sheets = () => Excel.run(async c => { const l = c.workbook.worksheets; l.load('items/name'); await c.sync(); return l.items.map(s => s.name); });
  const size = (name = 'tblSales') => Excel.run(async c => { const r = c.workbook.tables.getItemOrNullObject(name).getRange(); r.load('rowCount'); await c.sync(); return r.isNullObject ? 0 : r.rowCount; });
  const sheet = () => dump('Data'), table = async () => (await sheet()).slice(1, await size()), below = async () => (await sheet()).findIndex(r => r[0] === 'Below the table'), second = async () => (await table()).map(r => r[1]);
  const vat = (rows, from) => rows.map((r, i) => [...r.slice(0, 3), r[3] ?? '', `=C${from + i}*0.1`]);

  if (!isMock) {  // the sample workbook, which mock-excel.js has from the start
    await Excel.run(async c => { at(c, 'Data').getRange('A1:B5').numberFormat = '@'; });
    await type('Data', 0, 0, [['Month', 'Store', 'Net sales', 'Note', 'VAT'], ['2026-10', '0101', 1200, 'ok', '=C2*0.1'], ['2026-10', '0102', 900, '', '=C3*0.1'], ['2026-11', '0101', 5, 'old', '=C4*0.1'], ['2026-11', '0102', 6, '', '=C5*0.1']]);
    await type('Data', 7, 0, [['Below the table']]); await type('Report', 0, 0, [['Total', '=1/0']]);
    await Excel.run(async c => { at(c, 'Data').tables.add('A1:E5', true).name = 'tblSales'; });
  }
  const start = await table(), oct = start.slice(0, 2);
  is('sample', [start.length, start[0], await sheets()], [4, ['2026-10', '0101', 1200, 'ok', '=C2*0.1'], ['Data', 'Report']]);

  await XL.run('auto_save', { name: 'Sales by store', table: 'tblSales', sql: 'select month, store, net_sales from main.sales.daily where d between :from_date and :to_date', columns: cols, mode: 'key', keys: ['Month'] });

  // key: the same period is replaced, typed notes stay with their row
  const nov = [['2026-11', '0102', 950], ['2026-11', '0101', 1300], ['2026-11', '0103', 400]];
  is('key result', (await run(job(), nov)).removed, 2);
  is('key', await table(), [...oct, ...vat([[...nov[0]], [...nov[1], 'old'], nov[2]], 4)]);
  is('what is below stays', await below(), 7);
  await run(job(), nov); is('key twice', (await table()).length, 5); is('key twice, note', (await table())[3][3], 'old');
  await undo(); await undo(); is('undo', await table(), start); is('undo, table size', await size(), 5);

  // key with the period spread over the table
  await as({ mode: 'replace' });
  const mixed = [['2026-10', '1', 1], ['2026-11', '1', 2], ['2026-10', '2', 3], ['2026-11', '2', 4], ['2026-10', '3', 5]];
  await run(job(), mixed); await type('Data', 2, 3, [['n2'], ['n3'], ['n4']]); await type('Data', 3, 4, [[99]]);
  const before = await table(); await as({ mode: 'key' });
  await run(job(), [['2026-11', '2', 40], ['2026-11', '9', 90]]);
  is('spread', await table(), [['2026-10', '1', 1, '', '=C2*0.1'], ['2026-10', '2', 3, 'n3', 99], ['2026-10', '3', 5, '', '=C4*0.1'], ['2026-11', '2', 40, 'n4', '=C5*0.1'], ['2026-11', '9', 90, '', '=C6*0.1']]);
  is('spread, lost note is told', /What you typed in Note was removed for 1 row that/.test(changes.at(-1).text), true);
  await undo(); is('spread, undo', await table(), before);

  // growing pushes down what is in the way and keeps one empty row; shrinking moves nothing
  await run(job(), Array.from({ length: 7 }, (_, i) => ['2026-12', String(i), i])); is('grown', [await size(), await below()], [13, 14]);
  await as({ mode: 'replace' }); await run(job(), [['2026-12', '0109', 7]]); is('shrunk', [await size(), await below(), (await sheet())[2].every(v => v === '')], [2, 14, true]);
  await undo(); is('undo of a shrink', await size(), 13); is('undo of a shrink, formulas', (await table()).map(r => r[4])[11], '=C13*0.1');

  // key with dates: rows of the period that is loaded, with another date than the query gives, stay and are told
  const day = d => Date.parse(d) / 864e5 + 25569, dated = ['date', 'text', 'number'], october = [{ name: 'from_date', type: 'date', value: '2026-10-01' }, { name: 'to_date', type: 'date', value: '2026-10-31' }];
  const load = async (data, period) => { n++; await XL.run('load_start', { load: n, job: job(), used: period, columns: cols, kinds: dated }); await XL.run('load_rows', { load: n, rows: data }); return XL.run('load_end', { load: n }); };
  await as({ mode: 'replace' }); await load([[day('2026-09-30'), '1', 1], [day('2026-10-31'), '1', 2], [day('2026-10-31'), '2', 3]], october); await as({ mode: 'key' });
  is('other date in the same period', [(await load([[day('2026-10-01'), '1', 4]], october)).same_period_rows_kept, await size()], [2, 5]);
  is('other date is told', /2 old rows of this period stayed: the new data has no row with the same Month\. Check that nothing is counted twice$/.test(changes.at(-1).text), true);
  await undo(); await load([[day('2026-10-31'), '1', 4]], october); is('same date is not told', [/stayed/.test(changes.at(-1).text), await size()], [false, 3]);
  await undo(); await load([[day('2026-10-01'), '1', 4]], october.slice(0, 1)); is('a query with only the start', /stayed/.test(changes.at(-1).text), true); await undo(); await undo();

  // append, and the question before the same period is added twice
  await as({ mode: 'append', used: [] }); const had = await size(); await run(job(), [['2027-01', '1', 1]]); is('append', [await size(), (await table()).at(-1)], [had + 1, ['2027-01', '1', 1, '', `=C${had + 1}*0.1`]]);
  answer = false; is('append twice asks', (await run(job(), [['2027-01', '1', 1]])).written, false); answer = true;
  await undo(); is('append undo', await size(), had);

  // first replace asks, no rows changes nothing, a missing column is told
  await as({ mode: 'replace', at: 0 }); answer = false; is('first replace asks', (await run(job(), nov)).written, false); answer = true;
  is('no rows', (await run(job(), [])).written, false);
  is('column gone', await run({ ...job(), map: { ...job().map, store: 'Shop' } }, nov).catch(e => /no longer has the column “Shop”/.test(e.message)), true);

  // text stays text
  const tick = isReal ? "x'" : "'x";  // see FACT below
  await as({ mode: 'replace' }); await run(job(), [['MAR1', '=1+1', 1], ['1/2', '0007', 2], [tick, '-', 3]]); is('text stays text', (await table()).map(r => r.slice(0, 2)), [['MAR1', '=1+1'], ['1/2', '0007'], [tick, '-']]);

  // Excel refuses a write halfway: everything back, automatic calculation back
  const good = await table(), P = Excel.Range.prototype, real = Object.getOwnPropertyDescriptor(P, 'formulasR1C1'); let left = 2;  // the data is in, the formulas are not
  Object.defineProperty(P, 'formulasR1C1', { ...real, set(v) { real.set.call(this, --left === 0 ? [['too', 'many', 'columns', 'for', 'this', 'range', 'x', 'y', 'z']] : v); } });
  is('error halfway', await run(job(), [...nov, ...mixed]).catch(e => e.message), 'The number of rows or columns does not match the range The table was put back as it was.'); Object.defineProperty(P, 'formulasR1C1', real);
  is('error halfway, table', await table(), good); is('calculation is automatic again', [await Excel.run(async c => { c.workbook.load('calculationMode'); await c.sync(); return c.workbook.calculationMode; }), localStorage.getItem('calculation-before-load')], ['Automatic', null]);

  // a protected sheet is told before anything changes
  await Excel.run(async c => at(c, 'Data').protect()); is('protected', await run(job(), nov).catch(e => e.message), 'The sheet is protected. Unprotect it and try again.'); await Excel.run(async c => at(c, 'Data').unprotect());

  // undo asks when somebody changed something in the meantime
  const longer = () => Excel.run(async c => { const t = c.workbook.tables.getItem('tblSales'); t.resize(t.getRange().getResizedRange(1, 0)); });
  await as({ mode: 'append', used: [] }); await run(job(), [['2027-02', '1', 1]]); await longer(); asked.length = 0; answer = false;
  is('undo after new rows asks', [await changes.at(-1).undo(), asked.length, await size()], [false, 1, good.length + 3]); answer = true; await undo(); is('undo after new rows', await table(), good);
  await XL.run('write', { sheet: 'Data', cell: 'H1', values: [['a', 'b']] }); await type('Data', 0, 8, [['mine']]); answer = false; asked.length = 0;
  is('undo of changed cells asks', [await changes.at(-1).undo(), asked.length, (await sheet())[0][8]], [false, 1, 'mine']); answer = true; await undo(); is('undo of a write', (await sheet())[0].length, 5);
  await XL.run('write', { sheet: 'Fresh', cell: 'A1', values: [['a']] }); await type('Fresh', 5, 0, [['mine']]); answer = false;
  is('new sheet with more in it stays', [await changes.at(-1).undo(), (await sheets()).at(-1)], [false, 'Fresh']); answer = true; await undo(); is('new sheet undone', (await sheets()).includes('Fresh'), false);

  // text of the query follows the column: numbers stay numbers, codes stay codes
  await as({ mode: 'replace' }); await run(job(), [['2026-11', '1', 1]]); await Excel.run(async c => { at(c, 'Data').getRange('B2:B30').numberFormat = 'General'; });
  const put = l => type('Data', 1, 1, l.map(x => [x])), years = [['m', '2022', 1], ['m', 'Closed', 2], ['m', '007', 3], ['m', '-1.50', 4], ['m', '1234567890123456', 5]];
  await run(job(), years); is('new text stays text', await second(), ['2022', 'Closed', '007', '-1.50', '1234567890123456']);
  await put([2021, 'Closed', 2019, 2018, '2017']); await run(job(), years); is('years stay numbers', await second(), [2022, 'Closed', '007', -1.5, '1234567890123456']);
  await run(job(), years); is('years stay numbers, again', (await second())[0], 2022); await undo(); await undo(); is('years undone', await second(), [2021, 'Closed', 2019, 2018, '2017']);
  await put(['2021', '2020', 2019, '2018', '2017']); await run(job(), years); is('mostly text stays text', (await second())[0], '2022');
  await put([2021, 2020, 2019, 2018, 2017]); await as({ mode: 'append' }); await run(job(), [['m', '2023', 9]]); is('added year is a number', (await second()).at(-1), 2023);
  await as({ mode: 'key', keys: ['Store'] }); is('year as key', (await run(job(), [['m', '2023', 8], ['m', '2021', 7]])).removed, 2); is('year as key, rows', (await second()).slice(-2), [2023, 2021]);
  await as({ mode: 'replace' }); await run(job(), nov);

  // new table, and a table in the way
  await run({ name: 'Top SKU', sql: 'select 1' }, [['2026-11', '007', 1.5]]); is('new table', await dump('Top SKU'), [cols, ['2026-11', '007', 1.5]]);
  is('new table saved', [XL.store().jobs.at(-1).table, await size('Top_SKU')], ['Top_SKU', 2]);
  await undo(); is('new table undone', [await sheets(), XL.store().jobs.length], [['Data', 'Report'], 1]);
  const made = await run({ name: 'Trend', sql: 'select 1', mode: 'key', keys: ['month'] }, [['2026-10', 'a', 1], ['2026-11', 'a', 2]]), trend = () => XL.store().jobs.at(-1);
  is('new table keeps history when asked', [made.mode, made.keys, trend().mode, trend().keys], ['key', ['month'], 'key', ['month']]);
  await run(trend(), [['2026-12', 'a', 3]]); is('the next period leaves the others', (await dump('Trend')).slice(1).map(r => r[0]), ['2026-10', '2026-11', '2026-12']); await undo(); await undo();
  is('key that is not a column', await run({ name: 'Y', sql: 'select 1', mode: 'key', keys: ['Period'] }, nov).catch(e => e.message), 'To replace the same period, choose key columns that the query returns: month, store, net_sales');
  is('and no table was made', (await sheets()).includes('Y'), false);
  is('into a table', await run({ name: 'X', sql: 'select 1', sheet: 'Data', cell: 'A1' }, nov).catch(e => e.message), 'There is no room at Data!A1:C4: it would run into table tblSales. Choose another cell or sheet');
  await XL.run('write', { sheet: 'Data', cell: 'H1', values: [['x', 'keep']] }); answer = false; is('area with data asks', (await run({ name: 'X', sql: 'select 1', sheet: 'Data', cell: 'G1' }, nov)).written, false); answer = true;
  await run({ name: 'X', sql: 'select 1', sheet: 'Data', cell: 'G1' }, nov); is('area overwritten', (await sheet())[1].slice(6), nov[0]); await undo(); is('area back', (await sheet())[0].slice(5), ['', '', 'x', 'keep']); await undo();

  // the user renames a table, or copies it: the name goes first, then the mark
  const rename = (from, to) => Excel.run(async c => { c.workbook.tables.getItem(from).name = to; });
  await rename('tblSales', 'tblOther'); is('renamed table is found', (await run(job(), nov)).table, 'tblOther'); await undo(); is('undo keeps the new name', XL.store().jobs[0].table, 'tblOther');
  await rename('tblOther', 'tblSales'); await run(XL.store().jobs[0], nov); is('and the old name again', XL.store().jobs[0].table, 'tblSales'); await undo();
  const copy = [{ name: 'tblSales2', mark: job().key }, { name: 'tblSales', mark: job().key }, { name: 'x', mark: null }];
  is('a copy has the same mark', [XL.tableOf(copy, job()).name, XL.tableOf(copy.slice(0, 1), job()).name, XL.tableOf(copy.slice(2), job()) ?? 'none'], ['tblSales', 'tblSales2', 'none']);
  is('a mark of a job that is gone', XL.tableOf([{ name: 'tblSales', mark: 'old1' }], job())?.name, 'tblSales');

  // several people have the file open: a run or a change here leaves alone what a colleague changed meanwhile
  const other = edit => Excel.run(async c => { const x = c.workbook.ask('setup.get'); await c.sync(); const s = JSON.parse(x.value); edit(s); c.workbook.do('setup.set', JSON.stringify(s)); });
  const theirs = s => { const j = s.jobs.find(j => j.table === 'tblSales'); Object.assign(j, { sql: 'select 2', name: 'New name' }); s.params.find(p => p.name === 'to_date').value = 'yesterday'; }, now = () => { const { sql, name, by } = job(); return [sql, name, by, XL.store().params.map(p => p.value)]; };
  await as({ by: 'Minh' }); const mine = job(), period = XL.store().params.map(p => p.name); await other(theirs); is('a colleague changed it, this page does not know yet', job().sql, mine.sql);
  await run(mine, nov); is('run keeps their query', now(), ['select 2', 'New name', 'Lan', ['prev_month_start', 'yesterday']]); is('run is saved', [job().rows, job().at > 1], [3, true]);
  await undo(); is('undo of the run too', now(), ['select 2', 'New name', 'Minh', ['prev_month_start', 'yesterday']]);
  await other(s => { s.jobs[0].sql = 'select 3'; }); await XL.saveParam({ name: 'from_date', type: 'date', value: 'month_start' }); is('so does a new period', now(), ['select 3', 'New name', 'Minh', ['month_start', 'yesterday']]); is('parameters stay in their order', XL.store().params.map(p => p.name), period);
  await other(s => { s.jobs[0].mode = 'append'; }); await Promise.all([XL.saveJob({ key: mine.key, name: 'A' }), XL.saveJob({ key: mine.key, keys: ['Store'] }), XL.saveParam({ name: 'x', type: 'text', value: '1' })]); is('changes at the same moment', [job().name, job().keys, job().mode, XL.store().params.length], ['A', ['Store'], 'append', 3]);
  await other(s => { s.jobs = []; }); await run({ ...mine, mode: 'replace' }, nov); is('unlinked by them stays unlinked', XL.store().jobs.length, 0); await undo(); is('also after undo', XL.store().jobs.length, 0);
  await XL.saveJob(mine);

  // its table is not in this workbook: setups that were imported with version 2.4 or older
  await XL.saveJob({ key: 'old', name: 'New', table: 'tblNew', create: true, sql: 'select 1', map: { month: 'Month', store: 'Store', net_sales: 'Net sales' }, mode: 'replace', keys: [] }); const made2 = () => XL.store().jobs.find(j => j.key === 'old');
  await run(made2(), [['2026-11', '009', 2]]); is('its table is created', [await size('tblNew'), 'create' in made2(), made2().rows], [2, false, 1]);
  await undo(); is('created, undo', [(await XL.listTables()).some(t => t.name === 'tblNew'), made2().create, 'at' in made2()], [false, true, false]); await XL.forget('old');

  // reading
  await XL.run('write', { sheet: 'Report', cell: 'A5', values: [['Grand total', '=SUM(Nowhere)', 5]] });
  is('search', (await XL.run('search', { text: 'grand' })).hits.map(h => h.cell), ['Report!A5']);
  is('search errors', (await XL.run('search', { text: '#' })).hits.map(h => [h.cells, h.value]), [['Report!B1', '#DIV/0!'], ['Report!B5', '#NAME?']]);
  is('search, no such sheet', await XL.run('search', { text: 'x', sheet: 'Nope' }).catch(e => e.message), 'There is no sheet named Nope');
  await XL.run('write', { sheet: 'Stray ', cell: 'A5', values: [['Grand total']] }); is('stray space in a sheet name', [(await XL.run('search', { text: 'grand', sheet: 'stray' })).count_by_sheet, (await XL.run('read', { range: 'Stray!A5' })).values], [{ 'Stray ': 1 }, [['Grand total']]]);
  await XL.run('write', { sheet: 'Stray', cell: 'A9', values: [['x']] }); is('no second sheet', (await sheets()).filter(x => x.trim() === 'Stray').length, 1);
  const r = await XL.run('read', { sheet: 'Data', range: 'A1:E4' }); is('read: formulas as a block', r.formulas, { 'E2:E4': '=C2*0.1' });
  const o = await XL.run('overview'); is('overview', [Object.keys(o), o.tables[0]], [['sheets', 'tables', 'pivot_tables', 'names'], { name: 'tblSales', address: 'Data!A1:E4' }]); is('context', (await XL.context()).workbook, 'Sales pack Nov-26.xlsx');

  // looks, and their undo
  const look = names => Excel.run(async c => { const l = at(c, 'Data').getRange('A1:C3').getLooks(names); await c.sync(); return JSON.stringify(l.value); }), all = ['bold', 'fill', 'numberFormat', 'color'], was = await look(all);
  await XL.run('format', { sheet: 'Data', range: 'B1:C2', bold: true, fill: '#FFEE00', number_format: '0.0', font_color: 'red' }); is('looks changed', (await look(all)) !== was, true); await undo(); is('looks undone', await look(all), was);

  // what only the add-in does, in Excel or the made-up one
  if (!isMock) {
    const sees = (sheet, range, names) => Excel.run(async c => { const l = at(c, sheet).getRange(range).getLooks(names); await c.sync(); return l.value; }), one = async (range, names) => Object.values(await sees('Work', range, names)).map(all => all[0][4]);
    is('the setup is in the workbook', JSON.parse(await Excel.run(async c => { const x = c.workbook.ask('setup.get'); await c.sync(); return x.value; })), Excel.settings.get());

    // a formula that Excel refuses: which one, and nothing stays behind
    const here = (await XL.selection()).sheet; await XL.run('write', { sheet: 'Work', cell: 'A1', values: [[1, 2], [3, 4]] }); is('a new sheet does not take the user away', (await XL.selection()).sheet, here);
    is('refused formula', await XL.run('write', { sheet: 'Work', cell: 'A1', values: [['a', '=1+1'], ['b', '=1+)']] }).catch(e => e.message), 'Excel does not accept the formula in Work!B2: =1+)');
    is('refused formula, cells', await dump('Work'), [[1, 2], [3, 4]]);

    if (tell) {  // Excel is busy: wait, go on from the same step, and tell the user
      const events = []; await Excel.start({ selection: () => events.push('selection'), workbook: () => events.push('workbook'), busy: () => events.push('busy') });
      tell('!typing 25'); await XL.run('write', { sheet: 'Work', cell: 'A5', values: [['x']] }); is('waits while a cell is edited', [(await dump('Work'))[4][0], events], ['x', ['busy', 'busy']]);
      tell('!busy 1'); await XL.run('write', { sheet: 'Work', cell: 'A6', values: [['y', '=1+2']] }); is('busy halfway', (await dump('Work'))[5], ['y', '=1+2']);
      tell('!file Other.xlsx'); is('another file', [(await XL.context()).workbook, events.at(-1)], ['Other.xlsx', 'workbook']);
    }

    // long texts, empty cells, errors, true and false, numbers with every digit
    const long = 'x'.repeat(9000), row = [long, '', true, 0.1 + 0.2, 1e21, 'é “ \\ \n', null];
    await Excel.run(async c => { at(c, 'Work').getRange('A8:G8').values = [row]; }); is('values', await Excel.run(async c => { const r = at(c, 'Work').getRange('A8:G8'); r.load('values'); await c.sync(); return r.values[0]; }), [...row.slice(0, 6), '']);

    // lines between cells belong to both, and come back
    const lines = () => sees('Work', 'A1:C4', ['borders']).then(JSON.stringify);
    await Excel.run(async c => { at(c, 'Work').getRange('A1:B2').border('all', 'Continuous', '#FF0000'); }); const old = await lines();
    for (const border of ['none', 'all', 'bottom', 'top']) { await XL.run('format', { sheet: 'Work', range: 'B2:C3', border }); is(`border ${border}`, (await lines()) !== old, true); await undo(); is(`border ${border} undone`, await lines(), old); }
    const names = ['columnWidth', 'wrap', 'align', 'italic', 'size', 'name'], plain = await one('A2', names), width = () => one('A2', ['columnWidth']);
    await XL.run('format', { sheet: 'Work', range: 'A1:B6', column_width: 30, wrap: true, align: 'Center', italic: true, font_size: 14, font_name: 'Arial', freeze_rows: 1 });
    is('all looks', await one('A2', names), [30, true, -4108, true, 14, 'Arial']); await undo(); is('all looks undone', await one('A2', names), plain);
    await XL.run('format', { sheet: 'Work', range: 'B1:B6', column_width: 30 }); await XL.run('format', { sheet: 'Work', range: 'B1:B6', autofit: true }); is('autofit', (await one('B2', ['columnWidth']))[0] < 10, true); await undo(); is('autofit undone', await one('B2', ['columnWidth']), [30]); await undo(); is('width undone', await one('B2', ['columnWidth']), await width());
    is('no such colour', await XL.run('format', { sheet: 'Work', range: 'A1', fill: 'bluish' }).catch(e => e.message), '“bluish” is not a colour. Use a code such as #1F4E79');

    // merged cells
    await Excel.run(async c => { at(c, 'Data').getRange('A12:B13').merge(); at(c, 'Data').getRange('D9:E9').merge(); });
    is('merged', await Excel.run(async c => { const m = at(c, 'Data').getRange('A1:H40').getMergedAreasOrNullObject(); await c.sync(); return m.items.map(Object.values); }), [[8, 3, 1, 2], [11, 0, 2, 2]]);

    // the user's filter goes back on the new rows
    await as({ mode: 'replace' }); const filter = f => Excel.run(async c => { const t = c.workbook.tables.getItem('tblSales'); if (f) for (const [k, v] of Object.entries(f)) t.filter(k, v); t.load('isDataFiltered,criteria'); await c.sync(); return t.isDataFiltered && t.criteria; });
    const three = ['=0101', '=0102', '=0109']; await filter({ Store: { values: three }, 'Net sales': { operator: 1, criterion1: '>5', criterion2: '<9000' } }); const filters = await filter();
    await run(job(), nov); is('filter', [await filter(), filters[1].values, filters[0]], [filters, three, null]); is('filter, all rows are there', await size(), 4);

    // a large load moves the selection out of the table for as long as it takes, and back
    const picked = () => Excel.run(async c => { const r = c.workbook.getSelectedRanges(); r.load('address'); await c.sync(); return r.address; }), many = n => Array.from({ length: n }, (_, i) => ['2026-11', String(i), i]); await XL.go('Data!B2:C3');
    is('the table at the selection', (await XL.listTables()).filter(t => t.selected).map(t => t.name), ['tblSales']); is('quote', (await XL.quoteSelection()).map(q => [q.ref, q.cells, q.preview]), [['Data!B2:C3', 4, '0102 · 950\n0101 · 1300']]);
    await run(job(), many(12000)); is('large load', [await size(), (await table()).at(-1), await picked()], [12001, ['2026-11', '11999', 11999, '', '=C12001*0.1'], 'Data!B2:C3']); await undo(); is('large load undone', [await size(), await picked()], [4, 'Data!B2:C3']); await XL.goTable(job()); is('go to a table', await picked(), 'Data!A1:E4');
    if (isReal) for (const [what, rows] of [['more rows', 50000], ['the same number again', 50000], ['back to a few', 10]]) { const t = performance.now(); await run(job(), many(rows)); log.push(`TIME ${what}: ${rows.toLocaleString('en-GB')} rows x 5 columns in ${((performance.now() - t) / 1000).toFixed(1)} s`); }

    // cells that go to another workbook: from the first cell that was asked for, results, text that stays text, and number formats where there are none yet
    const look = (name, a) => Excel.run(async c => { const r = at(c, name).getRange(a).getLooks(['numberFormat']); await c.sync(); return r.value.numberFormat[0][4]; }), read = name => Excel.run(async c => { const r = at(c, name).getRange('B3:E4'); r.load('values'); await c.sync(); return r.values; });
    await type('Work', 60, 1, [['0101', 46327, 'TRUE', '=1/0'], ['=C61', '', 12.5, '=C61+1']]); await Excel.run(async c => { at(c, 'Work').getRange('C61').numberFormat = 'yyyy-mm-dd'; });
    const got = await XL.run('to_copy', { sheet: 'work', range: 'A60:H90' });
    is('cells to copy', [got.address, got.values], ['Work!A60:E62', [['', '', '', '', ''], ['', "'0101", 46327, "'TRUE", '#DIV/0!'], ['', 46327, '', 12.5, 46328]]]);
    await XL.run('write', { sheet: 'Copied', cell: 'A2', values: got.values, looks: got.looks }); is('copied', [await read('Copied'), await look('Copied', 'C3'), await look('Copied', 'B3')], [[['0101', 46327, 'TRUE', '#DIV/0!'], [46327, '', 12.5, 46328]], 'yyyy-mm-dd', 'General']);
    await undo(); is('copy undone', (await sheets()).includes('Copied'), false);
    await Excel.run(async c => { c.workbook.worksheets.add('Copied').getRange('C3').numberFormat = '#,##0'; }); await XL.run('write', { sheet: 'Copied', cell: 'A2', values: got.values, looks: got.looks }); is('a format that is there stays', await look('Copied', 'C3'), '#,##0');
    await undo(); is('copy undone, the sheet stays', await read('Copied'), [['', '', '', ''], ['', '', '', '']]); await Excel.run(async c => { at(c, 'Copied').delete(); at(c, 'Work').getRange('A60:E62').clear(); });
    is('nothing to copy', [await XL.run('to_copy', { sheet: 'Work', range: 'A60:H90' }).catch(e => e.message), await XL.run('to_copy', { sheet: 'Nope', range: 'A1' }).catch(e => e.message)], ['A60:H90 is empty', 'There is no sheet named Nope']);

    // charts and pictures
    const png = async a => { const x = (await XL.run('look', a)).png; return isReal ? /^iVBORw0KGgo/.test(x) && x.length > 400 : x; }, charts = async () => (await XL.run('overview')).sheets.find(s => s.name === 'Work').charts;
    await XL.run('chart', { sheet: 'Work', name: 'Trend', type: 'ColumnClustered', source: 'Work!A1:B4', title: 'Net sales', legend: 'Bottom', gridlines: false, axis_format: '#,##0', position: 'D2:J20', series: [{ index: 0, color: '#1F4E79', name: 'Net' }, { index: 1, type: 'Line', secondary_axis: true, color: '#00A651' }], labels: true, label_format: '0.0', gap_width: 60 });
    is('chart', [await charts(), await png({ chart: 'Trend', sheet: 'Work' })], [['Trend'], isReal || 'chart']);
    await undo(); is('chart undone', await charts(), []);
    for (const type of ['Line', 'Pie', 'BarStacked', 'XYScatter']) { await XL.run('chart', { sheet: 'Work', name: 'One', type, source: 'Work!A1:B4', title: type, position: 'D2:J20' }); } is('one chart, changed three times', await charts(), ['One']);
    await XL.run('chart', { sheet: 'Work', name: 'One', delete: true }); is('chart deleted', await charts(), []);
    is('picture of cells', await png({ range: 'Work!A1:B2' }), isReal || 'cells');
    if (isReal) { const x = await Excel.run(async c => { const r = at(c, 'Work').getRange('H1'); r.numberFormat = '@'; r.values = [["''0101"]]; r.load('values'); await c.sync(); return r.values[0][0]; }); log.push(`FACT a cell with the format Text ${x === "'0101" ? 'keeps' : 'drops'} an apostrophe in front (${x})`); }
    is('no such chart', await XL.run('look', { chart: 'Nope', sheet: 'Work' }).catch(e => e.message), 'There is no chart named Nope');
  }

  // a query with only one of the two dates still belongs to the shared period
  const kept = Excel.settings.get(); await Excel.settings.set({}); await XL.saveJob({ key: 'one', name: 'One date', table: 'x', sql: 'select :from_date', map: {}, keys: [] });
  is('one date, whole period', XL.store().params.map(p => [p.name, p.value]), [['from_date', 'prev_month_start'], ['to_date', 'prev_month_end']]); await Excel.settings.set(kept);

  // fixed dates in a pasted query
  is('dates 1', Auto.periodize("select * from t where DATEID between '2026-11-01' and '2026-11-30' and y >= '2025-11-01'"), { sql: 'select * from t where DATEID between :from_date and :to_date and y >= \'2025-11-01\'', from: '2026-11-01', to: '2026-11-30', rest: ['2025-11-01'] });
  is('dates 2', Auto.periodize("where d >= date '2026-11-01' and d < DATE '2026-12-01'").sql, 'where d >= :from_date and d < date_add(:to_date, 1)');
  is('dates 3', Auto.periodize("where to_date(d) BETWEEN to_date('20261101') AND to_date('20261130')").sql, "where to_date(d) BETWEEN to_date(date_format(:from_date, 'yyyyMMdd')) AND to_date(date_format(:to_date, 'yyyyMMdd'))");
  }
};
