/* Hard cases for Auto tables: filters, typed notes, totals row, merged cells, neighbours, protection… Made for the real Excel (test/self_test.py,
   test/cases.sh); node test/fill_test.js addin runs them on the made-up one. Works on its own sheet, which it removes at the end. Result in window.caseResult */
window.caseResult = null;
(async () => {
  const NAME = 'zz add-in test', X = f => Excel.run(f), log = [], asked = [], done = [], real = { approve: UI.approve, changed: UI.changed };
  let fails = 0, count = 0, answer = true, n = 900000;
  UI.approve = async q => { asked.push(q.title); return answer; }; UI.changed = c => { done.push(c); };
  const is = (what, got, want) => { count++; const a = JSON.stringify(got), b = JSON.stringify(want); if (a !== b) { fails++; log.push(`FAIL ${what}\n   got  ${a}\n   want ${b}`); } };
  const wipe = () => X(async c => { const w = c.workbook.worksheets.getItemOrNullObject(NAME); await c.sync(); if (!w.isNullObject) { w.delete(); await c.sync(); } });
  const sheet = f => X(async c => { const r = await f(c.workbook.worksheets.getItem(NAME), c); await c.sync(); return r; });
  const dump = (addr, what = 'values') => sheet(async (w, c) => { const r = w.getRange(addr); r.load(what); await c.sync(); return r[what]; });
  const put = (addr, rows) => sheet(w => { w.getRange(addr).formulas = rows; });
  const load = async (job, cols, kinds, rows) => { n++; await XL.run('load_start', { load: n, job, used: job.used || [], columns: cols, kinds }); await XL.run('load_rows', { load: n, rows: JSON.parse(JSON.stringify(rows)) }); return XL.run('load_end', { load: n }).catch(e => 'ERROR ' + (e.message || e)); };
  const undo = async () => { const c = done.pop(); return c.undo(); };
  const cols = ['Month', 'Store', 'Sales'], kinds = ['date', 'text', 'number'], OCT = 46326, NOV = 46356;
  const base = [[OCT, 'S1', 10], [OCT, 'S2', 20], [NOV, 'S1', 11], [NOV, 'S2', 21]];
  /* the sheet every case starts with: title, table A3:F7 (Note is typed, Fee is a formula), something beside and something below */
  const setup = async neighbour => {
    await wipe();
    await X(async c => {
      const w = c.workbook.worksheets.add(NAME); w.getRange('A1').values = [['Title']];
      w.getRange('A3:F7').formulas = [['Month', 'Store', 'Sales', 'Note', 'Fee', 'Kind'], ...base.map((r, i) => [...r, i === 1 ? 'check this' : i === 3 ? '=1+1 is text' : '', `=C${4 + i}*2`, ''])].map((r, i) => i === 4 ? r.map(v => v === '=1+1 is text' ? "'=1+1 is text" : v) : r);
      if (neighbour) w.getRange('G4').values = [[neighbour]];  // before the table: Excel adds what is typed beside a table to it
      const t = w.tables.add('A3:F7', true); t.name = 'zzT'; w.getRange('A4:A7').numberFormat = 'mmm-yy'; w.getRange('C4:C7').numberFormat = '#,##0.0';
      w.getRange('H4:H5').formulas = [['beside'], ['=SUM(zzT[Sales])']]; w.getRange('A10:B10').formulas = [['Below', '=SUM(zzT[Fee])']];
      await c.sync();
    });
    for (const j of XL.store().jobs.filter(j => j.name === 'zz')) await XL.forget(j.key);
    await XL.saveJob({ key: 'zz1', name: 'zz', table: 'zzT', sql: 'select 1', map: { Month: 'Month', Store: 'Store', Sales: 'Sales' }, mode: 'replace', keys: [], at: 1 });
    done.length = asked.length = 0;
  };
  const job = o => ({ ...XL.store().jobs.find(j => j.name === 'zz'), ...o });
  const more = [[OCT, 'S2', 200], [OCT, 'S3', 300], [NOV, 'S1', 110], [NOV, 'S2', 210], [NOV, 'S3', 310], [NOV, 'S4', 410], [NOV, 'S5', 510], [NOV, 'S6', 610]];
  const all = 'A1:H16';

  // 1. more rows, typed notes, formulas, what is beside and below
  await setup(); const first = await dump(all, 'formulas'), firstF = await dump(all, 'numberFormat');
  let r = await load(job(), cols, kinds, more); is('more rows', [r.rows, r.total, r.written], [8, 8, true]);
  is('rows and notes', (await dump('A4:F11', 'formulas')), more.map((x, i) => [...x, i === 0 ? 'check this' : i === 3 ? '=1+1 is text' : '', `=C${4 + i}*2`, '']));
  is('formats copied down', (await dump('A11:C11', 'numberFormat'))[0], ['mmm-yy', 'General', '#,##0.0']);
  is('beside stays', await dump('H4:H5', 'formulas'), [['beside'], ['=SUM(zzT[Sales])']]); is('beside counts', (await dump('H5'))[0][0], 2660);
  const at = (await dump('A8:A20')).findIndex(x => x[0] === 'Below') + 8; is('below is still below', at >= 13, true); is('below counts', (await dump(`B${at}`))[0][0], 5320);
  is('undo', await undo(), undefined); is('undo: cells', (await dump('A1:H8', 'formulas')), first.slice(0, 8)); is('undo: formats', await dump('A1:H7', 'numberFormat'), firstF.slice(0, 7));

  // 2. fewer rows, one row, no rows
  await setup(); r = await load(job(), cols, kinds, more.slice(0, 1)); is('one row', [r.total, (await dump('A4:F4', 'formulas'))[0]], [1, [OCT, 'S2', 200, 'check this', '=C4*2', '']]); is('old rows are gone', await dump('A5:F7'), Array(3).fill(Array(6).fill('')));
  is('says what was removed', done.at(-1).text.includes('What you typed in Note was removed for 1 row'), true);
  r = await load(job(), cols, kinds, []); is('no rows', [r.written, (await dump('B4'))[0][0]], [false, 'S2']); await undo(); is('undo fewer', await dump('A1:H8', 'formulas'), first.slice(0, 8));

  // 3. totals row
  await setup(); await sheet(w => { const t = w.tables.getItem('zzT'); t.showTotals = true; t.getTotalRange('Sales').formulas = [['=SUBTOTAL(109,[Sales])']]; });
  r = await load(job(), cols, kinds, more); is('totals row', [(await dump('A12:C12'))[0], r.total], [['Total', '', 2660], 8]); await undo(); is('totals row, undo', (await dump('A8:C8'))[0], ['Total', '', 62]);

  // 4. a filter on the table: all rows are loaded, the filter comes back
  const filter = () => sheet(async (w, c) => { const t = w.tables.getItem('zzT'); t.load('isDataFiltered,criteria'); await c.sync(); return [t.isDataFiltered, t.criteria]; });
  await setup(); await sheet(w => { w.tables.getItem('zzT').filter('Store', { values: ['S1'] }); }); const chosen = await filter(); is('filtered', [chosen[0], chosen[1].map(x => !!x)], [true, [false, true, false, false, false, false]]);
  r = await load(job(), cols, kinds, more); is('filtered: all rows', (await dump('B4:B11')).flat(), more.map(x => x[1])); is('filter is back', await filter(), chosen);

  // 5. the same period is replaced; other periods and their notes are not touched
  await setup(); r = await load(job({ mode: 'key', keys: ['Month'] }), cols, kinds, more.filter(x => x[0] === NOV)); is('same period', [r.removed, r.total], [2, 8]); is('other period stays', (await dump('A4:D5', 'values')), [[OCT, 'S1', 10, ''], [OCT, 'S2', 20, 'check this']]);
  is('note follows its row', (await dump('B6:D11')).filter(x => x[2]).map(x => x[0] + x[2]), ['S2=1+1 is text']); await undo(); is('same period, undo', await dump('A1:H8', 'formulas'), first.slice(0, 8));

  // 6. add rows, and the question when the same period is added twice
  await setup(); await load(job({ mode: 'append', at: 0 }), cols, kinds, more.slice(0, 2)); is('added', [(await dump('A8:C9')), asked.length], [more.slice(0, 2), 0]);
  answer = false; r = await load(job({ mode: 'append', at: Date.now(), used: [] }), cols, kinds, more.slice(0, 2)); is('added twice asks', [r.written, asked.length], [false, 1]); answer = true; await undo(); is('added, undo', await dump('A1:H8', 'formulas'), first.slice(0, 8));

  // 7. new columns: nothing beside, something beside, with a totals row
  const size = () => sheet(async (w, c) => { const g = w.tables.getItem('zzT').getRange(); g.load('address'); await c.sync(); return g.address.split('!')[1]; });
  await setup(); await XL.addColumns('zzT', ['Region']); is('new column', [await size(), (await dump('G3'))[0][0], (await dump('H4:I4'))[0]], ['A3:G7', 'Region', ['beside', '']]);
  r = await load(job({ map: { Month: 'Month', Store: 'Store', Sales: 'Sales', Region: 'Region' } }), [...cols, 'Region'], [...kinds, 'text'], more.map(x => [...x, 'North'])); is('new column is filled', (await dump('G4:G11')).flat(), Array(8).fill('North')); await undo(); await undo(); is('new column, undo', [await size(), await dump('A1:H8', 'formulas')], ['A3:F7', first.slice(0, 8)]);
  await setup('next to it'); await XL.addColumns('zzT', ['Region', 'Area']); is('new columns push the neighbour', [await size(), (await dump('I4:J4'))[0]], ['A3:H7', ['next to it', 'beside']]); await undo(); is('push, undo', [await size(), (await dump('G4:H4'))[0]], ['A3:F7', ['next to it', 'beside']]);
  await setup(); await sheet(w => { w.tables.getItem('zzT').showTotals = true; }); await XL.addColumns('zzT', ['Region']); is('new column with totals row', [await size(), (await dump('A8'))[0][0]], ['A3:G8', 'Total']); await undo(); is('totals row column, undo', await size(), 'A3:F8');
  const merged = () => sheet(async (w, c) => { const m = w.getRange('A1:L30').getMergedAreasOrNullObject(); await c.sync(); return m.isNullObject ? [] : m.items.map(Object.values); });
  await setup(); await sheet(w => { w.getRange('G6:G7').merge(); }); await XL.addColumns('zzT', ['Region']).catch(e => log.push('empty merged cells beside: ' + e.message)); is('new column pushes empty merged cells', [await size(), (await dump('G3:I4')), await merged()], ['A3:G7', [['Region', '', ''], ['', '', 'beside']], [[5, 7, 2, 1]]]);
  if (done.length) await undo(); is('merged cells pushed, undo', [await size(), await dump('A1:H8', 'formulas'), await merged()], ['A3:F7', first.slice(0, 8), [[5, 6, 2, 1]]]);
  await setup(); await sheet(w => { w.getRange('J7:J9').merge(); }); await XL.addColumns('zzT', ['Region']); is('merged cells far away stay', [await size(), (await dump('H4'))[0][0], await merged()], ['A3:G7', 'beside', [[6, 9, 3, 1]]]);
  for (const [what, address, area] of [['below', 'G7:G9', [6, 6, 3, 1]], ['above', 'G2:G4', [1, 6, 3, 1]]]) {
    await setup(); await sheet(w => { w.getRange(address).merge(); }); const said = await XL.addColumns('zzT', ['Region']).then(() => 'added', e => e.message);
    is(`merged cells that go on ${what} the table`, [said, await size(), await dump('A1:H8', 'formulas'), await merged()], ['There is no room beside table zzT: merged cells there go on above or below the table. Unmerge or move them, then try again.', 'A3:F7', first.slice(0, 8), [area]]);
  }

  // 8. things in the way below the table: nothing may be damaged, and the message must help
  await setup(); await sheet(w => { w.getRange('A9:H9').merge(); w.getRange('A9').values = [['merged title']]; }); r = await load(job(), cols, kinds, more);
  is('merged cells below', [r.total, (await dump('A13'))[0][0], await sheet(async (w, c) => { const m = w.getRange('A1:H30').getMergedAreasOrNullObject(); await c.sync(); return m.isNullObject ? 'not merged' : m.items.map(x => [x.rowIndex, x.columnCount]); })], [8, 'merged title', [[12, 8]]]); await undo(); is('merged, undo', await dump('A1:H7', 'formulas'), first.slice(0, 7));
  await setup(); await X(async c => { const w = c.workbook.worksheets.getItem(NAME); w.getRange('A10:B10').clear(); w.getRange('C9:J11').values = [Array.from('abcdefgh'), Array(8).fill(1), Array(8).fill(2)]; w.tables.add('C9:J11', true).name = 'zzWide'; await c.sync(); }); const wide = await dump('A1:J12', 'formulas'); r = await load(job(), cols, kinds, more);
  is('wide table below', /^ERROR .*(table|room|below)/i.test(r) ? 'explained' : r, 'explained'); is('wide table: unchanged', await dump('A1:J12', 'formulas'), wide); log.push('wide table message: ' + r);
  await setup(); await put('C9', [['=SEQUENCE(1,5)']]); const spill = await dump('A1:H12', 'formulas'); r = await load(job(), cols, kinds, more); log.push('spill below: ' + JSON.stringify(r)); if (typeof r === 'string') is('spill: unchanged', await dump('A1:H12', 'formulas'), spill); else is('spill still works', (await dump('A9:H20')).flat().filter(v => v === '#SPILL!').length, 0);

  // 9. protected sheet, renamed column, deleted column, renamed table, deleted table
  await setup(); await sheet(w => { w.protect(); }); r = await load(job(), cols, kinds, more); is('protected', r, 'ERROR The sheet is protected. Unprotect it and try again.'); await sheet(w => { w.unprotect(); });
  is('protected: unchanged', await dump('A1:H8', 'formulas'), first.slice(0, 8));
  await load(job(), cols, kinds, base); await sheet(w => { w.tables.getItem('zzT').name = 'zzRenamed'; }); r = await load(job(), cols, kinds, more); is('renamed table is found', [r.table, r.total], ['zzRenamed', 8]);
  await sheet(w => { w.getRange('C3').values = [['Net sales']]; }); r = await load(job(), cols, kinds, more); is('renamed column', r, 'ERROR Table zzRenamed no longer has the column “Sales”. The table was not changed. Press Edit to match the columns again.');
  await sheet(w => { w.tables.getItem('zzRenamed').delete(); }); r = await load(job(), cols, kinds, more); is('deleted table', r, 'ERROR This table is no longer in the workbook');

  // 10. difficult text, long text, empty values, dates before 1900-03-01, large and small numbers
  await setup(); const odd = [[1, '=1+1', 0.1 + 0.2], [59, '+84 123', -0], [61, '@name', 1e15], [2958465, "'quoted", 123456789012345680], ['', '-', ''], [OCT, 'a\nb', 1e-9], [OCT, '3-4', 5], [OCT, 'TRUE', 6], [OCT, '1e5', 7], [OCT, '#N/A', 8], [OCT, '007', 9], [OCT, 'x'.repeat(32000), 10], [OCT, ' lead', 11], [OCT, '12%', 12], [OCT, '₫1,200', 13]];
  r = await load(job(), cols, kinds, odd); is('difficult text', [r.written, (await dump(`B4:B${3 + odd.length}`)).flat().map(v => typeof v === 'string' && v.length > 100 ? v.length : v)], [true, odd.map(x => x[1].length > 100 ? 32000 : x[1])]);
  const digits = v => v === '' ? '' : +(+v).toPrecision(15);  // Excel keeps 15 digits
  is('difficult numbers', (await dump(`C4:C${3 + odd.length}`)).flat().map(digits), odd.map(x => digits(x[2] === -0 ? 0 : x[2]))); is('difficult dates', (await dump(`A4:A${3 + odd.length}`)).flat(), odd.map(x => x[0])); await undo(); is('difficult, undo', await dump('A1:H8', 'formulas'), first.slice(0, 8));

  // 11. a new table on an existing sheet, over other data, and its undo
  await setup(); await sheet(w => { w.getRange('J3:L3').values = [['old', 5, 'x']]; w.getRange('K3').numberFormat = '0.00'; }); const J = await dump('J1:M12', 'formulas'), JF = await dump('J1:M12', 'numberFormat');
  r = await load({ name: 'zz new', sql: 'select 1', sheet: NAME, cell: 'J3' }, cols, kinds, more); is('new table', [r.written, asked.at(-1), (await dump('J3:L4'))], [true, 'Overwrite the data in this area?', [cols, more[0]]]); is('new table, date format', (await dump('J4', 'numberFormat'))[0][0] !== 'General', true);
  await undo(); is('new table, undo', [await dump('J1:M12', 'formulas'), await dump('J1:M12', 'numberFormat'), XL.store().jobs.some(j => j.name === 'zz new')], [J, JF, false]);
  r = await load({ name: 'zz new', sql: 'select 1', sheet: NAME, cell: 'E5' }, cols, kinds, more); is('new table, no room', r, `ERROR There is no room at '${NAME}'!E5:G13: it would run into table zzT. Choose another cell or sheet`);

  await setup(); await put('J3:L3', [['old', 5, 'x']]); { const F = Excel.Range.prototype, d = Object.getOwnPropertyDescriptor(F, 'formulasR1C1'); Object.defineProperty(F, 'formulasR1C1', { ...d, set() { throw Object.assign(new Error('Excel is busy'), { code: 'GeneralException' }); } });
    r = await load({ name: 'zz new', sql: 'select 1', sheet: NAME, cell: 'J3' }, cols, kinds, more); Object.defineProperty(F, 'formulasR1C1', d); is('new table fails halfway', [typeof r, await dump('J3:L4', 'formulas'), XL.store().jobs.some(j => j.name === 'zz new')], ['string', [['old', 5, 'x'], ['', '', '']], false]); }

  // 12. a failure halfway: the table goes back
  await setup(); const P = Excel.Range.prototype, fmt = Object.getOwnPropertyDescriptor(P, 'formulasR1C1'); let left = 2;
  if (fmt?.set) { Object.defineProperty(P, 'formulasR1C1', { ...fmt, set(v) { if (--left === 0) throw Object.assign(new Error('Excel is busy'), { code: 'GeneralException' }); fmt.set.call(this, v); } }); r = await load(job(), cols, kinds, more); Object.defineProperty(P, 'formulasR1C1', fmt); is('failure halfway', [typeof r === 'string' && r.includes('The table was put back as it was.'), await dump('A1:H8', 'formulas')], [true, first.slice(0, 8)]); } else log.push('failure halfway: not tested');

  for (const j of XL.store().jobs.filter(j => /^zz/.test(j.name))) await XL.forget(j.key);
  await wipe(); Object.assign(UI, real);
  const mode = await X(async c => { c.workbook.load('calculationMode'); await c.sync(); return c.workbook.calculationMode; }); is('calculation mode', mode, 'Automatic');
  return `${fails ? fails + ' of ' + count + ' FAILED' : `PASS ${count} checks`}\n${log.join('\n')}`;
})().then(r => { window.caseResult = r; }, e => { window.caseResult = 'CRASH ' + (e.stack || e) + ' ' + JSON.stringify(e.debugInfo || ''); }); 'started'
