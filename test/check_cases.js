/* The tools that only look (pane/check.js): calculate, compare, trace and check. node test/fill_test.js runs these on the stand-in for Excel, with excel on the real one.
   With addin, on the made-up Excel behind the C# code, only the groups that it can do: it knows few functions. */
globalThis.checkCases = async ({ where, only }) => {
  const isReal = where === 'excel', changes = [], own = { approve: UI.approve, changed: UI.changed };
  let fails = 0, count = 0, group = '';
  const log = [], is = (what, a, b) => { count++; const x = JSON.stringify(a), y = JSON.stringify(b); if (x !== y) { fails++; log.push(`FAIL ${group}: ${what}\n  got  ${x}\n  want ${y}`); } };
  UI.approve = async () => true; UI.changed = c => { changes.push(c); };
  const X = f => Excel.run(f), go = (op, a) => XL.run(op, a), wrong = (op, a) => go(op, a).then(() => 'no error', e => e.message);
  const NAMES = ['Model', 'Old', "Bob's list", 'Differences'];
  const drop = () => X(async c => { for (const n of NAMES) { const s = c.workbook.worksheets.getItemOrNullObject(n); s.load('name'); await c.sync(); if (!s.isNullObject) { s.delete(); await c.sync(); } } });
  const make = sheets => X(async c => { for (const [name, rows, from = 'A1'] of sheets) { const w = c.workbook.worksheets.getItemOrNullObject(name); w.load('name'); await c.sync(); const s = w.isNullObject ? c.workbook.worksheets.add(name) : w, n = Math.max(...rows.map(r => r.length)); s.getRange(from).getCell(0, 0).getResizedRange(rows.length - 1, n - 1).formulas = rows.map(r => Array.from({ length: n }, (_, i) => r[i] ?? '')); await c.sync(); } });
  const T = async (name, places, f) => { if (only ? !new RegExp(only).test(name) : !places.includes(where)) return; group = name; const t = Date.now(), n = log.length; try { await drop(); changes.length = 0; await f(); } catch (e) { fails++; log.push(`CRASH ${name}: ${e.stack || e}`); } if (isReal) console.log(`${name}: ${log.length === n ? 'ok' : log.slice(n).join('\n')} (${Math.round((Date.now() - t) / 1000)} s)`); };
  const ALL = ['mock', 'addin', 'excel'], MOST = ['mock', 'excel'], REAL = ['excel'];

  await T('calculate', MOST, async () => {
    await make([['Model', [['Store', 'Sales'], ['S1', 30], ['S2', 10], ['S1', 20], ['Total', '=SUM(B2:B4)']]]]);
    const r = await go('calculate', { sheet: 'Model', formulas: ['=SUM(B2:B4)*2', 'B2+B3', '=A2:B3', '=Report!B1'] });
    is('values', r.results, [{ formula: '=SUM(B2:B4)*2', value: 120 }, { formula: 'B2+B3', value: 40 }, { formula: '=A2:B3', rows: 2, columns: 2, values: [['S1', 30], ['S2', 10]] }, { formula: '=Report!B1', value: '#DIV/0!' }]);
    is('nothing written', [changes.length, await X(async c => { const u = c.workbook.worksheets.getItem('Model').getUsedRange(); u.load('address'); await c.sync(); return u.address; })], [0, 'Model!A1:B5']);
    is('one that is refused does not stop the rest', (await go('calculate', { sheet: 'Model', formulas: ['=WEBSERVICE("https://example.com")', '=B2'] })).results.map(x => x.value ?? /^WEBSERVICE is not/.test(x.error)), [true, 30]);
    is('none', await wrong('calculate', { formulas: [] }), 'Give formulas: 1 to 50 of them.');
  });
  await T('what may not be calculated', ['addin', 'excel'], async () => {
    await make([["Bob's list", [['x', 1], ['y', 2]]]]);
    const no = async (...formulas) => (await go('calculate', { sheet: 'Data', formulas })).results.map(x => x.error ? x.error.split(':')[0] : x.value);
    const MACRO = f => `${f} is not a function that can be calculated here. Macros, LAMBDA, INDIRECT and functions that reach outside the workbook cannot. Use another function, or write the formula in a cell`, OTHER = 'This formula reads another workbook. To calculate there, give workbook';
    is('macros and the web', await no('=RunMe()', '=runme ()', '=1+Module1!RunMe()', '=IF(TRUE,RunMe(1),2)', '=WEBSERVICE("x")', '=CALL("a","b","c")', '=EXEC("calc")', '=INDIRECT("A1")', '=LAMBDA(x,x)(1)'), [MACRO('RunMe'), MACRO('runme'), 'There is no sheet named Module1', MACRO('RunMe'), MACRO('WEBSERVICE'), MACRO('CALL'), MACRO('EXEC'), MACRO('INDIRECT'), 'Excel cannot calculate this without writing it']);
    is('hidden in a text or a name', await no('="a"&RunMe()&"b"', `='Bob''s list'!B1+RunMe()+LEN("'")`, '=SUM(t[a"b])+RunMe()+LEN("x")', '=GROUPBY(A1:A3,C1:C3,RunMe)'), [MACRO('RunMe'), MACRO('RunMe'), MACRO('RunMe'), 'RunMe is not known in this workbook']);
    is('other workbooks', await no('=[Budget.xlsx]Plan!A1', "='[Budget.xlsx]Plan'!A1", "='C:\\Work\\[Budget.xlsx]Plan'!A1", '=Budget.xlsx!Tax'), [OTHER, OTHER, OTHER, 'There is no sheet named Budget.xlsx']);
    is('too long', /at most 255 characters/.test((await no('=' + Array(100).fill('C2').join('+')))[0]), true);
    is('fine', await no(`='Bob''s list'!B1+'Bob''s list'!B2`, '=1200/1000+1.5'), [3, 2.7]);
  });
  await T('functions of Excel', REAL, async () => {
    await make([['Model', [['Store', 'Sales', 'Date'], ['S1', 30, '=DATE(2026,11,1)'], ['S2', 10, '=DATE(2026,11,2)'], ['S1', 20, '=DATE(2026,12,1)']]]]);
    const r = (await go('calculate', { sheet: 'Model', formulas: ['=SUMIFS(B2:B4,A2:A4,"S1")', '=UNIQUE(A2:A4)', '=LET(a,SUM(B2:B4),b,COUNT(B2:B4),a/b)', '=SUMPRODUCT((MONTH(C2:C4)=11)*B2:B4)', '=ROUND(AVERAGE(B2:B4)*1.5,1)', '=FILTER(A2:B4,B2:B4>100)', '=SUM(B2:B4', '=VALUE("x")', '=TEXT(C2,"yyyy-mm")', '=NOSUCHNAME', '=F9', '={1,2;3,4}', '={1,2,3}', '=A2="S1"', '=XLOOKUP("S2",A2:A4,B2:B4)', '=GROUPBY(A2:A4,B2:B4,SUM)'] })).results;
    is('results', r.map(x => x.error ? x.error.split(':')[0] : x.values ?? x.value), [50, [['S1'], ['S2']], 20, 40, 30, '#CALC!', 'Excel does not accept this formula', '#VALUE!', '2026-11', '#NAME?', '', [[1, 2], [3, 4]], [[1, 2, 3]], true, 10, [['S1', 50], ['S2', 10], ['Total', 60]]]);
    await X(async c => { c.workbook.worksheets.getItem('Model').getRange('E1:E60000').formulas = '=ROW()'; }); const big = (await go('calculate', { sheet: 'Model', formulas: ['=E1:E60000', '=SUM(E:E)', '=E:E'] })).results;
    is('large', [big[0].rows, big[0].values.length, big[0].shown, big[1].value, big[2].rows], [60000, 666, 'only the first 666 of 60000 rows', 1800030000, 1048576]);
  });

  await T('formulas in blocks', ALL, async () => {
    await make([['Model', [[1, 2, '=A1+B1', '=B1+C1'], [3, 4, '=A2+B2', '=B2+C2'], [5, 6, 7, '=B3+C3'], [1, 1, '=A4+B4', '=B4+C4'], ["'=text", '', '=A1*2']]]]);
    const all = await X(async c => { const g = c.workbook.worksheets.getItem('Model').getRange('A1:H40').getFormulas(100), few = c.workbook.worksheets.getItem('Model').getRange('A1:H40').getFormulas(2); await c.sync(); return [g.value, few.value.length, few.value[2]]; });
    is('blocks', all[0].map(b => b.slice(0, 5)), [[0, 2, 2, 2, '=A1+B1'], [2, 3, 1, 1, '=B3+C3'], [3, 2, 1, 2, '=A4+B4'], [4, 2, 1, 1, '=A1*2']]); is('same formula, same number', [all[0][0][5] === all[0][2][5], all[0][0][5] === all[0][3][5]], [true, false]); is('not all', all.slice(1), [3, null]);
  });
  await T('reading a formula', ALL, async () => {
    const book = { sheets: ['Data', 'Jan', 'Feb', 'Mar', "Bob's list"].map(name => ({ name })), names: new Map([['tax', '=Data!$B$1'], ['jan!local', '=Jan!$C$1:$C$3'], ['vat', '=0.1']]), tables: new Map([['sales', { name: 'Sales', sheet: 'Data', r: 4, c: 1, rows: 6, cols: 3, headed: true, totals: true, heads: ['Store', 'Net sales', 'Cost'] }]]) };
    const R = (f, home = { sheet: 'Jan', r: 1, c: 5 }) => { const x = XL.kit.reads(f, book, home); return [...x.refs.map(r => r.sheets.join('+') + ' ' + [r.r1, r.c1, r.r2, r.c2].join(',')), ...x.files.map(f => 'file ' + f), ...(x.vague ? ['vague'] : [])]; };
    is('cells', R('=A1+$B$2:C3*LOG10(D4)'), ['Jan 0,0,0,0', 'Jan 1,1,2,2', 'Jan 3,3,3,3']); is('whole', R('=SUM(B:B,2:3)'), ['Jan 0,1,1048575,1', 'Jan 1,0,2,16383']);
    is('sheets', R(`=Data!A1+'Bob''s list'!B2+Nowhere!C3`), ['Data 0,0,0,0', "Bob's list 1,1,1,1"]); is('through sheets', R('=SUM(Jan:Mar!B2)'), ['Jan+Feb+Mar 1,1,1,1']);
    is('no cells in texts and numbers', R('=IF("A1"="B2",1.5E3,2026)&"C3"'), []); is('names', R('=A1*Tax+Vat+Local+A1_x+Nothing'), ['Jan 0,0,0,0', 'Data 0,1,0,1', 'Jan 0,2,2,2']);
    is('tables', R("=SUM(Sales[Net sales])+Sales[[#Totals],[Cost]]+SUM(Sales[[Store]:[Net sales]])+ROWS(Sales)+SUM(Sales[#All])"), ['Data 5,2,8,2', 'Data 9,3,9,3', 'Data 5,1,8,2', 'Data 5,1,8,3', 'Data 4,1,9,3']);
    is('in the table', R('=[@[Net sales]]-[@Cost]+SUM([Cost])', { sheet: 'Data', r: 6, c: 2 }), ['Data 6,2,6,2', 'Data 6,3,6,3', 'Data 5,3,8,3']);
    is('other files', R(`=[Budget.xlsx]Plan!A1+'C:\\Work\\[Old plan.xlsx]Sheet 1'!B2+Budget.xlsx!Tax`), ['file Budget.xlsx', 'file Old plan.xlsx', 'file Budget.xlsx']); is('only known later', R('=OFFSET(A1,1,1)+INDIRECT("B2")'), ['Jan 0,0,0,0', 'vague']); is('lost', R('=#REF!+Data!#REF!'), []);
  });

  await T('trace', MOST, async () => {
    await make([['Old', [['Price', 5], ['Rate', 0.1]]], ['Model', [['Store', 'Pieces', 'Sales', 'Tax'], ['S1', 1, '=B2*Old!$B$1', '=C2*Old!$B$2'], ['S2', 2, '=B3*Old!$B$1', '=C3*Old!$B$2'], ['S3', 3, '=B4*Old!$B$1', '=C4*Old!$B$2'], ['Total', '=SUM(B2:B4)', '=SUM(C2:C4)', '=SUM(D2:D4)'], ['Net', '', '=C5-D5']]]]);
    const up = await go('trace', { sheet: 'Model', cell: 'C6', direction: 'uses', depth: 5 });
    is('uses', up.steps.map(s => [s.cells, s.level, s.value ?? s.sum, s.reads || s.formulas?.map(f => f.cells) || 'typed']), [
      ['Model!C6', 0, 27, ['Model!C5', 'Model!D5']], ['Model!C5', 1, 30, ['Model!C2:C4']], ['Model!D5', 1, 3, ['Model!D2:D4']], ['Model!C2:C4', 2, 30, ['Model!B2:B4', 'Old!B1']], ['Model!D2:D4', 2, 3, ['Model!C2:C4', 'Old!B2']], ['Model!B2:B4', 3, 6, 'typed'], ['Old!B1', 3, 5, 'typed'], ['Old!B2', 3, 0.1, 'typed']]);
    is('not all of it', [(await go('trace', { sheet: 'Model', cell: 'C6', direction: 'uses', depth: 1 })).steps.length, /larger depth \(now 1\)/.test((await go('trace', { sheet: 'Model', cell: 'C6', direction: 'uses', depth: 1 })).not_complete)], [3, true]);
    const down = await go('trace', { cell: 'Model!B3', direction: 'used_by', depth: 5 });
    is('used by', down.steps.map(s => [s.cells, s.level, s.value]), [['Model!B3', 0, 2], ['Model!C3', 1, 10], ['Model!B5', 1, 6], ['Model!D3', 2, 1], ['Model!C5', 2, 30], ['Model!D5', 3, 3], ['Model!C6', 3, 27]]);
    is('the formula is of another cell', down.steps[1].formula_is_of, 'C2'); is('from another sheet', (await go('trace', { cell: 'Old!B1', direction: 'used_by', depth: 1 })).steps.map(s => s.cells), ['Old!B1', 'Model!C2:C4']);
    is('a range', (await go('trace', { cell: 'Model!B2:C3', direction: 'uses', depth: 1 })).steps[0].formulas.map(f => [f.cells, f.reads]), [['C2:C3', ['Model!B2:B3', 'Old!B1']]]);
    is('nobody', (await go('trace', { cell: 'Model!C6', direction: 'used_by' })).steps[0].used_by, 'No formula in this workbook.'); is('no direction', await wrong('trace', { cell: 'Model!C6' }), 'direction must be uses or used_by.');
  });
  await T('trace tables and names', REAL, async () => {
    await make([['Model', [['Store', 'Net', 'Tax'], ['S1', 10, ''], ['S2', 20, ''], ['', '', ''], ['Sum', '', '']]]]);
    await X(async c => { const s = c.workbook.worksheets.getItem('Model'), t = c.workbook.tables.add(s.getRange('A1:C3'), true); t.name = 'tblNet'; c.workbook.setName('Rate', '=Model!$F$1'); s.getRange('F1').values = [[0.1]]; await c.sync(); s.getRange('C2').formulas = [['=[@Net]*Rate']]; s.getRange('C3').formulas = [['=[@Net]*Rate']]; s.getRange('B5').formulas = [['=SUM(tblNet[Tax])']]; s.getRange('H1').formulas = [['=SEQUENCE(3)*B5']]; s.getRange('I1').formulas = [['=SUM(H1#)']]; await c.sync(); });
    is('uses', (await go('trace', { cell: 'Model!B5', direction: 'uses', depth: 5 })).steps.map(s => [s.cells, s.value ?? s.sum, s.reads || 'typed']), [['Model!B5', 3, ['Model!C2:C3']], ['Model!C2:C3', 3, ['Model!B2:B3', 'Model!F1 (Rate)']], ['Model!B2:B3', 30, 'typed'], ['Model!F1', 0.1, 'typed']]);
    is('used by', (await go('trace', { cell: 'Model!F1', direction: 'used_by', depth: 5 })).steps.map(s => s.cells), ['Model!F1', 'Model!C2:C3', 'Model!B5', 'Model!H1', 'Model!I1']);
    is('spilled', /formula that fills more cells/.test((await go('trace', { cell: 'Model!H2', direction: 'uses' })).steps[0].part_of), true); await X(async c => { c.workbook.deleteName('Rate'); await c.sync(); });
  });

  await T('check', MOST, async () => {
    await make([['Model', [
      ['Store', 2025, 2026, 'Change', 'Code'],
      ['S1', 10, 20, '=C2-B2', "'007"],
      ['S2', 30, 50, '=C3-B3', "'120"],
      ['S3', 50, 70, 999, 12],
      ['S4', 70, 90, '=C5-B5', 13],
      ['S5', 90, 110, '=C6+B6', 14],
      ['S6', 110, 130, '=C7-B7', 15],
      ['Total', '=SUM(B2:B6)', '=SUM(C2:C7)', '=C8-B8', ''],
      ['Extra', '=B8+1500', '=C8*1.1-1900/2', '', ''],
      ['Gone', '=#REF!+1', "='C:\\Work\\[Budget.xlsx]Plan'!A1", '', '']].map(r => isReal ? r.map(x => /Budget/.test(x) ? '' : x) : r)]]);
    const r = await go('check', { sheets: ['Model'] }), f = k => r.findings[k]?.examples;
    is('typed over', f('number_typed_over_a_formula')?.map(x => [x.cell, x.value]), [['Model!D4', 999]]); is('differs', f('formula_differs_from_its_neighbours')?.map(x => x.cell), ['Model!D6']);
    is('total', f('total_that_leaves_out_cells'), [{ cell: 'Model!B8', formula: '=SUM(B2:B6)', left_out: 'B7 (110)' }]); is('text', f('numbers_stored_as_text')?.map(x => x.value), ['120']);
    is('typed inside', f('numbers_typed_inside_a_formula')?.map(x => x.cell), ['Model!B9']); is('errors', f('errors')?.map(x => x.cell).includes('Model!B10'), true); if (!isReal) is('files', f('links_to_other_files')?.map(x => [x.cell, x.file]), [['Model!C10', 'Budget.xlsx']]);
    is('counted', [r.checked.formulas, r.checked.sheets], [isReal ? 11 : 12, ['Model']]); is('nothing for', r.nothing_found_for, ['formula_that_refers_to_itself', ...(isReal ? ['links_to_other_files'] : []), 'names_that_lost_their_cells']);
    await drop(); await make([['Model', [['Month', 'A', 'B', 'Sum'], ['Jan', 1, 2, '=B2+C2'], ['Feb', 3, 4, '=B3+C3'], ['Q1', '=SUM(B2:B3)', '=SUM(C2:C3)', '=B4+C4'], ['Apr', 5, 6, '=B5+C5'], ['All', '=SUM(B2:B3,B5)', '=SUM(C2:C3,C5)', '=B6+C6']]]]);
    is('a good sheet', (await go('check', { sheets: ['Model'] })).findings, {}); is('no such sheet', await wrong('check', { sheets: ['Nope'] }), 'There is no sheet named nope.'); is('all sheets', (await go('check', {})).checked.sheets.includes('Model'), true);
  });
  await T('check before sending', REAL, async () => {
    await make([['Old', [['a', 1]]], ['Model', [['a', 'b', 'c'], [1, 2, '=A2+C3'], [3, 4, '=A3+C2']]]]);
    await X(async c => { const s = c.workbook.worksheets.getItem('Model'); s.getRange('B:B').look({ columnHidden: true }); s.getRange('A2').setNote('Ask Lan'); c.workbook.worksheets.getItem('Old').visibility = 'Hidden'; await c.sync(); });
    const r = await go('check', { sheets: ['Model', 'Old'] }); is('before sending', r.before_sending, { hidden_sheets: ['Old'], hidden_columns: ['Model B:B'], notes_and_comments: ['Model: 1'] }); is('circular', r.findings.formula_that_refers_to_itself?.count, 1);
  });

  const LEFT = [['Code', 'Store', 'Sales', 'Cost'], ["'0101", 'North', 100, 10], ["'0102", 'South', 200, 20], ["'0103", 'East', 300, 30], ["'0105", 'West', 500, '']], RIGHT = [['store code', 'Store', 'Net', 'Cost'], ["'0103", 'East', 300, 30], ["'0101", 'NORTH', 120.5, 10], ["'0104", 'New', 400, 40], ["'0105", 'West', 500, 0]];
  await T('compare', ALL, async () => {
    await make([['Model', LEFT], ['Old', RIGHT, 'C3']]);
    const a = { left: { range: 'Model!A1:D5' }, right: { range: 'Old!C3:F7' }, keys: ['Code'], match: { Code: 'Store code', Sales: 'Net' } }, r = await go('compare', a);
    is('counts', [r.rows_equal, r.rows_different, r.rows_only_left, r.rows_only_right, r.same_except_for_capitals_or_spaces, r.columns_compared], [2, 1, 1, 1, 1, ['Store', 'Sales', 'Cost']]);
    is('totals', r.totals, [{ column: 'Sales', left: 1100, right: 1320.5, difference: 220.5, rows_different: 1 }, { column: 'Cost', left: 60, right: 80, difference: 20, rows_different: 0 }]);
    is('largest', r.largest_differences, [{ Code: '0101', column: 'Sales', left: 100, right: 120.5, difference: 20.5, left_row: 2, right_row: 5 }]); is('only', [r.only_left, r.only_right], [[{ Code: '0102', row: 3, Store: 'South', Sales: 200, Cost: 20 }], [{ Code: '0104', row: 6, Store: 'New', Sales: 400, Cost: 40 }]]);
    is('tolerance', (await go('compare', { ...a, tolerance: 25 })).rows_different, 0); is('columns', (await go('compare', { ...a, columns: ['Cost'] })).rows_equal, 3);
    is('no key', /no column Nope/.test(await wrong('compare', { ...a, keys: ['Nope'] })), true); is('no right', await wrong('compare', { left: a.left, keys: ['Code'] }), 'Give right: a table, or the range with its header row.');
    const place = await go('compare', { left: { range: 'Model!A1:D2' }, right: { range: 'Old!C3:F4' } }); is('cell by cell', [place.cells_different, place.cells[0]], [6, { left_cell: 'A1', left: 'Code', right_cell: 'C3', right: 'store code' }]);
    is('values of another workbook', (await go('compare', { ...a, right: { workbook: 'Budget.xlsx', ...await go('rows', { range: 'Old!C3:F7' }) } })).right, { name: 'Budget.xlsx', ref: 'Old!C3:F7', rows: 4 });
  });
  await T('compare, keys that come twice', ALL, async () => {
    await make([['Model', [['Code', 'Sales'], ['a', 1], ['A ', 2], ['b', 3], ['', 9], [7, 1]]], ['Old', [['Code', 'Sales'], ['a', 3], ['b', 3], ["'7", 1]]]]);
    const a = { left: { range: 'Model!A1:B6' }, right: { range: 'Old!A1:B4' }, keys: ['Code'] }, r = await go('compare', a);
    is('in order', [r.rows_equal, r.rows_different, r.rows_only_left, r.keys_that_come_more_than_once.left, r.rows_without_a_key.left], [2, 1, 1, 1, 1]); const sum = await go('compare', { ...a, add_up: true }); is('added up', [sum.rows_equal, sum.rows_different, sum.rows_only_left, sum.totals[0].difference], [3, 0, 0, 0]);
  });
  await T('compare to a sheet', MOST, async () => {
    await make([['Model', LEFT], ['Old', RIGHT]]);
    const a = { left: { range: 'Model!A1:D5' }, right: { range: 'Old!A1:D5' }, keys: ['Code'], match: { Code: 'Store code', Sales: 'Net' }, to_sheet: 'Differences' }, r = await go('compare', a);
    is('sheet', r.sheet, { name: 'Differences', rows: 5 }); const rows = await X(async c => { const u = c.workbook.worksheets.getItem('Differences').getUsedRange(); u.load('values'); await c.sync(); return u.values; });
    is('rows', rows, [['Status', 'Code', 'Column', 'Model', 'Old', 'Difference', 'Row in Model', 'Row in Old'], ['Different', '0101', 'Sales', 100, 120.5, 20.5, 2, 3], ['Only in Model', '0102', 'Sales', 200, '', -200, 3, ''], ['Only in Model', '0102', 'Cost', 20, '', -20, 3, ''], ['Only in Old', '0104', 'Sales', '', 400, 400, '', 4], ['Only in Old', '0104', 'Cost', '', 40, 40, '', 4]]);
    is('adds up to the totals', rows.slice(1).filter(x => x[2] === 'Sales').reduce((t, x) => t + x[5], 0), r.totals[0].difference); is('twice', await wrong('compare', a), 'There is a sheet named Differences already. Give another name.');
    await changes.pop().undo(); is('undo', await X(async c => { const s = c.workbook.worksheets.getItemOrNullObject('Differences'); s.load('name'); await c.sync(); return s.isNullObject; }), true); is('equal', (await go('compare', { ...a, right: a.left, match: {} })).sheet, 'Not made: there is nothing different.');
  });
  await T('compare many rows', REAL, async () => {
    await make([['Model', [['Code', 'Sales', 'Name']]], ['Old', [['Code', 'Sales', 'Name']]]]);
    await X(async c => { for (const n of ['Model', 'Old']) { const r = c.workbook.worksheets.getItem(n).getRange('A2:C100001'); r.formulas = [...Array(100000)].map((_, i) => [n === 'Old' ? 100000 - i : i + 1, n === 'Old' && i === 99995 ? 1 : 7, 'x' + i % 10].map((v, j) => j === 2 ? 'same' : v)); await c.sync(); } });
    const t = Date.now(), r = await go('compare', { left: { range: 'Model!A1:C100001' }, right: { range: 'Old!A1:C100001' }, keys: ['Code'] }); is('found', [r.rows_equal, r.largest_differences.map(x => [x.Code, x.difference])], [99999, [[5, -6]]]); is('within 20 s', Date.now() - t < 20000, true);
  });

  await drop(); Object.assign(UI, own);
  return `${fails ? `${fails} of ${count} FAILED` : `PASS ${count} checks`}${log.map(x => '\n' + x).join('')}`;
};
