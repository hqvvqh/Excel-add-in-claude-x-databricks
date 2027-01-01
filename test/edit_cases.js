/* What Claude can change besides cells, charts and auto tables (pane/edit.js). node test/fill_test.js runs these on the stand-in for Excel,
   node test/fill_test.js excel on the real one: only that shows what Excel does. The stand-ins skip the groups that they do not know. */
globalThis.editCases = async ({ where, only, tell, budget }) => {
  const isReal = where === 'excel', changes = [], asked = [], own = { approve: UI.approve, changed: UI.changed };
  let answer = true, fails = 0, count = 0, group = '';
  const log = [], is = (what, a, b) => { count++; const x = JSON.stringify(a), y = JSON.stringify(b); if (x !== y) { fails++; log.push(`FAIL ${group}: ${what}\n  got  ${x}\n  want ${y}`); } };
  UI.approve = async q => { asked.push(q); return answer; }; UI.changed = c => { changes.push(c); };
  const X = f => Excel.run(f), at = c => c.workbook.worksheets.getItem('Edits'), go = (op, a) => XL.run(op, { sheet: 'Edits', ...a });
  const wrong = (op, a) => go(op, a).then(() => 'no error', e => e.message);
  const cells = (addr = 'A1:G8', what = 'formulas') => X(async c => { const r = at(c).getRange(addr); r.load(what); await c.sync(); return r[what]; });
  const looks = (addr, ...names) => X(async c => { const l = at(c).getRange(addr).getLooks(names); await c.sync(); return names.map(n => l.value[n].map(b => b[4])); });
  const sheets = () => X(async c => { const l = c.workbook.worksheets; l.load('items/name'); await c.sync(); return l.items.map(s => s.name); });
  const undo = () => changes.pop().undo(), last = () => changes.at(-1);
  const DATA = [['Month', 'Store', 'Sales', 'Cost'], ['2026-10', 'S1', 30, 3], ['2026-10', 'S2', 10, 1], ['2026-11', 'S1', 20, 2], ['2026-11', 'S2', 40, 4], ['2026-11', 'S2', 40, 4], ['2026-12', 'S3', 50, 5]];
  const fresh = () => X(async c => {
    const old = c.workbook.worksheets.getItemOrNullObject('Edits'); await c.sync(); if (!old.isNullObject) old.delete();
    const w = c.workbook.worksheets.add('Edits'); w.getRange('A1:D7').formulas = DATA.map(r => r.map((v, j) => j === 0 && v[0] === '2' ? "'" + v : v)); w.getRange('F1:G1').formulas = [['Total', '=SUM(C2:C7)']];
    if (isReal) { w.activate(); w.getRange('D9').select(); const d = c.workbook.worksheets.getItem('Data'); d.activate(); d.getRange('F12').select(); }  // the user is on another sheet
    await c.sync(); changes.length = asked.length = 0; answer = true;
  });
  const T = async (name, real, f) => { if (only ? !new RegExp(only).test(name) : real && !isReal) return; group = name; const t = Date.now(), n = log.length; try { await fresh(); await f(); } catch (e) { fails++; log.push(`CRASH ${name}: ${e.stack || e}`); } if (isReal) console.log(`${name}: ${log.length === n ? 'ok' : log.slice(n).join('\n')} (${Math.round((Date.now() - t) / 1000)} s)`); };

  await T('whole sheets', false, async () => {
    /* Budget 2027.xlsx: Plan with the table Sales, Calc with formulas, Rates, and Notes, which is hidden. Here are a table Sales and a name Tax too */
    const FILE = 'C:\\Files\\Budget 2027.xlsx', make = budget || (() => { Mock.others = { 'Budget 2027.xlsx': { sheets: [{ name: 'Plan', rows: [['Store', 'Amount'], ['A', 10]] }, { name: 'Calc', rows: [['=Plan!B2*6']] }, { name: 'Rates', rows: [[5]] }, { name: 'Notes', rows: [], visibility: 'Hidden' }],
      names: ['Tax_2', 'Amounts'], renamed: [['Tax', 'Tax_2'], ['Sales', 'Sales_2']], still: { formulas: 2, sheets: ['Rates'], pivots: [] }, rules: 1, checks: 1 } }; return FILE; });
    await X(async c => { at(c).getRange('J1:K2').values = [['K', 'V'], ['a', 1]]; at(c).tables.add('J1:K2', true).name = 'Sales'; c.workbook.setName('Tax', '=Edits!$C$2'); await c.sync(); });
    const names = () => X(async c => { const l = c.workbook.names; l.load('items/name'); await c.sync(); return l.items.map(x => x.name).filter(x => !x.startsWith('_xl')).sort(); });
    const all = await sheets(), had = await names(), of = (s, addr, what = 'values') => X(async c => { const r = c.workbook.worksheets.getItem(s).getRange(addr); r.load(what); await c.sync(); return r[what]; });
    let file = make('closed');
    const copy = (...list) => XL.run('copy_sheets', { workbook: file, sheets: list });
    is('which there are', (await copy()).sheets.map(s => [s.name, s.visibility]), [['Plan', 'Visible'], ['Calc', 'Visible'], ['Rates', 'Visible'], ['Notes', 'Hidden']]); is('looking changes nothing', [await sheets(), changes.length], [all, 0]);
    is('no such sheet', await copy('Plan', 'Nope').catch(e => e.message), 'Budget 2027.xlsx has no sheet named “Nope”. It has: Plan, Calc, Rates, Notes'); is('then nothing came', await sheets(), all);
    const t = Date.now(), got = await copy('Calc', 'Plan'); if (isReal) console.log(`  two sheets of a closed file: ${Date.now() - t} ms`);
    is('copied', [got.sheets, got.file], [[{ from: 'Plan', name: 'Plan' }, { from: 'Calc', name: 'Calc' }], 'Budget 2027.xlsx']); is('at the end', await sheets(), [...all, 'Plan', 'Calc']);
    is('told', [got.renamed_because_that_name_was_here_already, got.still_reads_the_other_file.sheets, got.excel_left_out.colour_rules, got.excel_left_out.cells_with_a_dropdown_or_check], [['Tax is Tax_2', 'Sales is Sales_2'], ['Rates'], 1, 1]);
    is('card', last().text + ' ' + last().ref, 'Copied 2 sheets from Budget 2027.xlsx to Plan!A1'); is('the sum', (await of('Calc', 'A1'))[0][0], 60);
    if (isReal) {  // a wrong number would come from the table or the name of here: 1 and 300
      is('numbers', (await of('Calc', 'A2:A6')).flat(), [60, 10, 1, 8, 60]); is('formulas', (await of('Calc', 'A1:A5', 'formulas')).flat().map(f => f.replace(/'.*\[/, "'[")), ['=SUM(Plan!B2:B4)', '=SUM(Sales_2[Amount])', "='[Budget 2027.xlsx]Rates'!B2*2", '=Tax_2*10', '=Vat*100']);
      is('formulas that read the file', got.still_reads_the_other_file, { formulas: 1, sheets: ['Rates'], pivots: [] });
      is('looks', await X(async c => { const l = c.workbook.worksheets.getItem('Calc').getRange('A1').getLooks(['bold', 'fill', 'columnWidth']), charts = c.workbook.worksheets.getItem('Calc').charts; charts.load('items/name'); await c.sync(); return [l.value.bold[0][4], l.value.fill[0][4], l.value.columnWidth[0][4], charts.items.length]; }), [true, 65535, 31, 1]);
    }
    asked.length = 0; await undo(); is('undo', [await sheets(), await names(), asked.length], [all, had, 0]);
    is('a hidden one', (await copy('Notes')).sheets, [{ from: 'Notes', name: 'Notes', hidden: true }]); await undo();
    await go('sheet', { action: 'add', new_name: 'Plan' }); is('a name that is taken', (await copy('Plan')).sheets, [{ from: 'Plan', name: 'Plan (2)' }]); await undo(); await undo();
    if (isReal) {
      make('open'); file = 'Budget 2027.xlsx'; const g = await copy('Calc'); is('of an open workbook', [(await of('Calc', 'A1:A6')).flat(), g.still_reads_the_other_file.sheets.sort(), g.still_reads_the_other_file.formulas], [[60, 60, 10, 1, 8, 60], ['Plan', 'Rates'], 3]); await undo();
      is('the user is still here', await X(async c => { const s = c.workbook.worksheets.getActiveWorksheet(), r = c.workbook.getActiveCell(); s.load('name'); r.load('address'); await c.sync(); return s.name + ' ' + r.address; }), 'Data Data!F12');
      file = make('password'); is('a password', await copy('Plan').catch(e => e.message), '“Budget 2027.xlsx” has a password. The user has to open it in Excel first');
      file = make('1904'); is('dates from 1904', /every date would move by 4 years/.test(await copy('Plan').catch(e => e.message)), true);
      file = make('deep'); is('hidden for good', /hidden in a way that Excel does not copy/.test(await copy('Notes').catch(e => e.message)), true); is('nothing came', await sheets(), all);
    }
    await X(async c => { c.workbook.deleteName('Tax'); await c.sync(); });
  });

  await T('sheets', false, async () => {
    const all = await sheets();
    await go('sheet', { action: 'add', new_name: 'New one', tab_color: '#1F4E79' }); is('add', (await sheets()).includes('New one'), true); await undo(); is('add, undo', await sheets(), all);
    is('copy', await go('sheet', { action: 'copy', new_name: 'Edits copy' }), { done: true, sheet: 'Edits copy' });
    is('copy has the data', await X(async c => { const r = c.workbook.worksheets.getItem('Edits copy').getRange('G1'); r.load('values'); await c.sync(); return r.values; }), [[190]]);
    await undo(); is('copy, undo', await sheets(), all); is('copy, undo asks nothing', asked.length, 0);
    await go('sheet', { action: 'change', new_name: 'Edits 2', tab_color: '#FF0000', gridlines: false, position: 1 });
    is('renamed and moved', await X(async c => { const l = c.workbook.worksheets; l.load('items/name,items/tabColor,items/gridlines'); await c.sync(); const s = l.items[0]; return [s.name, s.tabColor, s.gridlines]; }), ['Edits 2', 255, false]);
    await undo(); is('change, undo', await X(async c => { const s = at(c); s.load('tabColor,gridlines,position'); await c.sync(); return [s.tabColor, s.gridlines, s.position]; }), ['none', true, all.length]); is('order, undo', await sheets(), all);
    await go('sheet', { action: 'change', visible: false }); is('hidden', await X(async c => { const s = at(c); s.load('visibility'); await c.sync(); return s.visibility; }), 'Hidden'); await undo();
    await X(async c => { c.workbook.worksheets.getItem('Report').getRange('D1').formulas = [['=Edits!C2*2']]; });
    answer = false; is('delete, no', (await go('sheet', { action: 'delete' })).done, false); is('still there', await sheets(), all);
    is('delete tells', [/A1:G7/, /formula.* on Report/, /cannot be undone/].map(r => r.test(asked.at(-1).note)), [true, true, true]); is('delete is always asked', asked.at(-1).safe, false);
    answer = true; const gone = await go('sheet', { action: 'delete' }); is('delete', (await sheets()).includes('Edits'), false); if (isReal) is('broken formulas are told', gone.formulas_now_broken, 1);
    await X(async c => { c.workbook.worksheets.getItem('Report').getRange('D1').clear(); });
    is('no such sheet', await XL.run('sheet', { action: 'delete', sheet: 'Nope' }).catch(e => e.message), 'There is no sheet named Nope');
  });

  await T('protection', false, async () => {
    await go('sheet', { action: 'protect' }); is('protected', /protected|protect/i.test(await wrong('cells', { action: 'clear', range: 'A1' })), true);
    await go('sheet', { action: 'unprotect' }); is('asks', asked.at(-1).title, 'Unprotect the sheet “Edits”?'); is('unprotected', (await go('cells', { action: 'clear', range: 'A1' })).done, true);
  });

  await T('rows and columns', false, async () => {
    const was = await cells();
    await go('lines', { action: 'insert', range: '3:4' }); is('insert rows', (await cells()).map(r => r[2]), ['Sales', 30, '', '', 10, 20, 40, 40]); is('formula follows', (await cells())[0][6], '=SUM(C2:C9)'); await undo(); is('insert, undo', await cells(), was);
    await go('lines', { action: 'insert', range: 'B:B' }); is('insert column', (await cells())[1].slice(0, 4), ['2026-10', '', 'S1', 30]); await undo(); is('insert column, undo', await cells(), was);
    await go('lines', { action: 'delete', range: '2:3' }); is('delete rows', (await cells()).map(r => r[2]), ['Sales', 20, 40, 40, 50, '', '', '']); is('asked', [asked.length, asked[0].safe], [1, undefined]);
    await go('lines', { action: 'hide', range: 'C' }); is('hidden', await looks('C1', 'columnHidden'), [[true]]); await undo(); is('hide, undo', await looks('C1', 'columnHidden'), [[false]]);
    await go('lines', { action: 'hide', range: 'B' }); await go('lines', { action: 'hide', range: 'A:C' }); await undo(); is('what was hidden before stays so', [await looks('A1', 'columnHidden'), await looks('B1', 'columnHidden'), await looks('C1', 'columnHidden')].flat(2), [false, true, false]); await undo();
    await go('lines', { action: 'resize', range: '1:1', size: 30 }); is('height', await looks('A1', 'rowHeight'), [[30]]); await undo();
    await go('lines', { action: 'autofit', range: 'A:D' }); await go('lines', { action: 'group', range: '2:3' }); await undo(); await go('lines', { action: 'freeze', range: 'B2' }); await go('lines', { action: 'unfreeze' });
    is('wrong range', await wrong('lines', { action: 'delete', range: 'A1:B2' }), 'range must be whole rows such as 5:8, or whole columns such as C:D.');
  });
  await T('rows that are used elsewhere', true, async () => { const r = await go('lines', { action: 'delete', range: 'C:C' }); is('told', [r.formulas_now_broken, r.examples.map(h => h.cell || h.cells)], [1, ['Edits!F1']]); });
  await T('rows of a table', false, async () => {
    await go('table', { action: 'create', range: 'A1:D7', new_name: 'tblE' }); is('all rows', await wrong('lines', { action: 'delete', range: '2:7' }), 'These are all the rows of table tblE. Leave one row, or clear the contents instead.');
    is('all rows, cells', await wrong('cells', { action: 'delete', range: 'A2:D7' }), 'These are all the rows of table tblE. Leave one row, or clear the contents instead.');
    await go('lines', { action: 'delete', range: '3:7' }); is('all but one', (await cells('A1:D3')).map(r => r[2]), ['Sales', 30, '']);
  });

  await T('clear, copy, move', false, async () => {
    const was = await cells('A1:J20'), back = async what => { await undo(); is(`${what}, undo`, await cells('A1:J20'), was); };
    await go('format', { range: 'A1:D1', bold: true, fill: '#1F4E79' });
    await go('cells', { action: 'clear', range: 'A2:B3' }); is('clear', (await cells('A2:B3')).flat(), ['', '', '', '']); is('clear is asked, can be undone', asked.at(-1).safe, true); await back('clear');
    await go('cells', { action: 'clear', range: 'A1:D2', what: 'all' }); is('clear all', await looks('A1', 'bold'), [[false]]); await back('clear all'); is('clear all, looks', await looks('A1:D1', 'bold'), [[true]]);
    await go('cells', { action: 'clear', range: 'A1:D2', what: 'formats' }); is('clear formats', [await looks('A1', 'bold'), (await cells('A1'))[0][0]], [[[false]], 'Month']); await undo(); is('clear formats, undo', await looks('A1:D1', 'bold'), [[true]]);
    const n = asked.length; await go('cells', { action: 'copy', range: 'C1:D7', to: 'I10' }); is('copy', (await cells('I10:J11')), [['Sales', 'Cost'], [30, 3]]); is('copy to empty cells asks nothing', asked.length, n); await back('copy');
    await go('cells', { action: 'copy', range: 'A1:B2', to: 'C2' }); is('copy over data asks', asked.at(-1).title, 'Overwrite 4 cells?'); await back('copy over data');
    await go('cells', { action: 'move', range: 'A1:D7', to: 'Edits!F10' }); is('move', [(await cells('F10'))[0][0], (await cells('A1'))[0][0], (await cells('G1'))[0][0]], ['Month', '', '=SUM(H11:H16)']); await back('move');
  });
  await T('copy a part', true, async () => {
    await go('cells', { action: 'copy', range: 'G1', to: 'I1', what: 'values' }); is('values', await cells('I1'), [[190]]); await undo();
    await go('cells', { action: 'copy', range: 'A1:D2', to: 'I1', transpose: true }); is('transpose', await cells('I1:J4'), [['Month', '2026-10'], ['Store', 'S1'], ['Sales', 30], ['Cost', 3]]); await undo(); is('transpose, undo', (await cells('I1:J4')).flat().join(''), '');
    await go('format', { range: 'C2', number_format: '0.00', bold: true }); await go('cells', { action: 'copy', range: 'C2', to: 'C3:C7', what: 'formats' }); is('formats', [await looks('C3:C7', 'numberFormat', 'bold'), (await cells('C3'))[0][0]], [[['0.00'], [true]], 10]); await undo(); is('formats, undo', await looks('C3:C7', 'bold'), [[false]]);
    await go('format', { range: 'A1', column_width: 33 }); await go('cells', { action: 'copy', range: 'A:A', to: 'K:K', what: 'column_widths' }); is('widths', Math.round((await looks('K1', 'columnWidth'))[0][0]), 33);
    await go('cells', { action: 'copy', range: 'G1', to: 'G2:G4', what: 'formulas' }); is('fill down', await cells('G2:G4'), [['=SUM(C3:C8)'], ['=SUM(C4:C9)'], ['=SUM(C5:C10)']]);
  });
  await T('merge', true, async () => {
    const was = await cells(); await go('cells', { action: 'merge', range: 'A1:B2' }); is('merged', (await cells('A1:B2')).flat(), ['Month', '', '', '']); is('asks', asked.at(-1).note, 'Only the first value stays, the other 3 are lost.'); await undo(); is('merge, undo', await cells(), was);
    await go('cells', { action: 'merge', range: 'A1:B2' }); const r = await go('cells', { action: 'unmerge', range: 'A1:D7' }); is('unmerge', r.was_merged, ['A1:B2']); await undo(); is('unmerge, undo', (await go('cells', { action: 'unmerge', range: 'A1:D7' })).was_merged, ['A1:B2']);
    await go('cells', { action: 'merge', range: 'A10:C10' }); await go('cells', { action: 'copy', range: 'A1:D7', to: 'A10' }).then(() => {}, e => is('copy over merged', e.message, '')); await undo(); is('copy over merged, undo', (await go('cells', { action: 'unmerge', range: 'A9:D20' })).was_merged, ['A10:C10']);
  });
  await T('cells in and out', false, async () => {
    const was = await cells(); await go('cells', { action: 'insert', range: 'C2:C3' }); is('insert', (await cells()).map(r => r[2]), ['Sales', '', '', 30, 10, 20, 40, 40]); await undo(); is('insert, undo', await cells(), was);
    await go('cells', { action: 'insert', range: 'A2', shift: 'right' }); is('insert to the right', (await cells())[1].slice(0, 3), ['', '2026-10', 'S1']); await undo(); is('insert to the right, undo', await cells(), was);
    await go('cells', { action: 'delete', range: 'C2:C3' }); is('delete', (await cells()).map(r => r[2]), ['Sales', 20, 40, 40, 50, '', '', '']);
  });
  await T('replace', false, async () => {
    const was = await cells(); is('replace', (await go('cells', { action: 'replace', find: 's2', replace_with: 'North' })).replaced, 3); is('replaced', (await cells('B1:B7')).flat(), ['Store', 'S1', 'North', 'S1', 'North', 'North', 'S3']); is('shows old and new', asked.at(-1).diff[0], { cell: 'B3', before: 'S2', after: 'North' }); await undo(); is('replace, undo', await cells(), was);
    is('in formulas', [(await go('cells', { action: 'replace', find: 'C2:C7', replace_with: 'D2:D7' })).replaced, (await cells('G1'))[0][0]], [1, '=SUM(D2:D7)']); is('match case', (await go('cells', { action: 'replace', find: 's2', replace_with: 'x', match_case: true })).replaced, 0);
    is('whole number', [(await go('cells', { action: 'replace', find: '40', replace_with: '41', range: 'C1:C7' })).replaced, (await cells('C5:C6')).flat()], [2, [41, 41]]);
    answer = false; is('no', (await go('cells', { action: 'replace', find: 'S1', replace_with: 'x' })).done, false);
  });
  await T('duplicates', true, async () => {
    const was = await cells(); is('removed', (await go('cells', { action: 'remove_duplicates', range: 'A1:D7' })).removed, 1); await undo(); is('undo', await cells(), was);
    is('by column', (await go('cells', { action: 'remove_duplicates', range: 'A1:D7', columns: ['Store'] })).removed, 3); await undo(); is('by column, undo', await cells(), was);
    await go('table', { action: 'create', range: 'A1:D7', new_name: 'tblE' }); await X(async c => { at(c).getRange('A9').values = [['below']]; });
    is('table', (await go('cells', { action: 'remove_duplicates', range: 'A1:D7', columns: ['Month', 'Store'] })).removed, 1); await undo(); is('table, undo', await cells(), was.map((r, i) => i === 0 ? r : r)); is('below the table', (await cells('A9'))[0][0], 'below');
    is('table size', (await X(async c => { const r = c.workbook.tables.getItem('tblE').getRange(); r.load('address'); await c.sync(); return r.address; })), 'Edits!A1:D7');
  });
  await T('links', true, async () => {
    await go('cells', { action: 'link', range: 'A10', address: 'https://example.com', text: 'Site' }); is('link', await X(async c => { const l = at(c).getLinks(); await c.sync(); return l.value; }), [{ cell: 'A10', address: 'https://example.com/', place: null }]); is('text', (await cells('A10'))[0][0], 'Site');
    await go('cells', { action: 'unlink', range: 'A10' }); is('unlinked', await X(async c => { const l = at(c).getLinks(); await c.sync(); return l.value.length; }), 0); await undo(); is('unlink, undo', await X(async c => { const l = at(c).getLinks(); await c.sync(); return l.value.length; }), 1);
    await go('cells', { action: 'link', range: 'B10', place: 'Report!A1' }); await undo(); is('link, undo', (await cells('B10'))[0][0], '');
  });

  await T('sort', true, async () => {
    const was = await cells(); await go('sort', { range: 'A1:D7', by: [{ column: 'Store' }, { column: 'Sales', descending: true }] }); is('sorted', (await cells('B2:C7')).map(r => r.join(' ')), ['S1 30', 'S1 20', 'S2 40', 'S2 40', 'S2 10', 'S3 50']); is('asks', asked.at(-1).title, 'Sort 6 rows by Store, then Sales (high to low)?'); await undo(); is('sort, undo', await cells(), was);
    is('torn rows', /Column C next to A1:B7 is filled too/.test(await wrong('sort', { range: 'A1:B7', by: [{ column: 'Store' }] })), true);
    is('no such column', /no column Region here. Columns: A Month, B Store/.test(await wrong('sort', { range: 'A1:D7', by: [{ column: 'Region' }] })), true);
    await go('table', { action: 'create', range: 'A1:D7', new_name: 'tblE' }); await go('sort', { table: 'tblE', by: [{ column: 'Sales' }] }); is('table', (await cells('C2:C7')).flat(), [10, 20, 30, 40, 40, 50]); await undo(); is('table, undo', (await cells('C2:C7')).flat(), [30, 10, 20, 40, 40, 50]);
    await go('sort', { range: 'A1:D7', by: [{ column: 'C', descending: true }] }); is('a range that is a table', (await cells('C2:C7')).flat(), [50, 40, 40, 30, 20, 10]);
  });
  await T('filter', true, async () => {
    const shown = async a => (await go('filter', { range: 'A1:D7', ...a })).rows_shown;
    is('values', await shown({ column: 'Store', values: ['S1', 'S3'] }), 3); await undo(); is('filter gone', await X(async c => { const s = at(c); s.load('filter'); await c.sync(); return s.filter; }), null);
    is('greater', await shown({ column: 'Sales', operator: '>', value: 25 }), 4); is('and', await shown({ column: 'Store', operator: 'contains', value: '2' }), 2); await go('filter', { clear: true }); is('between', await shown({ column: 'Sales', operator: 'between', value: 20, value2: 30 }), 2);
    is('another range', (await go('filter', { range: 'F1:G1', column: 'Total', operator: 'not_blank' }).catch(e => e.message)) !== undefined, true);
    await fresh(); await go('table', { action: 'create', range: 'A1:D7', new_name: 'tblE' });
    is('table', (await go('filter', { table: 'tblE', column: 'Store', values: ['S2'] })).rows_shown, 3); is('second', (await go('filter', { table: 'tblE', column: 'Sales', operator: 'top', value: 2 })).rows_shown, 2); await undo(); is('table, undo keeps the first', (await go('filter', { table: 'tblE', column: 'Month', values: ['2026-10'] })).rows_shown, 1);
    await go('filter', { table: 'tblE', clear: true }); is('cleared', (await go('filter', { table: 'tblE', column: 'Month', operator: 'begins_with', value: '2026' })).rows_shown, 6);
  });

  await T('colour rules', true, async () => {
    const add = async (range, o) => (await go('rules', { action: 'add', range, ...o })).rules.at(-1), list = async () => (await go('rules', { action: 'list' })).rules;
    is('cell', await add('C2:C7', { kind: 'cell', operator: '>', value: 25, fill: '#C6EFCE', color: '#006100', bold: true }), { index: 1, kind: 'cell', cells: 'C2:C7', operator: '>', value: 25, fill: '#C6EFCE', color: '#006100', bold: true });
    is('formula starts at the first cell', (await add('A2:D7', { kind: 'formula', formula: '=AND($C2>20,$D2<4.5)', fill: '#FFEB9C' })).formula, '=AND($C2>20,$D2<4.5)');
    is('between', await add('D2:D7', { kind: 'cell', operator: 'between', value: 1.5, value2: 3.5, fill: '#FF0000' }).then(r => [r.value, r.value2]), [1.5, 3.5]);
    is('text', (await add('B2:B7', { kind: 'text', text: 'S2', color: '#FF0000' })).text, 'S2');
    for (const kind of ['top', 'bottom', 'duplicate', 'unique', 'above_average', 'below_average', 'blank', 'not_blank', 'error']) is(kind, (await add('C2:C7', { kind, rank: 2, fill: '#FFFF00' })).kind, /duplicate|unique/.test(kind) ? 'duplicate or unique' : kind);
    is('scale', (await add('C2:C7', { kind: 'color_scale', colors: ['#F8696B', '#FFEB84', '#63BE7B'] })).kind, 'color_scale'); is('bar', (await add('C2:C7', { kind: 'data_bar', color: '#4C9F8B' })).kind, 'data_bar'); is('icons', (await add('C2:C7', { kind: 'icons', icons: 'traffic_lights' })).kind, 'icons');
    is('all', (await list()).length, 16); await undo(); is('undo', (await list()).length, 15); await go('rules', { action: 'delete', index: 1 }); is('delete', (await list())[0].kind, 'formula');
    is('wrong formula', await wrong('rules', { action: 'add', range: 'A1', kind: 'formula', formula: '=IF(' }), 'Excel does not accept this rule. Check its formula or values'); await go('rules', { action: 'clear' }); is('cleared', (await list()).length, 0);
  });
  await T('checks', true, async () => {
    const get = async range => (await go('validation', { action: 'get', range })).validation;
    await go('validation', { action: 'set', range: 'B2:B7', kind: 'list', items: ['S1', 'S2', 'S3'], error_message: 'Choose a store' }); is('list', await get('B2:B7').then(v => [v.kind, v.value, v.error_message]), ['list', ['S1', 'S2', 'S3'], 'Choose a store']); await undo(); is('list, undo', await get('B2'), null);
    await go('validation', { action: 'set', range: 'B2:B7', kind: 'list', source: 'Report!A1:A3' }); is('list from cells', (await get('B2')).value, '=Report!$A$1:$A$3');
    await go('validation', { action: 'set', range: 'C2:C7', kind: 'decimal', operator: 'between', value: 0.5, value2: 99.5 }); is('decimal', await get('C2').then(v => [v.operator, v.value, v.value2]), ['between', 0.5, 99.5]);
    await go('validation', { action: 'set', range: 'C2:C7', kind: 'formula', formula: '=AND(C2>0,C2<D2*20)' }); is('formula starts at the first cell', (await get('C3:C7')).value, '=AND(C3>0,C3<D3*20)'); await undo(); is('decimal is back', await get('C2').then(v => [v.kind, v.value]), ['decimal', 0.5]);
    await go('validation', { action: 'set', range: 'A2:A7', kind: 'date', operator: '>=', value: '2026-01-31' }); is('date', await get('A2').then(v => v.kind), 'date'); await go('validation', { action: 'clear', range: 'A2:D7' }); is('cleared', await get('A2'), null); await undo();
  });

  await T('names', true, async () => {
    const get = async name => (await XL.run('overview')).names.find(n => n.startsWith(name + ' '));
    await go('name', { action: 'set', name: 'Sales_total', refers_to: 'G1' }); is('set', await get('Sales_total'), 'Sales_total =Edits!$G$1'); await go('name', { action: 'set', name: 'Sales_total', refers_to: 'Report!A1:B2' }); is('changed', [await get('Sales_total'), asked.at(-1).title], ['Sales_total =Report!$A$1:$B$2', 'Change the name Sales_total?']); await undo(); is('undo', await get('Sales_total'), 'Sales_total =Edits!$G$1');
    await go('name', { action: 'delete', name: 'sales_total' }); is('deleted', await get('Sales_total'), undefined); await undo(); is('delete, undo', await get('Sales_total'), 'Sales_total =Edits!$G$1'); await go('name', { action: 'delete', name: 'Sales_total' });
  });
  await T('tables', true, async () => {
    const tables = async () => (await XL.run('overview')).tables.map(t => t.name + ' ' + t.address).filter(t => /Edits/.test(t));
    await go('table', { action: 'create', range: 'A1:D7', new_name: 'tblE' }); await go('write', { cell: 'A1', values: DATA.map(r => r.map(v => typeof v === 'number' ? v + 1 : v)) }); is('written over, still a table', [await tables(), (await cells('C2'))[0][0]], [['tblE Edits!A1:D7'], 31]); await undo(); is('and after undo', [await tables(), (await cells('C2'))[0][0]], [['tblE Edits!A1:D7'], 30]);
    await go('write', { cell: 'A1', values: DATA.map(r => [...r, 'x']) }); is('with more around it', (await tables()).length, 1); await fresh();
    const was = await cells(); await go('format', { range: 'A1:D1', fill: '#1F4E79', color: '#FFFFFF' }); const l = await looks('A1:D7', 'fill', 'bold'); await go('table', { action: 'create', range: 'A1:D7', new_name: 'tblE', style: 'TableStyleMedium2' }); await undo(); is('create, undo', [await cells(), await looks('A1:D7', 'fill', 'bold')], [was, l]);
    await go('table', { action: 'create', range: 'A1:D7', new_name: 'tblE' }); await go('table', { action: 'change', table: 'tblE', new_name: 'tblF', totals: { Sales: 'Sum', Cost: 'Average' } }); is('totals', (await cells('C8:D8'))[0], ['=SUBTOTAL(109,[Sales])', '=SUBTOTAL(101,[Cost])']); await undo(); is('change, undo', [(await cells('A8:D8'))[0].join(''), (await XL.run('overview')).tables.some(t => t.name === 'tblE')], ['', true]);
    await go('table', { action: 'change', table: 'tblE', range: 'A1:D5' }); await undo(); is('size, undo', (await XL.run('overview')).tables.find(t => t.name === 'tblE').address, 'Edits!A1:D7');
    await go('table', { action: 'to_range', table: 'tblE' }); is('normal cells', (await XL.run('overview')).tables.some(t => t.name === 'tblE'), false); await undo(); is('normal cells, undo', (await XL.run('overview')).tables.some(t => t.name === 'tblE'), true);
  });

  await T('pivot tables', true, async () => {
    const made = await go('pivot', { action: 'create', name: 'pvtSales', source: 'A1:D7', rows: ['Store'], columns: ['Month'], values: [{ field: 'Sales', name: 'Net sales', format: '#,##0' }], layout: 'tabular' });
    is('made', [made.cells, made.rows, made.columns, made.values], ['pvtSales!A3:E8', ['Store'], ['Month'], [{ field: 'Sales', function: 'Sum', name: 'Net sales', format: '#,##0' }]]); is('adds up', made.first_rows.at(-1), ['Grand Total', 40, 100, 50, 190]);
    is('two values', await go('pivot', { action: 'change', name: 'pvtSales', columns: [], values: ['Sales', { field: 'Sales', function: 'Count' }, 'Cost'] }).then(r => [r.values.map(v => `${v.function} ${v.field}`), r.columns, r.first_rows.at(-1)]), [['Sum Sales', 'Count Sales', 'Sum Cost'], [], ['Grand Total', 190, 6, 19]]);
    is('change, undo', await undo().then(() => go('pivot', { action: 'read', name: 'pvtSales' })).then(r => [r.columns, r.values.map(v => v.name), r.first_rows.at(-1)]), [['Month'], ['Net sales'], ['Grand Total', 40, 100, 50, 190]]);
    is('filter', await go('pivot', { action: 'change', name: 'pvtSales', filters: [{ field: 'Month', items: ['2026-11', '2026-12'] }], columns: [] }).then(r => [r.filters, r.first_rows.at(-1)]), [[{ field: 'Month', items: ['2026-11', '2026-12'] }], ['Grand Total', 150]]);
    is('order of rows', (await go('pivot', { action: 'change', name: 'pvtSales', filters: [], rows: ['Month', 'Store'] })).rows, ['Month', 'Store']); is('order changed', (await go('pivot', { action: 'change', name: 'pvtSales', rows: ['Store', 'Month'], total_row: false, subtotals: false, style: 'PivotStyleMedium2', repeat_labels: true })).rows, ['Store', 'Month']);
    await X(async c => { at(c).getRange('C2').values = [[1000]]; }); is('refresh', await go('pivot', { action: 'refresh', name: 'pvtSales' }).then(r => r.first_rows.flat().includes(1000)), true);
    is('overview', (await XL.run('overview')).pivot_tables.map(p => p.name), ['pvtSales']); is('wrong field', /no column named Region/.test(await wrong('pivot', { action: 'change', name: 'pvtSales', rows: ['Region'] })), true);
    is('twice', await wrong('pivot', { action: 'create', name: 'pvtSales', source: 'A1:D7', rows: ['Store'] }), 'There is a pivot table named pvtSales already.');
    await go('pivot', { action: 'create', name: 'pvtHere', source: 'A1:D7', rows: ['Store'], values: ['Cost'], to: 'I3' }); is('on this sheet', (await cells('I3:J7')).at(-1), ['Grand Total', 19]); is('asks nothing', asked.length, 0);
    await go('shape', { action: 'add_slicer', of: 'pvtHere', field: 'Store', cells: 'L3:M10' }); is('slicer', (await go('shape', { action: 'list' })).shapes.map(s => s.kind), ['slicer']); await undo(); await undo(); is('create, undo', (await cells('I3:J7')).flat().join(''), '');
    await go('pivot', { action: 'delete', name: 'pvtSales' }); is('deleted', (await XL.run('overview')).pivot_tables, undefined); await XL.run('sheet', { action: 'delete', sheet: 'pvtSales' });
    await go('table', { action: 'create', range: 'A1:D7', new_name: 'tblE' }); is('of a table', await go('pivot', { action: 'create', name: 'pvtT', source: 'tblE', rows: ['Store'], values: ['Sales'] }).then(r => [r.source, r.first_rows.length]), ['tblE', 5]); await undo(); is('undo takes the sheet away', (await sheets()).includes('pvtT'), false);
  });

  await T('pivot by month', true, async () => {
    await X(async c => { at(c).getRange('A1:D9').formulas = [['Date', 'Store', 'Net sales', 'Cost'], ['=DATE(2025,11,3)', 'S1', 100, 60], ['=DATE(2025,11,20)', 'S2', 50, 40], ['=DATE(2025,12,5)', 'S1', 200, 100], ['=DATE(2026,1,9)', 'S2', 80, 60], ['=DATE(2026,11,4)', 'S1', 150, 75], ['=DATE(2026,11,30)', 'S2', 60, 30], ['=DATE(2026,12,1)', 'S1', 220, 110], ['=DATE(2026,12,31)', 'S2', 40, 40]]; });
    const r = await go('pivot', { action: 'create', name: 'pvtDates', source: 'A1:D9', rows: ['Date'], group: [{ field: 'Date', by: ['years', 'months'] }], values: [{ field: 'Net sales', name: 'Sales' }], layout: 'tabular', subtotals: false });
    is('years and months', [r.rows, r.groups, r.first_rows.slice(1).map(x => [x[0], x.at(-1)])], [['Years (Date)', 'Months (Date)'], [{ field: 'Date', by: ['years', 'months'] }], [['2025', 150], ['', 200], ['2026', 80], ['', 210], ['', 260], ['Grand Total', 900]]]);
    const side = await go('pivot', { action: 'change', name: 'pvtDates', rows: ['Months (Date)'], columns: ['Years (Date)'], group: [{ field: 'Date', by: ['years', 'months'] }], total_column: false, values: [{ field: 'Net sales', name: 'Sales' }, { field: 'Net sales', name: 'Growth', show_as: 'percent_difference_from', base_field: 'Years (Date)' }] });
    is('versus last year', [side.rows, side.values[1], side.first_rows.find(x => x[0] === 'Nov')], [['Months (Date)'], { field: 'Net sales', function: 'Sum', name: 'Growth', format: '0.0%', show_as: 'percent_difference_from', base_field: 'Years (Date)', base_item: '(previous)' }, ['Nov', 150, '', 210, 0.4]]);
    await undo(); const back = await go('pivot', { action: 'read', name: 'pvtDates' }); is('undo', [back.rows, back.columns, back.values.map(v => v.name), back.first_rows.at(-1).at(-1)], [['Years (Date)', 'Months (Date)'], [], ['Sales'], 900]);
    const q = await go('pivot', { action: 'change', name: 'pvtDates', rows: ['Date'], group: [{ field: 'Date', by: ['quarters', 'years'] }] }); is('quarters', [q.rows, q.groups[0].by], [['Years (Date)', 'Quarters (Date)'], ['years', 'quarters']]); await undo(); is('undo, months again', (await go('pivot', { action: 'read', name: 'pvtDates' })).groups[0].by, ['years', 'months']);
    for (const by of ['days', 'months', 'quarters', 'years']) { const one = await go('pivot', { action: 'change', name: 'pvtDates', rows: ['Date'], group: [{ field: 'Date', by: [by] }] }); is(`only ${by}`, [one.rows.length, one.groups[0].by, one.first_rows.length], [1, [by], { days: 10, months: 5, quarters: 4, years: 4 }[by]]); }
    const own = await go('pivot', { action: 'create', name: 'pvtOwn', source: 'A1:D9', rows: ['Store'], calculated: [{ name: 'Margin', formula: "('Net sales'-Cost)/'Net sales'" }], values: [{ field: 'Net sales', name: 'Sales' }, { field: 'Margin', name: 'Margin %', format: '0.0%' }, { field: 'Net sales', name: 'Share', show_as: 'percent_of_column' }, { field: 'Net sales', name: 'Rank', show_as: 'rank_down', base_field: 'Store' }], sort: [{ field: 'Store', by: 'Sales', descending: false }] });
    is('own calculation, share, rank, sort', own.first_rows.slice(1).map(x => x.map(v => typeof v === 'number' ? Math.round(v * 1000) / 1000 : v)), [['S2', 230, 0.261, 0.256, 2], ['S1', 670, 0.485, 0.744, 1], ['Grand Total', 900, 0.428, 1, '']]); is('said', [own.calculated, own.sort], [[{ name: 'Margin', formula: "=('Net sales'-Cost)/'Net sales'" }], [{ field: 'Store', order: 'ascending', by: 'Sales' }]]);
    await go('pivot', { action: 'change', name: 'pvtOwn', sort: [{ field: 'Store', by: 'Sales', descending: true }] }); is('sorted the other way', (await go('pivot', { action: 'read', name: 'pvtOwn' })).first_rows[1][0], 'S1'); await undo(); is('undo the sort', (await go('pivot', { action: 'read', name: 'pvtOwn' })).first_rows[1][0], 'S2');
    await go('pivot', { action: 'change', name: 'pvtOwn', calculated: [{ name: 'Profit', formula: "'Net sales'-Cost" }], values: ['Profit'] }); await undo(); const now = await go('pivot', { action: 'read', name: 'pvtOwn' }); is('undo a new calculation', [now.calculated.map(x => x.name), now.values.map(v => v.name)], [['Margin'], ['Sales', 'Margin %', 'Share', 'Rank']]);
    is('wrong formula', /does not accept the calculated field Bad/.test(await wrong('pivot', { action: 'change', name: 'pvtOwn', calculated: [{ name: 'Bad', formula: 'Nope+1' }] })), true); is('no base', /needs base_field/.test(await wrong('pivot', { action: 'change', name: 'pvtOwn', values: [{ field: 'Cost', show_as: 'running_total' }] })), true);
    is('text is no date', /needs a real date/.test(await wrong('pivot', { action: 'create', name: 'pvtText', source: 'A1:D9', rows: ['Store'], values: ['Cost'], group: [{ field: 'Store', by: ['months'] }] })), true); is('nothing left of it', (await sheets()).includes('pvtText'), false); is('asks nothing', asked.length, 0);
    for (const n of ['pvtDates', 'pvtOwn']) { await go('pivot', { action: 'delete', name: n }); await XL.run('sheet', { action: 'delete', sheet: n }); }
  });
  await T('notes', true, async () => {
    const list = async () => (await go('note', { action: 'list' })).notes.map(x => [x.cell, x.note ?? x.comment]);
    await go('note', { action: 'set', cell: 'C2', text: 'Check this\nsecond line' }); is('set', await list(), [['C2', 'Check this\nsecond line']]); await go('note', { action: 'set', cell: 'C2', text: 'Newer' }); is('replace asks', asked.at(-1).title, 'Replace this note?'); await undo(); is('replace, undo', await list(), [['C2', 'Check this\nsecond line']]);
    await go('note', { action: 'delete', cell: 'C2' }); is('deleted', await list(), []); await undo(); is('delete, undo', (await list()).length, 1);
  });
  await T('printing', true, async () => {
    const was = await go('page', {}); is('before', [was.orientation, was.scale], ['Portrait', 100]);
    is('set', (await go('page', { orientation: 'Landscape', paper: 'A4', print_area: 'A1:D7', title_rows: '1:1', fit_wide: 1, fit_tall: 0, footer_center: 'Page &P of &N', center: true })).page, { orientation: 'Landscape', paper: 'A4', print_area: '$A$1:$D$7', title_rows: '$1:$1', fit_wide: 1, center: true, footer_center: 'Page &P of &N' });
    await undo(); is('undo', await go('page', {}), was);
  });
  await T('shapes', true, async () => {
    const list = async () => (await go('shape', { action: 'list' })).shapes;
    // Excel counts the arrow of a dropdown as a shape, once its cell is selected
    await go('validation', { action: 'set', range: 'D2:D3', kind: 'list', items: ['Open', 'Closed'] }); if (isReal) await X(async c => { at(c).activate(); at(c).getRange('D2').select(); }); is('a dropdown is no shape', await list(), []);
    const box = await go('shape', { action: 'add_text', text: 'Read me', cells: 'I2:K5', fill: '#FFF2CC', border: 'none', size: 12, bold: true, name: 'Hint' }); is('text', (await list())[0], { name: 'Hint', kind: 'text', cells: 'I2:K5', text: 'Read me' });
    await XL.run('sheet', { action: 'add', new_name: 'Only a text' }); await XL.run('shape', { sheet: 'Only a text', action: 'add_text', text: 'Read me', cells: 'B2:D4' }); await XL.run('sheet', { sheet: 'Only a text', action: 'delete' }); is('a sheet with only a text box is not empty', [asked.at(-1).safe, /1 shape/.test(asked.at(-1).note), /empty/.test(asked.at(-1).note)], [false, true, false]);
    await go('shape', { action: 'change', name: 'Hint', text: 'New text', cells: 'I8:K9' }); is('changed', (await list())[0].cells, 'I8:K9'); await undo(); is('change, undo', (await list())[0], { name: 'Hint', kind: 'text', cells: 'I2:K5', text: 'Read me' }); await go('shape', { action: 'delete', name: 'Hint' }); is('deleted', [box.done, (await list()).length], [true, 0]);
    await go('shape', { action: 'add_picture', data: 'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNk+M9QDwADhgGAWjR9awAAAABJRU5ErkJggg==', cells: 'I2:J5' }); is('picture', (await list())[0].kind, 'picture'); await undo(); is('picture, undo', (await list()).length, 0);
  });
  await T('long text', true, async () => {
    await X(async c => { at(c).getRange('A9').formulas = [['x'.repeat(9000)]]; }); is('next to formulas', (await cells('A1:G9')).flat().filter(v => typeof v === 'string' && (v[0] === '=' || v.length === 9000)).map(v => v.length), [11, 9000]);
    is('found', (await XL.run('search', { text: 'S3', sheet: 'Edits' })).total, 1); await go('cells', { action: 'clear', range: 'A1:G9' }); await undo(); is('clear, undo', [(await cells('A9'))[0][0].length, (await cells('G1'))[0][0]], [9000, '=SUM(C2:C7)']);
  });
  await T('looks', true, async () => {
    await go('format', { range: 'A1:D1', underline: true, strikethrough: true, vertical_align: 'Center', indent: 1, row_height: 30, border: 'outline', border_style: 'medium', border_color: '#1F4E79' });
    const seen = (await go('read', { range: 'A1:D2', formats: true })).formats; is('read', [seen.underline, seen.strike, seen.align, Object.keys(seen).sort()], [{ 'A1:D1': true }, { 'A1:D1': true }, { 'A1:D1': 'Left' }, ['align', 'columnWidth', 'name', 'size', 'strike', 'underline']]);
    await undo(); is('undo', await looks('A1:D1', 'underline', 'rowHeight', 'borders'), [[false], [(await looks('A2', 'rowHeight'))[0][0]], await looks('A3:D3', 'borders').then(x => x[0])]);
  });
  await T('charts', true, async () => {
    await go('chart', { name: 'c1', type: 'ColumnClustered', source: 'B1:C7', position: 'I2:P18', axis_min: 0, axis_max: 80, value_title: 'Sales', category_title: 'Store', series: [{ trendline: true }] }); is('made', (await XL.run('overview')).sheets.find(s => s.name === 'Edits').charts, ['c1']);
    for (const type of ['Treemap', 'Sunburst', 'Funnel', 'Histogram', 'Pareto', 'BoxWhisker', 'Radar', 'Waterfall']) is(type, (await go('chart', { name: type, type, source: 'B1:C7', position: 'I20:P30' }).catch(e => ({ ok: e.message }))).ok, true);
    is('picture', (await go('look', { chart: 'c1' })).png.length > 1000, true);
  });

  const MODEL = [['Price', 10], ['Pieces', 100], ['Cost', 6], ['Profit', '=(I1-I3)*I2'], ['Margin', '=I4/(I1*I2)']], model = () => X(async c => { at(c).getRange('H1:I5').formulas = MODEL; at(c).getRange('I1').numberFormat = '#,##0'; at(c).getRange('I5').numberFormat = '0.0%'; });
  await T('what if, a table', false, async () => {
    await model(); const numbers = async a => (await cells(a, 'values')).map(r => r.map(v => typeof v === 'number' ? Math.round(v * 1000) / 1000 : v));
    const r = await go('what_if', { action: 'table', formulas: ['I4'], down: { cell: 'I1', values: [8, 10, 12] }, across: { cell: 'I2', values: [50, 100] }, to: 'K1' });
    is('two inputs', [r.address, await numbers('K1:M4')], ['Edits!K1:M4', [[400, 50, 100], [8, 100, 200], [10, 200, 400], [12, 300, 600]]]); is('the model is as it was', await numbers('I1:I4'), [[10], [100], [6], [400]]); is('asks nothing', asked.length, 0);
    if (isReal) { await X(async c => { at(c).getRange('I3').values = [[5]]; }); is('follows the model', (await numbers('L2'))[0][0], 150); is('formats', await looks('K2:M2', 'numberFormat'), [['#,##0', 'General']]); }
    await undo(); is('undo', await cells('K1:M4'), Array(4).fill(['', '', ''])); if (isReal) await X(async c => { at(c).getRange('I3').values = [[6]]; });
    await go('what_if', { action: 'table', formulas: ['I4', 'I5'], down: { cell: 'I1', values: [8, 12] }, to: 'K1' }); is('one input, two results', await numbers('K1:M3'), [['', 400, 0.4], [8, 200, 0.25], [12, 600, 0.5]]); await undo();
    is('filled already', /filled already/.test(await wrong('what_if', { action: 'table', formulas: ['I4'], down: { cell: 'I1', values: [1] }, to: 'A1' })), true); is('covers its cell', /would cover|filled already/.test(await wrong('what_if', { action: 'table', formulas: ['I4'], down: { cell: 'I1', values: [1] }, to: 'I1' })), true);
    is('a formula as input', /I4 holds a formula/.test(await wrong('what_if', { action: 'table', formulas: ['I5'], down: { cell: 'I4', values: [1] }, to: 'K1' })), true); is('no formula', /I2 holds no formula/.test(await wrong('what_if', { action: 'table', formulas: ['I2'], down: { cell: 'I1', values: [1] }, to: 'K1' })), true);
    is('another sheet', /sheet of the cells that it changes: give to on Edits/.test(await wrong('what_if', { action: 'table', formulas: ['I4'], down: { cell: 'I1', values: [1] }, to: 'Report!K1' })), true); is('too large', /at most 2,500/.test(await wrong('what_if', { action: 'table', formulas: ['I4'], down: { cell: 'I1', values: Array(3000).fill(1) }, to: 'K1' })), true);
    is('depends on nothing', /All results are the same/.test((await go('what_if', { action: 'table', formulas: ['I4'], down: { cell: 'G1', values: [1, 2] }, to: 'K1' }).catch(e => e.message)).warning || ''), false); is('nothing half', (await cells('K1:M4')).flat().join(''), ''); await X(async c => { at(c).getRange('H6').values = [[1]]; });
    is('not in the model', /All results are the same/.test((await go('what_if', { action: 'table', formulas: ['I4'], down: { cell: 'H6', values: [1, 2] }, to: 'K1' })).warning), true); await undo();
  });
  await T('what if, scenarios', false, async () => {
    await model(); const r = await go('what_if', { action: 'compare', scenarios: [{ name: 'Good', cells: { I1: 12, I2: 120 } }, { name: 'Bad', cells: { I1: 9 } }], results: ['I4', 'I5'] });
    is('compare', [r.scenarios, r.inputs, r.outcomes.map(o => [o.cell, o.values.map(v => Math.round(v * 1000) / 1000)])], [['Now', 'Good', 'Bad'], [{ cell: 'Edits!I1', values: [10, 12, 9] }, { cell: 'Edits!I2', values: [100, 120, 100] }], [['Edits!I4', [400, 720, 300]], ['Edits!I5', [0.4, 0.5, 0.333]]]]);
    is('nothing changed', [changes.length, asked.length, await cells('I1:I5')], [0, 0, MODEL.map(x => [x[1]])]);
    await go('what_if', { action: 'save', name: 'Good', cells: { I1: 12, I2: 120 }, comment: 'If prices go up' }); await go('what_if', { action: 'save', name: 'Bad', cells: { I1: 9 } });
    const list = (await go('what_if', { action: 'list' })).scenarios; is('list', list.map(x => [x.name, x.cells, x.values.map(Number)]), [['Good', 'I1,I2', [12, 120]], ['Bad', 'I1', [9]]]);
    is('compare saved ones', (await go('what_if', { action: 'compare', scenarios: [{ name: 'good' }, { name: 'Bad' }], results: ['I4'] })).outcomes[0].values, [400, 720, 300]); changes.length = 2;
    const shown = await go('what_if', { action: 'show', name: 'Good' }); is('show', [shown.changed.length, (await cells('I1:I2', 'values')).flat(), asked.length, asked[0].safe], [2, [12, 120], 1, true]); await undo(); is('show, undo', (await cells('I1:I2')).flat(), [10, 100]);
    answer = false; is('no', [(await go('what_if', { action: 'show', name: 'Bad' })).done ?? false, (await cells('I1'))[0][0]], [false, 10]); answer = true;
    await go('what_if', { action: 'save', name: 'Good', cells: { I1: 15 } }); is('saved again', (await go('what_if', { action: 'list' })).scenarios.find(x => x.name === 'Good').values.map(Number), [15]); await undo(); is('the old one is back', (await go('what_if', { action: 'list' })).scenarios.find(x => x.name === 'Good').values.map(Number), [12, 120]);
    await go('what_if', { action: 'delete', name: 'Bad' }); is('deleted', (await go('what_if', { action: 'list' })).scenarios.length, 1); await undo(); is('deleted, undo', (await go('what_if', { action: 'list' })).scenarios.length, 2);
    is('a formula', /I4 holds a formula/.test(await wrong('what_if', { action: 'save', name: 'X', cells: { I4: 1 } })), true); is('no such one', /no scenario named X on Edits. There are: /.test(await wrong('what_if', { action: 'show', name: 'X' })), true); is('no result', /I2 holds no formula/.test(await wrong('what_if', { action: 'compare', scenarios: [{ cells: { I1: 1 } }], results: ['I2'] })), true);
  });
  const dirty = rows => X(async c => { const w = at(c); w.getRange('A1:G8').clear(); const r = w.getRange('A1').getResizedRange(rows.length - 1, rows[0].length - 1); r.formulas = rows.map(x => x.map(v => typeof v === 'string' && v && v[0] !== '=' ? "'" + v : v)); });
  await T('clean', false, async () => {
    await dirty([['Name', 'Amount', 'Date', 'Region'], ['  Lan\u00a0 Nguyen ', '1.234,50', '25/12/2026', 'North'], ['Example Co', '(2.000)', '01/02/2026', ''], ['x', 15, '2026-03-04', ''], ['y', 'n/a', 'soon', 'South'], ['z', '=B4*2', '31.01.26', '']]);
    const r = await go('clean', { range: 'A1:D6', steps: [{ do: 'trim' }, { columns: ['Amount'], do: 'to_number' }, { columns: ['Date'], do: 'to_date' }, { columns: ['Region'], do: 'fill_blanks' }] });
    is('cleaned', await cells('A1:D6'), [['Name', 'Amount', 'Date', 'Region'], ['Lan Nguyen', 1234.5, 46381, 'North'], ['Example Co', -2000, 46054, 'North'], ['x', 15, 46085, 'North'], ['y', 'n/a', 'soon', 'South'], ['z', '=B4*2', 46053, 'South']]);
    is('said', [r.steps, r.left_as_it_was], [{ 'spaces removed': 1, 'text to numbers': 2, 'text to dates': 4, 'blanks filled': 3 }, { 'Amount: no number': { count: 1, examples: ['B5 n/a'] }, 'Date: no date': { count: 1, examples: ['C5 soon'] } }]);
    is('asked once', [asked.length, asked[0].title, asked[0].safe], [1, 'Clean 10 cells?', true]); await undo(); is('undo', await cells('A2:D3', 'values'), [['  Lan\u00a0 Nguyen ', '1.234,50', '25/12/2026', 'North'], ['Example Co', '(2.000)', '01/02/2026', '']]);
    answer = false; await go('clean', { range: 'A1:D6', steps: [{ do: 'trim' }] }); is('no', (await cells('A2', 'values'))[0][0], '  Lan\u00a0 Nguyen '); answer = true; is('nothing to do', (await go('clean', { range: 'A1:D6', steps: [{ columns: ['Region'], do: 'trim' }] })).done, false);
  });
  await T('clean, what is not certain', false, async () => {
    const number = async (...list) => { await dirty([['A'], ...list.map(x => [x])]); return go('clean', { range: `A1:A${list.length + 1}`, steps: [{ do: 'to_number' }] }).then(() => cells(`A2:A${list.length + 1}`), e => e.message).then(x => typeof x === 'string' ? x.split('.')[0] + '.' : x.flat()); };
    is('1,234: ask', /^In column A, 1,234 can be a number with decimals/.test(await number('1,234', '5,678')), true); is('one tells it', await number('1,234', '5,678.5'), [1234, 5678.5]); is('the other way', await number('1.234', '5,5'), [1234, 5.5]); is('thousands', await number('1.234.567', '1.500'), [1234567, 1500]);
    is('both', /in two ways/.test(await number('1,5', '2.25')), true); is('money, percent, minus', await number('$1,200.50', '-3', '12-', '45.5%', '1 000 000', '₫5,000,000'), [1200.5, -3, -12, 0.455, 1000000, 5000000]); is('codes stay', await number('0101', '5', '12345678901234567', '1-2', '12 May'), ['0101', 5, '12345678901234567', '1-2', '12 May']);
    await dirty([['A'], ['1,234'], ['5,678']]); await go('clean', { range: 'A1:A3', steps: [{ do: 'to_number', decimal: ',' }] }); is('told', (await cells('A2:A3')).flat(), [1.234, 5.678]);
    const date = async (order, ...list) => { await dirty([['A'], ...list.map(x => [x])]); return go('clean', { range: `A1:A${list.length + 1}`, steps: [{ do: 'to_date', ...(order ? { order } : {}) }] }).then(() => cells(`A2:A${list.length + 1}`), e => e.message).then(x => typeof x === 'string' ? x : x.flat()); };
    is('01/02: ask', /can have the day or the month first/.test(await date(null, '01/02/2026', '03/04/2026')), true); is('told', await date('MDY', '01/02/2026', '03/04/2026'), [46024, 46085]); is('both orders', /day first and dates with the month first/.test(await date(null, '25/12/2026', '12/25/2026')), true);
    is('ways to write it', await date(null, '2026-12-25', '20261225', '25 Dec 2026', '25-Dec-26', '2026-12-25T18:00:00'), [46381, 46381, 46381, 46381, 46381.75]); is('no such day', await date(null, '31/02/2026', '30/01/2026'), ['31/02/2026', 46052]);
    await dirty([['A', 'B'], [46054, 'x'], ['25/12/2026', 'y']]); is('dates that Excel may have read wrong', /wrong way round/.test((await go('clean', { range: 'A1:B3', steps: [{ columns: ['A'], do: 'to_date' }] })).notes?.[0]), true);
  });
  await T('clean beside a formula with more results', true, async () => {
    await dirty([['A', 'B'], ['x ', ''], ['y ', ''], ['z', '']]); await X(async c => { at(c).getRange('B2').formulas = [['=A2:A4&" "']]; }); is('spills', (await cells('B2:B4', 'values')).flat(), ['x  ', 'y  ', 'z ']);
    is('the rest is empty', (await cells('B2:B4')).flat(), ['=A2:A4&" "', '', '']); await go('clean', { range: 'A1:B4', steps: [{ do: 'trim' }] }); is('cleaned', (await cells('A2:B4', 'values')).flat(), ['x', 'x ', 'y', 'y ', 'z', 'z ']); await undo(); is('undo', (await cells('A2:B4', 'values')).flat(), ['x ', 'x  ', 'y ', 'y  ', 'z', 'z ']);
  });
  await T('clean, split', false, async () => {
    await dirty([['Code', 'N'], ['HCM - S1', 1], ['HN - S2 - x', 2], ['DN', 3]]); const r = await go('clean', { range: 'A1:B4', steps: [{ columns: ['Code'], do: 'split', by: ' - ', into: ['City', 'Shop'] }] });
    is('split', await cells('A1:D4'), [['Code', 'N', 'City', 'Shop'], ['HCM - S1', 1, 'HCM', 'S1'], ['HN - S2 - x', 2, 'HN', 'S2 - x'], ['DN', 3, 'DN', '']]); is('said', r.notes, ['1 row of Code had fewer parts than 2.']); await undo(); is('undo', await cells('A1:D2'), [['Code', 'N', '', ''], ['HCM - S1', 1, '', '']]);
    await dirty([['Code', 'N', 'Full'], ['a-b', 1, 'x']]); is('no room', /right of the range, but/.test(await wrong('clean', { range: 'A1:B2', steps: [{ columns: ['Code'], do: 'split', by: '-', into: ['P', 'Q'] }] })), true); is('not in it', /No cell of column Code holds/.test(await wrong('clean', { range: 'A1:C2', steps: [{ columns: ['Code'], do: 'split', by: '|', into: ['P', 'Q'] }] })), true);
    await X(async c => { at(c).getRange('C1:C2').clear(); const t = at(c).tables.add(at(c).getRange('A1:B2'), true); t.name = 'tblClean'; }); await go('clean', { table: 'tblClean', range: undefined, steps: [{ columns: ['Code'], do: 'split', by: '-', into: ['P', 'Q'] }, { columns: ['N'], do: 'fill_blanks', value: 0 }] }); is('in a table', await cells('A1:D2'), [['Code', 'N', 'P', 'Q'], ['a-b', 1, 'a', 'b']]);
    is('one undo', changes.length, 1); await undo(); is('a table, undo', await cells('A1:D2'), [['Code', 'N', '', ''], ['a-b', 1, '', '']]);
  });
  await T('goal seek', false, async () => {
    await X(async c => { at(c).getRange('I1:I4').formulas = [[80], [100], ['=I1/I2'], ['=1/(I2-I2)']]; });  // sales, price, share, an error
    const r = await go('goal', { cell: 'I3', target: 0.25, by_changing: 'I2' }); is('found', [r.found, r.was, r.value, r.result, r.cell], [true, 100, 320, 0.25, 'Edits!I2']); is('filled in', (await cells('I1:I4')).flat(), [80, 320, '=I1/I2', '=1/(I2-I2)']);
    is('asked', [asked.length, asked[0].safe, asked[0].diff], [1, true, [{ cell: 'I2', before: 100, after: 320 }]]); await undo(); is('undo', (await cells('I2'))[0][0], 100);
    answer = false; const no = await go('goal', { cell: 'I3', target: 0.25, by_changing: 'I2' }); is('no', [no.found, no.written, no.value, (await cells('I2'))[0][0]], [true, false, 320, 100]); answer = true;
    const never = await go('goal', { cell: 'I3', target: -1, by_changing: 'I4' }).catch(e => e.message); is('a formula cannot change', never, 'I4 must hold a number that somebody typed. Now it holds a formula.');
    await X(async c => { at(c).getRange('I3').formulas = [['=I2*I2+1']]; }); const none = await go('goal', { cell: 'I3', target: 0, by_changing: 'I2' }); is('no answer', [none.found, (await cells('I2'))[0][0]], [false, 100]);
    is('no formula', await wrong('goal', { cell: 'I1', target: 1, by_changing: 'I2' }), 'I1 holds no formula, so it does not follow I2.'); is('more cells', await wrong('goal', { cell: 'I3', target: 1, by_changing: 'I1:I2' }), 'cell and by_changing are one cell each.');
    await X(async c => { at(c).getRange('I2:I3').formulas = [[''], ['=I2*4']]; }); const blank = await go('goal', { cell: 'I3', target: 10, by_changing: 'I2' }); is('from an empty cell', [blank.found, blank.value], [true, 2.5]); await undo(); is('empty again', (await cells('I2'))[0][0], '');
  });
  /* On the real Excel only when it is asked for by name: it opens PowerPoint, with a new presentation */
  if (!isReal || /powerpoint/i.test(only)) await T('PowerPoint', false, async () => {
    const file = async () => (await go('slides', { action: 'look' })).presentations[0], add = a => go('slides', { action: 'add', ...a });
    const first = await add({ title: 'Sales grew', range: 'A1:D7', new_presentation: true, text: ['One', 'Two'] }); is('a table', [first.done, first.slide, first.as, first.png.length > 0], [true, 1, 'table', true]);
    const name = first.file; is('in front', await file(), { name, titles: ['Sales grew'] }); is('said', last().text, `Added slide 1 “Sales grew” to “${name}”`); is('asks nothing', asked.length, 0);
    await go('chart', { name: 'c1', type: 'ColumnClustered', source: 'B1:C7', position: 'I2:P18' });
    const chart = await add({ title: 'By store', chart: 'c1' }); is('a chart', [chart.slide, chart.as, /linked/.test(chart.notes)], [2, 'chart', true]); is('as a picture', (await add({ title: 'Picture', chart: 'c1', as: 'picture' })).as, 'picture');
    is('many rows', (await add({ title: 'Long', range: 'A1:D40' })).as, 'picture'); is('only text', (await add({ title: 'Next', text: ['Do this'], file: name })).as, undefined); is('in order', (await file()).titles, ['Sales grew', 'By store', 'Picture', 'Long', 'Next']);
    await undo(); await undo(); await undo(); is('undo', (await file()).titles, ['Sales grew', 'By store']);
    if (tell) {  // a window is open in PowerPoint: wait, and say so
      const events = []; await Excel.start({ busy: m => events.push(m.slides) }); tell('!office 25'); is('waits for PowerPoint', [(await file()).titles.length, events], [2, [true, true]]);
    }
    const more = await add({ slide: 1, chart: 'c1', as: 'picture' }); is('on a slide', [more.slide, more.id], [1, first.id]); await undo(); is('that, undo', (await file()).titles, ['Sales grew', 'By store']);
    is('a picture of one', (await go('slides', { action: 'look', slide: 2 })).png.length > 0, true); await go('slides', { action: 'remove', id: chart.id }); is('removed', (await file()).titles, ['Sales grew']);
    is('not of this chat', /Only slides that you added/.test(await wrong('slides', { action: 'remove', id: 1 })), true); is('no such slide', /no slide 9/.test(await wrong('slides', { action: 'add', slide: 9, text: ['x'] })), true);
    is('no title', await wrong('slides', { action: 'add', chart: 'c1' }), 'A new slide needs a title.'); is('no chart', /no chart named c9/.test(await wrong('slides', { action: 'add', title: 'x', chart: 'c9' })), true); is('no file', /not|no/.test(await wrong('slides', { action: 'add', title: 'x', file: 'Nope.pptx' })), true);
    is('too much', /has 40,000 cells/.test(await wrong('slides', { action: 'add', title: 'x', range: 'A1:D10000' })), true); is('nothing half', (await file()).titles, ['Sales grew']); is('the workbook is as it was', (await cells()).length, 8);
    await go('slides', { action: 'remove', id: first.id }); is('empty', (await file()).titles, []);
  });

  await X(async c => { const s = c.workbook.worksheets.getItemOrNullObject('Edits'); await c.sync(); if (!s.isNullObject) s.delete(); });
  Object.assign(UI, own);
  return `${fails ? `${fails} of ${count} FAILED` : `PASS ${count} checks`}${log.map(x => '\n' + x).join('')}`;
};
