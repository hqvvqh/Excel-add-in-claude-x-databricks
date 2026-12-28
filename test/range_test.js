/* On /mock: the tab Auto ranges. The card when Claude sets ranges up, Run and Run all, a new month, what stops a run, Edit and Unlink. Returns PASS or the differences. */
(async () => {
  const wait = ms => new Promise(r => setTimeout(r, ms)), bad = []; let count = 0;
  const is = (what, got, want) => { count++; if (JSON.stringify(got) !== JSON.stringify(want)) bad.push(`${what}: ${JSON.stringify(got)}, expected ${JSON.stringify(want)}`); };
  const until = async (what, f) => { for (let i = 0; i < 400; i++) { if (f()) return true; await wait(20); } bad.push(`${what}: did not happen`); return false; }, idle = async () => { await wait(60); while (Auto.isRunning()) await wait(20); await wait(60); };
  const buttons = (root = document) => [...root.querySelectorAll('button')].filter(b => b.offsetParent), press = (label, root) => { const b = buttons(root).find(b => b.innerText.trim() === label); if (!b) throw Error(`no button ${label}`); b.click(); };
  const items = () => [...document.querySelectorAll('#auto-list .item')], item = n => items()[n - 1], lines = n => item(n).innerText.split('\n').filter(Boolean), card = () => [...document.querySelectorAll('.card.ask, .card')].find(x => x.offsetParent && x.querySelector('.acts .main')), text = x => x.innerText.replace(/\s*\n\s*|\t/g, ' | ');
  const cells = (sheet, a) => Excel.run(async c => { const r = c.workbook.worksheets.getItem(sheet).getRange(a); r.load('values'); await c.sync(); return r.values; }), write = (sheet, cell, values) => Excel.run(async c => { let w = c.workbook.worksheets.getItemOrNullObject(sheet); w.load('name'); await c.sync(); if (w.isNullObject) w = c.workbook.worksheets.add(sheet); w.getRange(cell).getResizedRange(values.length - 1, values[0].length - 1).formulas = values; await c.sync(); });
  const inFile = edit => Excel.run(async c => { const x = c.workbook.ask('setup.get'); await c.sync(); const s = JSON.parse(x.value); if (edit) { edit(s); c.workbook.do('setup.set', JSON.stringify(s)); await c.sync(); } return s; });
  const month = m => s => { for (const p of s.params) p.value = p.name === 'from_date' ? `2026-${m}-01` : `2026-${m}-${m === '11' ? 30 : 31}`; }, period = async m => { await inFile(month(m)); await XL.readSetup(); tab('ranges'); await wait(80); };
  const V = [['Furniture', 'Stores', 44100, 47950], ['Furniture', 'Online', 15180, 17220], ['Lighting', 'Stores', 20890, 21640], ['Lighting', 'Online', 8240, 8910]];
  const q1 = (rows = V) => rows.map(([g, n, a, b]) => `select substr(:from_date, 1, 7) as month, '${g}' as category, '${n}' as channel, case when :to_date < '2026-12' then ${a} else ${b} end as net_sales`).join('\nunion all\n');
  const q2 = `select substr(:from_date, 1, 7) as month, 'S' || (1 + id) as store, 10 * id as units from range(6) where id < case when :to_date < '2026-12' then 4 else 6 end`;
  const slow = "select '2026-12' as month, 'Furniture' as category, 'Stores' as channel, count(*) as net_sales from range(4000000000000)";
  await write('Monthly', 'A4', [['Month', "'2026-10", "'2026-11", 'Total'], ['Furniture', '=B6+B7', '=C6+C7', '=SUM(B5:C5)'], ['Stores', 42800, 44100, '=SUM(B6:C6)'], ['Online', 13950, 15180, '=SUM(B7:C7)'], ['Lighting', '=B9+B10', '=C9+C10', '=SUM(B8:C8)'], ['Stores', 19050, 20890, '=SUM(B9:C9)'], ['Online', 7420, 8240, '=SUM(B10:C10)']]);
  await write('Stores', 'A1', [['Month', 'Store', 'Units'], ...[0, 1, 2, 3].map(i => ["'2026-11", 'S' + (1 + i), 10 * i])]); clearLog();

  // the tab without a range
  tab('ranges'); await wait(100);
  is('empty: what is there', [$('data-title').innerText, $('btn-add').hidden, $('ranges-count').hidden, $('run-all').hidden, document.querySelectorAll('#data .kind').length], ['Auto ranges', true, true, true, 2]);
  await Excel.run(async c => { c.workbook.worksheets.getItem('Monthly').getRange('A4:D10').select(); await c.sync(); }); Mock.press('selection'); await wait(300);
  is('empty: the selected cells', $('range-at').innerText, 'Selected: Monthly!A4:D10');
  press('Set up with Claude'); await wait(200);
  is('start goes to the chat', [$('chat').hidden, input.value.startsWith('Set up these cells as an auto range'), document.querySelector('#composer .quote, .quote')?.innerText.includes('Monthly!A4:D10')], [false, true, true]);
  input.value = ''; sync(); document.querySelector('.quote button')?.click();
  let asked = null; const wasClick = $('attach-file').onclick; $('attach-file').onclick = () => { asked = input.value; };
  tab('ranges'); press('Moving from a Python script? Attach it in the chat'); $('attach-file').onclick = wasClick;
  is('a Python script', [$('chat').hidden, asked?.includes('Python script that I attach')], [false, true]); input.value = ''; sync();

  // Claude sets up two: the card, View queries, No, Save
  await XL.saveParam({ name: 'from_date', type: 'date', value: '2026-11-01' }, { name: 'to_date', type: 'date', value: '2026-11-30' });
  const setUp = async (sql = q1(), only) => {
    const load = async (id, job, columns, kinds, rows) => { await XL.run('load_start', { load: id, job, used: XL.store().params, columns, kinds, by: 'Lan Nguyen' }); await XL.run('load_rows', { load: id, rows }); };
    await load(901, { name: 'By channel', kind: 'months', ref: 'Monthly!A4:D10', cols: { month: 'month', group: 'category', name: 'channel', value: 'net_sales' }, sql }, ['month', 'category', 'channel', 'net_sales'], ['text', 'text', 'text', 'number'], V.map(([g, n, a]) => ['2026-11', g, n, a]));
    if (!only) await load(902, { name: 'By store', kind: 'list', ref: 'Stores!A1:C5', map: {}, sql: q2 }, ['month', 'store', 'units'], ['text', 'text', 'number'], [0, 1, 2, 3].map(i => ['2026-11', 'S' + (1 + i), 10 * i]));
    return XL.run('range_save', { loads: only ? [901] : [901, 902] });
  };
  let p = setUp(q1(), true); await until('the card', card); let c = card();
  is('card: what goes where', [c.querySelector('b').innerText, [...c.querySelectorAll('dt')].map(x => x.innerText).join(), c.querySelector('dd .ref')?.innerText], ['Save this auto range?', 'Name,Where,Column,Row,Kept', 'Monthly!A4:D10']);
  is('card: the check', [text(c.querySelector('table')), c.querySelector('.good')?.innerText.trim()], ['Check: 2026-11 | In the sheet | Databricks | Furniture, Stores | 44,100 | 44,100 | Furniture, Online | 15,180 | 15,180 | Lighting, Stores | 20,890 | 20,890 | Lighting, Online | 8,240 | 8,240', 'All 4 cells are the same']);
  is('card: the query is closed', [...c.querySelectorAll('pre')].map(x => !!x.offsetParent), [false]); press('View query', c); is('card: the query opens', [...c.querySelectorAll('pre')].map(x => !!x.offsetParent && x.innerText === q1()), [true]);
  press('No', c); is('No saves nothing', [(await p).saved, XL.store().jobs.length], [false, 0]);
  p = setUp(); await until('the card for two', card); is('card for two', [card().querySelector('b').innerText, text(card().querySelector('table'))], ['Save 2 auto ranges?', 'Check: 2026-11 | The same | By channel | 4 of 4 cells | By store | 4 of 4 rows']);
  press('Save both'); is('saved', (await p).ranges.map(r => r.address), ['Monthly!A4:D10', 'Stores!A1:C5']);

  // both tabs: what is where
  await write('Table', 'A1', [['Month', 'Units'], ["'2026-10", 1]]); await Excel.run(async c => { const s = c.workbook.worksheets.getItem('Table'), t = s.tables.add(s.getRange('A1:B2'), true); t.name = 'tbl'; await c.sync(); });
  await XL.saveJob({ key: 'k1', name: 'A table', table: 'tbl', sql: 'select substr(:from_date, 1, 7) as month, 7 as units where :to_date is not null', map: { month: 'Month', units: 'Units' }, mode: 'key', keys: ['Month'], at: 1, rows: 1 });
  await period('11');
  is('ranges tab', [items().length, lines(1).slice(0, 4), lines(2)[2], $('run-all').innerText, $('run-what').innerText, $('data-count').innerText, $('ranges-count').innerText, $('data-share').innerText.includes('run the ranges')], [2, ['By channel', 'Run', 'Month table in Monthly!A4:D10', 'Never run'], 'List in Stores!A1:C5', 'Run all 3', '1 table and 2 ranges', '1', '2', true]);
  tab('data'); await wait(80); is('tables tab', [$('data-title').innerText, items().length, lines(1)[0], $('btn-add').innerText, $('run-all').innerText], ['Auto tables', 1, 'A table', 'Add table', 'Run all 3']);
  $('tab-data').click(); is('tabs say which one is open', ['chat', 'data', 'ranges'].map(t => $('tab-' + t).ariaSelected).join(), 'false,true,false');

  // one range, through the server
  tab('ranges'); await write('Monthly', 'C6', [[1]]); press('Run', item(1)); await idle();
  is('run one', [$('toast').innerText, (await cells('Monthly', 'C6:C10')).flat(), /^4 cells, last run .+ by Lan Nguyen$/.test(lines(1)[3]), items().length], ['Updated 1 range', [44100, 15180, 29130, 20890, 8240], true, 2]);
  is('who changed what is on its own tab', [text($('auto-log')).includes('By channel: filled 4 cells for 2026-11'), (tab('data'), await wait(80), [...$('auto-log').children].filter(x => x.offsetParent).length), text($('auto-other')).startsWith('Updated 1 range')], [true, 0, true]);
  press('Show', $('auto-other')); await wait(80); is('Show goes there', $('tab-ranges').ariaSelected, 'true'); press('Undo', $('auto-log')); await wait(300); is('undo', (await cells('Monthly', 'C6'))[0][0], 1);

  // a new month asks first, also with "Accept all edits"; the others go on
  const how = settings.autoEdits; await period('12'); is('not run for this period', lines(2).at(-5), 'Never run'); $('run-all').click(); await until('the question', card);
  await until('the others', () => text($('auto-log')).includes('By store')); is('the question', [card().querySelector('b').innerText, lines(1)[3]], ['Add a column for 2026-12?', 'Waiting for your answer above']);
  is('nothing is written yet', (await cells('Monthly', 'C4:E4')).flat(), ['2026-11', 'Total', '']);
  press('No'); await idle(); is('No leaves it', [$('toast').innerText, (await cells('Monthly', 'C4:E4')).flat(), (await cells('Stores', 'B2:C8')).flat().join(), lines(1)[3]], ['Updated 2 of 3', ['2026-11', 'Total', ''], 'S1,0,S2,10,S3,20,S4,30,S5,40,S6,50,,', 'You said no, so no column was added for 2026-12']);
  press('Run', item(1)); await until('the question again', card); $('run-all').click(); await idle(); is('Stop closes the question', [!!card(), $('toast').innerText, (await cells('Monthly', 'D4'))[0][0]], [false, 'Stopped', 'Total']);
  press('Run', item(1)); await until('the question once more', card); press('Add and fill'); await idle();
  is('the new month', [$('toast').innerText, (await cells('Monthly', 'D4:E10')).map(r => r.join()), lines(1)[2]], ['Updated 1 range', ['2026-12,Total', '65170,137101', '47950,90751', '17220,46350', '30550,86150', '21640,61580', '8910,24570'], 'Month table in Monthly!A4:E10']);
  press('Undo', $('auto-log')); await wait(400); is('undo of the column', (await cells('Monthly', 'C4:E4')).flat(), ['2026-11', 'Total', '']);

  // a name without a row, a heading that is gone
  const key = XL.store().jobs.find(j => j.name === 'By channel').key; await XL.saveJob({ key, sql: q1([...V, ['Furniture', 'Live shopping', 5, 3480]]) }); await write('Stores', 'C1', [['Pieces']]); await period('11');
  $('run-all').click(); await idle(); is('stopped', [$('toast').innerText, item(1).querySelector('.problem b').innerText, item(2).querySelector('.problem b').innerText, buttons(item(2).querySelector('.problem')).map(b => b.innerText)], ['Updated 1 of 3', '“Furniture, Live shopping” has no row', 'The heading “Units” is gone', ['It is the same column', 'Ask Claude to fix it']]);
  press('It is the same column'); await idle(); is('the same column', [$('toast').innerText, !!item(2).querySelector('.problem'), XL.store().jobs.find(j => j.kind === 'list').map.units], ['Updated 1 range', false, 'Pieces']);
  const sent = [], real = ws.send.bind(ws); ws.send = m => { const x = JSON.parse(m); if (x.t === 'user' || x.text) sent.push(x.text); else real(m); };
  press('Run', item(1)); await idle(); press('Ask Claude to add the row'); await wait(300); ws.send = real;
  is('asks Claude', [$('chat').hidden, sent.join().includes('Furniture, Live shopping')], [false, true]); busy = false; clearLog(); sync(); tab('ranges'); await wait(80);
  await XL.saveJob({ key, sql: slow }); await period('11'); press('Run', item(1)); await wait(700); press('Stop', item(1)); await idle(); is('stop while Databricks works', [$('toast').innerText, item(1).innerText.includes('Stopped, the cells were left as they were')], ['Stopped', true]);

  // Edit
  await XL.saveJob({ key, sql: q1() }); await period('11'); press('Edit', item(1)); await wait(300); const form = $('form'), labels = () => [...form.querySelectorAll('.field > span')].map(x => x.innerText);
  is('Edit: what it shows', [form.querySelector('h1').innerText, labels(), form.querySelector('.addrow input').value, form.querySelector('.aside')?.innerText], ['Edit auto range', ['Name', 'Where', 'Months are in', 'Names are in', 'When a new month has no column', 'Databricks query'], 'Monthly!A4:D10', '“Stores” and “Online” come more than once, so the group above them counts too.']);
  await form.querySelector('.check').test(); await until('every name has a row', () => form.innerText.includes('All 4 names have a row in the sheet'));
  is('Edit: the columns', [...form.querySelectorAll('.map')].map(x => x.innerText.split('\n').filter(Boolean).slice(0, 2).join(' ')), ['Month e.g. 2026-11', 'Group e.g. Furniture', 'Name e.g. Stores', 'Value e.g. 44,100']);
  form.querySelector('.field input').value = 'Channels'; form.querySelector('.field input').dispatchEvent(new Event('input')); form.querySelector('.field input').dispatchEvent(new Event('change')); press('Save only'); await until('the form closes', () => form.hidden); await wait(200);
  is('Edit: saved', [lines(1)[0], (await inFile()).jobs.find(j => j.key === key).name, (await cells('Monthly', 'C6'))[0][0]], ['Channels', 'Channels', 1]);
  press('Edit', item(1)); await wait(300); await Excel.run(async c => { c.workbook.worksheets.getItem('Stores').getRange('A1:C7').select(); await c.sync(); }); press('Use selection'); await wait(400); is('Edit: other cells without months', form.querySelector('.warn')?.innerText, 'There is no column with names before the first month.');
  press('List\nOld rows make way for the new ones', form) ; await wait(300); is('Edit: as a list', [labels(), form.querySelector('.warn')], [['Name', 'Where', 'Databricks query'], null]); form.querySelector('.data-head button').click(); await wait(200);
  is('Edit: closed without saving', [(await inFile()).jobs.find(j => j.key === key).kind, $('tab-ranges').ariaSelected], ['months', 'true']);

  // a colleague unlinked one, and Unlink with Undo
  await inFile(s => { s.jobs = s.jobs.filter(j => j.key !== key); }); press('Run', item(2)); await idle(); is('their change is seen', [$('toast').innerText, items().length], ['Someone else changed the auto ranges just now. Check them, then run again', 1]);
  press('Unlink', item(1)); await wait(300); is('unlink', [items().length, text($('auto-log')).includes('Unlinked “By store”. The data stays in the cells')], [0, true]); press('Undo', $('auto-log')); await wait(300); is('undo of unlink', items().length, 1);
  press('Go to range'); await wait(200); is('go to range', (await XL.selection()).refs, ['Stores!A1:C5']);
  is('nothing in the page is wider than the pane', [...document.querySelectorAll('#data *')].filter(x => x.offsetParent && x.getBoundingClientRect().right > innerWidth + 1).length, 0);
  return bad.length ? bad.join('\n') : `PASS ${count} checks`;
})()
