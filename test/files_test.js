/* On /mock: another workbook is open next to this one, with a pane of its own (here in a frame), and Claude reads it. Through the real server. Returns PASS or the differences. */
(async () => {
  const wait = ms => new Promise(r => setTimeout(r, ms)), bad = []; let count = 0;
  const is = (what, got, want) => { count++; if (JSON.stringify(got) !== JSON.stringify(want)) bad.push(`${what}: ${JSON.stringify(got)}, expected ${JSON.stringify(want)}`); };
  const until = async test => { for (let i = 0; i < 100 && !test(); i++) await wait(30); return !!test(); };
  const chip = $('linked'), pop = () => document.querySelector('.files'), ticks = () => [...pop().querySelectorAll('.tick')].map(t => [t.innerText, t.querySelector('input').checked]);
  const ME = 'Sales pack Nov-26.xlsx', BUDGET = 'Budget 2027.xlsx', tool = async (name, input, from = ME) => { const r = await (await fetch(`/tool?in=${encodeURIComponent(from)}&name=${name}`, { method: 'POST', body: JSON.stringify(input) })).json(), t = r.content[0].text; return r.is_error ? t : JSON.parse(t); };
  const cells = (w, sheet, a) => w.eval('Excel').run(async c => { const r = c.workbook.worksheets.getItem(sheet).getRange(a); r.load('formulas'); await c.sync(); return r.formulas; });
  const open = async (name, rows) => {
    const f = document.createElement('iframe'); f.src = '/mock'; f.style.cssText = 'position:fixed;left:-900px;width:380px;height:600px'; document.body.append(f);
    await new Promise(r => { f.onload = r; }); const w = f.contentWindow, { wb } = w.eval('Mock');  // const, so not a property of the window
    await until(() => w.eval('ready') !== null);
    wb.name = name; Object.assign(wb.sheets[0], { name: 'Plan 2027' }); wb.sheets.length = 1; wb.tables.length = 0; wb.sheets[0].cells.clear(); wb.active = wb.sheets[0];
    await w.eval('XL').run('write', { sheet: 'Plan 2027', cell: 'A1', values: rows }); w.eval('Mock').press('workbook');
    return { f, w, wb };
  };

  await wait(300); is('alone: no button', [chip.hidden, $('ideas').innerText.includes('Compare')], [true, false]);
  const other = await open(BUDGET, [['Region', 'Budget', 'Code'], ['North', 1200, "'007"], ['South', 900, "'0101"], ['', '=B2+B3', '']]);
  is('the button comes', [await until(() => chip.title.includes(BUDGET)), chip.innerText, chip.title, $('ideas').innerText.includes(`Compare this workbook with ${BUDGET}`)], [true, '1', `Claude can also read ${BUDGET}`, true]);
  is('in the other pane too', [other.w.document.getElementById('linked').title], [`Claude can also read ${ME}`]);

  // reading
  is('overview', (await tool('excel_overview', { workbook: BUDGET })).sheets.map(s => [s.name, s.used]), [['Plan 2027', 'A1:C4']]);
  is('overview of this one', (await tool('excel_overview', {})).other_workbooks, [BUDGET]);
  const r = await tool('excel_read', { workbook: 'budget 2027', sheet: 'plan 2027 ', range: 'A:C' }); is('read', [r.workbook, r.values, r.formulas], [BUDGET, [['Region', 'Budget', 'Code'], ['North', 1200, '007'], ['South', 900, '0101'], ['', 2100]], { B4: '=B2+B3' }]);
  is('search', (await tool('excel_search', { workbook: BUDGET, text: 'south' })).hits.map(h => h.cell), ["'Plan 2027'!A3"]);
  is('no such sheet', await tool('excel_read', { workbook: BUDGET, sheet: 'Data', range: 'A1' }), 'Error: There is no sheet named Data');
  is('and back', (await tool('excel_overview', { workbook: ME }, BUDGET)).sheets.map(s => s.name), ['Data', 'Report']);

  // copying: with the question and Undo of this pane, and nothing in the other one
  const copy = to => tool('excel_copy_from', { workbook: BUDGET, sheet: 'Plan 2027', range: 'A1:C4', to_sheet: 'Report', to_cell: to }), press = label => [...document.querySelectorAll('#log .card button, #log .change button')].findLast(b => b.innerText === label).click(), before = await cells(window, 'Report', 'A1:D6');
  const free = await copy('F1'); is('copy', [free.written, free.copied_from, await cells(window, 'Report', 'F1:H4')], [true, `[${BUDGET}]'Plan 2027'!A1:C4`, [['Region', 'Budget', 'Code'], ['North', 1200, '007'], ['South', 900, '0101'], ['', 2100, '']]]);
  press('Undo'); await wait(200); is('Undo', await cells(window, 'Report', 'F1:H4'), Array(4).fill(['', '', '']));
  const asks = copy('A1'); is('asks before it replaces', await until(() => document.querySelector('#log .card')), true); press('No'); is('No', [(await asks).written, await cells(window, 'Report', 'A1:D6')], [false, before]);
  is('nothing in the other pane', [other.w.document.querySelectorAll('.card:not([hidden]), .change').length - 1, await cells(other.w, 'Plan 2027', 'B4')], [0, [['=B2+B3']]]);

  // while a table is loading there, reading waits until it is done
  let free2; const done = [], load = other.w.eval('XL').kit.inTurn(() => new Promise(r => { free2 = r; })).then(() => done.push('loaded')), reads = tool('excel_read', { workbook: BUDGET, range: 'A1' }).then(() => done.push('read')); await wait(300); is('waits', done, []); free2(); await reads; is('then reads', done, ['loaded', 'read']);

  // the list
  chip.click(); await wait(50); is('list', [ticks(), document.activeElement === pop().querySelector('input')], [[[BUDGET, true]], true]);
  pop().querySelector('input').click(); is('off', [await until(() => chip.classList.contains('none')), chip.innerText, ticks(), document.activeElement === pop().querySelector('input'), Files.first()], [true, '0', [[BUDGET, false]], true, undefined]);
  is('then it is not read', (await tool('excel_read', { workbook: BUDGET, range: 'A1' })).startsWith(`Error: The user does not let Claude read ${BUDGET}`), true);
  other.wb.name = 'Budget 2027 v2.xlsx'; other.w.eval('Mock').press('workbook'); is('a new name', [await until(() => ticks()[0][0] !== BUDGET), ticks()], [true, [['Budget 2027 v2.xlsx', false]]]);
  pop().querySelector('input').click(); is('on again', [await until(() => !chip.classList.contains('none')), chip.title], [true, 'Claude can also read Budget 2027 v2.xlsx']);
  pop().hidePopover(); await wait(50); is('closed', pop(), null);
  const third = await open('Actuals.xlsx', [['a']]); is('two files', [await until(() => chip.innerText === '2'), chip.title], [true, 'Claude can also read 2 other open workbooks']); chip.click(); await wait(50); is('in order', ticks().map(t => t[0]), ['Actuals.xlsx', 'Budget 2027 v2.xlsx']);
  third.f.remove(); is('one closes while the list is open', [await until(() => chip.innerText === '1'), ticks().length], [true, 1]); pop().hidePopover();

  // Settings
  const tick = async () => { $('btn-settings').click(); await wait(50); [...document.querySelectorAll('#settings .tick')].find(t => t.innerText.includes('other open workbooks')).querySelector('input').click(); Settings.close(); };
  await tick(); is('off in Settings', [await until(() => chip.hidden), (await tool('excel_read', { workbook: 'Budget 2027 v2.xlsx', range: 'A1' })).includes('cannot be read')], [true, true]); await tick(); is('on in Settings', await until(() => !chip.hidden), true);

  // what the chat shows
  busy = true; addStep({ id: 'x1', name: 'excel_read', input: { workbook: BUDGET, sheet: 'Plan 2027', range: 'A1:C4' } }); addStep({ id: 'x2', name: 'excel_copy_from', input: { workbook: BUDGET, range: 'A1:C4', to_cell: 'A1' } }); addText(`It is in \`[${BUDGET}]Plan!C4\`, \`'[${BUDGET}]Plan 2027'!C4\` and \`Report!A1\`.`); await wait(100);
  is('steps', [...document.querySelectorAll('.steps li')].slice(-2).map(l => l.textContent), [`Reading ${BUDGET}, Plan 2027, A1:C4`, `Copying ${BUDGET}, A1:C4`]); is('only cells of this workbook are links', [...log.querySelectorAll('.reply .ref')].map(b => b.innerText), ['Report!A1']); finish();
  other.f.remove(); is('the last one closes', await until(() => chip.hidden), true);
  return bad.length ? bad.join('\n') : `PASS ${count} checks`;
})()
