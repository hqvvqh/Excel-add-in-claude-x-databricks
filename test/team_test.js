/* On /mock: several people work in one file. A colleague changes the setup in the workbook while this pane is open, and the pane is not told. Returns PASS or the differences. */
(async () => {
  const wait = ms => new Promise(r => setTimeout(r, ms)), bad = []; let count = 0;
  const is = (what, got, want) => { count++; if (JSON.stringify(got) !== JSON.stringify(want)) bad.push(`${what}: ${JSON.stringify(got)}, expected ${JSON.stringify(want)}`); };
  const N = [1, 2, 3, 4, 5], list = () => [...document.querySelectorAll('#auto-list .item')], press = (n, label) => [...list()[n - 1].querySelectorAll('button')].find(b => b.innerText === label).click(), idle = async () => { await wait(50); while (Auto.isRunning()) await wait(20); await wait(50); };
  const sql = n => `select substr(:from_date, 1, 7) as month, '0${n}' as store, count(*) as net_sales from range(10) where :to_date is not null`;
  const inFile = edit => Excel.run(async c => { const x = c.workbook.ask('setup.get'); await c.sync(); const s = JSON.parse(x.value); if (edit) { edit(s); c.workbook.do('setup.set', JSON.stringify(s)); await c.sync(); } return s; });
  const month = m => s => { for (const p of s.params) p.value = p.name === 'from_date' ? `2026-${m}-01` : `2026-${m}-28`; }, months = async () => (await inFile()).params.map(p => p.value.slice(5, 7)).join();
  const rows = n => Excel.run(async c => { const r = c.workbook.worksheets.getItem('T' + n).getUsedRangeOrNullObject(); r.load('values'); await c.sync(); return r.values.slice(1).map(r => r[0]); });
  for (const n of N) {
    await XL.run('write', { sheet: 'T' + n, cell: 'A1', values: [['month', 'store', 'net_sales'], ["'2026-10", 'x', 1]] });
    await Excel.run(async c => { const s = c.workbook.worksheets.getItem('T' + n), t = s.tables.add(s.getRange('A1:C2'), true); t.name = 'tb' + n; });
    await XL.saveJob({ key: 'k' + n, name: 'Job ' + n, table: 'tb' + n, sql: sql(n), map: { month: 'month', store: 'store', net_sales: 'net_sales' }, mode: 'replace', keys: [], at: 1, rows: 1 });
  }
  await inFile(month('11')); await XL.readSetup(); tab('data'); await wait(200);

  // who ran it last
  press(1, 'Run'); await idle(); is('who ran it', /^1 rows, last run .+ by Lan Nguyen$/.test(list()[0].querySelector('small').innerText), true);

  // what they change shows after a click in the workbook, and also what they ran
  await inFile(s => { s.jobs[1].name = 'Their name'; Object.assign(s.jobs[0], { by: 'Minh Tran' }); }); Mock.press('selection'); await wait(400);
  is('the list follows', [list()[1].querySelector('b').innerText, list()[0].querySelector('small').innerText.split(' by ')[1]], ['Their name', 'Minh Tran']);

  // Run never uses a period that the user did not see
  await inFile(month('02')); $('run-all').click(); await idle();
  is('not run', [$('toast').innerText, await rows(2), $('auto-top').innerText.includes('01/02/2026')], ['Someone else changed the auto tables just now. Check them, then run again', ['2026-10'], true]);
  $('run-all').click(); await idle(); is('then it runs', [$('toast').innerText, await rows(2)], ['Updated 5 tables', ['2026-02']]);

  // the period changes while the tables run: all of them get the one that the user saw, and the change stays
  const real = ws.send.bind(ws), sent = []; ws.send = m => { const x = JSON.parse(m); if (x.op === 'run' && sent.push(x.used[0].value) === 1) inFile(s => { month('03')(s); s.jobs[4].name = 'Late'; }); real(m); };
  $('run-all').click(); await idle(); ws.send = real;
  is('one period for all', [sent, [...new Set((await Promise.all(N.map(rows))).flat())]], [N.map(() => '2026-02-01'), ['2026-02']]);
  is('their change stays', [await months(), (await inFile()).jobs[4].name, $('auto-top').innerText.includes('01/03/2026')], ['03,03', 'Late', true]);

  // Edit: starts from what is in the file now, leaves their period alone, and does not replace their query unasked
  const form = $('form'), save = async () => { [...form.querySelectorAll('button')].find(b => b.innerText === 'Save only').click(); await wait(300); }, query = async () => (await inFile()).jobs[2].sql;
  await inFile(s => { s.jobs[2].sql += ' -- theirs'; }); press(3, 'Edit'); await wait(200); is('Edit has their query', form.querySelector('.sql').value, sql(3) + ' -- theirs');
  await inFile(s => { month('04')(s); s.jobs[2].sql += ' 2'; }); const q = form.querySelector('.sql'); q.value = sql(3) + ' -- mine'; q.oninput(); await form.querySelector('.check').test(); is('their period stays', await months(), '04,04');
  await save(); is('asks before it replaces', [form.hidden, form.querySelector('.problem b')?.innerText.split('. ')[0], await query()], [false, 'Someone else changed this auto table while this screen was open', sql(3) + ' -- theirs 2']);
  await save(); is('the second time it saves', [form.hidden, await query(), (await inFile()).jobs[2].by], [true, sql(3) + ' -- mine', 'Lan Nguyen']);
  await inFile(s => { s.jobs = s.jobs.filter(j => j.key !== 'k4'); }); press(4, 'Edit'); await wait(300); is('Edit of one that they unlinked', [form.hidden, $('toast').innerText, list().length], [true, 'Someone else unlinked this auto table', 4]);
  return bad.length ? bad.join('\n') : `PASS ${count} checks`;
})()
