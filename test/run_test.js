/* On /mock: run several auto tables at once, stop them, and run again. Made-up rows. Returns PASS or the differences. Also runs against a real Databricks. */
(async () => {
  const wait = ms => new Promise(r => setTimeout(r, ms)), bad = [], is = (n, ok, got) => { if (!ok) bad.push(`${n}: ${got}`); };
  while (!window.ready && document.getElementById('chat').hidden && performance.now() < 20000) await wait(200);
  tab('data');
  const items = () => [...document.querySelectorAll('#auto-list .item')], shows = () => items().map(x => x.innerText.replace(/\n+/g, ' / ')), idle = async () => { while (Auto.isRunning()) await wait(20); }, all = $('run-all'), N = [1, 2, 3, 4, 5];
  if (!(await XL.listTables()).some(t => t.name === 'tb1')) for (const n of N) {
    await XL.run('write', { sheet: 'T' + n, cell: 'A1', values: [['month', 'store', 'net_sales'], ["'2026-10", 'x', 1]] });
    await Excel.run(async c => { const s = c.workbook.worksheets.getItem('T' + n), t = s.tables.add(s.getRange('A1:C2'), true); t.name = 'tb' + n; await c.sync(); });
  }
  const dump = n => Excel.run(async c => { const r = c.workbook.worksheets.getItem('T' + n).getUsedRangeOrNullObject(); r.load('values'); await c.sync(); return r.values; }), job = (n, sql) => XL.saveJob({ key: 'k' + n, name: 'Job ' + n, table: 'tb' + n, sql, map: { month: 'month', store: 'store', net_sales: 'net_sales' }, mode: 'key', keys: ['month'], rows: 1, at: 1 });
  const quick = n => `select '2026-11' as month, '0${n}' as store, count(*) as net_sales from range(1000)`, slow = "select '2026-12' as month, 'z' as store, count(*) as net_sales from range(4000000000000)";

  for (const n of N) await job(n, quick(n));
  await Auto.show(); all.click(); await wait(60);
  is('three at a time', shows().filter(x => x.includes('Waiting for Databricks')).length === 3 && all.innerText === 'Stop', shows());
  await idle(); is('all updated', $('toast').innerText === 'Updated 5 tables', $('toast').innerText);
  const rows = await Promise.all(N.map(dump)); is('rows', rows.every((r, i) => JSON.stringify(r.slice(1)) === JSON.stringify([['2026-10', 'x', 1], ['2026-11', '0' + N[i], 1000]])), JSON.stringify(rows));

  for (const n of N) await job(n, n === 1 ? quick(1) : slow);
  await Auto.show(); all.click(); await wait(2500); let t = performance.now(); all.click(); await idle(); const took = Math.round(performance.now() - t);
  is('stop is quick', took < 500, took + ' ms'); await wait(100); is('stopped', shows().filter(x => x.includes('Stopped, the table was left as it was')).length === 3, shows());
  await job(2, quick(2)); await Auto.show(); t = performance.now(); items()[1].querySelector('.top button').click(); await wait(20); await idle(); const next = Math.round(performance.now() - t);
  is('next run soon after a stop', next < 9000 && $('toast').innerText === 'Updated 1 table', `${next} ms, ${$('toast').innerText}`);

  // checking a query does not wait for the query itself; leaving the form ends it
  const open = async () => { await Auto.edit(); const q = document.querySelector('#form .sql'); q.value = slow.replace("'z'", "'0101'"); q.oninput(); return document.querySelector('#form .check'); };
  t = performance.now(); await (await open()).test(); const checked = Math.round(performance.now() - t);
  is('check is quick', checked < 6000 && document.querySelectorAll('#form .map').length === 3 && $('form').dataset.examples === 'loading', `${checked} ms, ${$('form').dataset.examples}`);
  is('examples are announced', document.querySelector('#form .map small').innerText === 'Loading an example…', document.querySelector('#form .map small').innerText);
  t = performance.now(); document.querySelector('#form .data-head button').click(); while ($('form').dataset.examples === 'loading' && performance.now() - t < 5000) await wait(20);
  is('leaving ends the examples', performance.now() - t < 500, Math.round(performance.now() - t) + ' ms');

  // a check that takes long can be cancelled
  const sent = [], real = ws.send.bind(ws); ws.send = m => { sent.push(JSON.parse(m).t); m.includes('"columns"') ? setTimeout(() => real(m), 4500) : real(m); };
  const bar = await open(), p = bar.test(); await wait(3500);
  const c = [...bar.querySelectorAll('button')].find(b => b.innerText === 'Cancel'); is('cancel is offered', !c.hidden, 'hidden'); c.click(); is('cancel is sent', sent.at(-1) === 'stop_check', sent.at(-1));
  await p; ws.send = real; document.querySelector('#form .data-head button').click();
  return bad.length ? bad.join('\n') : `PASS: stop ${took} ms, next run ${next} ms, check ${checked} ms`;
})()
