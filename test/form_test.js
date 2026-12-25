/* On /mock: the Add auto table form, with SELECTs on made-up rows. Checks what the user would read; returns PASS or the differences. Also runs against a real Databricks. */
(async () => {
  const T = "(select '2026-11' as month, '0101' as store, 5 as net_sales)", $q = s => document.querySelector(s), wait = ms => new Promise(r => setTimeout(r, ms));
  while (!window.ready && document.getElementById('chat').hidden && performance.now() < 20000) await wait(200);
  tab('data'); await Auto.edit();
  const txt = s => [...document.querySelectorAll(s)].map(x => x.innerText.replace(/\s+/g, ' ').trim()).join(' | ');
  const KEEP = 'Formulas are kept and copied down: VAT', NOTE = 'What you type there stays with its row, new rows start empty', all = 'All 3 query columns have a place in the table', m3 = 'Month,Store,Net sales';
  // name: [query, what must be on the screen, mapped columns, mode, can save]
  const cases = {
    typo: [`select month\nfrm ${T}`, ['Typing error near “(” (line 2)', "err: frm (select '2026-11' as month, '0101' as store, 5 as net_sales)"]],
    column: [`select month,\n  net_sale\nfrom ${T}`, ['There is no column “net_sale” (line 2)', 'Did you mean one of these? | net_sales', 'err: net_sale']],
    comment: [`-- net sales by store\nselect month,\n  net_sale\nfrom ${T}`, ['There is no column “net_sale” (line 3)', 'err: net_sale']],
    table: ['select *\nfrom sales.orderz', ['Table “sales.orderz” was not found (line 2)', 'err: from sales.orderz']],
    group: [`select month, sum(net_sales) from ${T}`, ['GROUP BY is missing or incomplete']],
    wide: [`select '0101' as STORE_ID, ${Array.from({ length: 63 }, (_, i) => `${i} as c${i}`)}`, ['63 query columns are not in the table', 'STORE_ID → Store', 'Choose from the 63 other columns', KEEP, NOTE], 'Store', 'Replace everything', true],
    write: ['update x set a = 1', ['Only queries that read data can be used here']],
    param: [`select * from ${T} where month = :mth`, ['Parameter “mth” has no value. Fill it in below the query']],
    twice: [`select a.month, b.month from ${T} a join ${T} b on a.month = b.month`, ['Two columns are both named “month”', 'b.month AS month_2']],
    exact: [`select * from ${T}`, [all, KEEP, 'Not filled by the query: Note'], m3, 'Replace the same period', true],
    renamed: [`select month, store as store_id, net_sales as nett_sales, 1 as qty from ${T}`, ['Not in the table, so not loaded: qty.', 'store_id → Store, nett_sales → Net sales'], m3, 'Replace the same period', true],
    nothing: [`select 1 as aaaa, 2 as bbbb from ${T}`, ['No column name in the query matches the table'], '', 'Replace everything', false],
    norows: [`select * from ${T} where month = 'x'`, [all, 'The query works but has no rows for this period.'], m3, 'Replace the same period', true],
    keydiff: [`select '11/2026' as month, 101 as store, net_sales from ${T}`, ['Written differently in the table (2026-10) and in the query (11/2026)', 'The table has text here (0101), the query returns numbers (101).'], m3, 'Replace the same period', true],
    vat: [`select month, store, net_sales, 1.5 as vat from ${T}`, ['Your formula is kept in “VAT”, so vat from the query is not loaded.'], m3, 'Replace the same period', true],
  };
  const bad = [];
  for (const [name, [sql, want, map, mode, ok]] of Object.entries(cases)) {
    const q = $q('#form .sql'); q.value = sql; q.oninput(); await $q('#form .check').test(); while ($q('#form section.after') && $('form').dataset.examples === 'loading') await wait(30);
    const page = [txt('#form .problem > b, #form .problem > span, #form .problem .code'), 'err: ' + txt('.sqlbox .err'), txt('#form .hint > span, #form .good'), txt('#form section.after small:not([hidden]), #form .fold > summary')].join(' || ');
    for (const w of want) if (!page.includes(w)) bad.push(`${name}: no “${w}” in: ${page.slice(0, 400)}`);
    if (map === undefined) { if ($q('#form section.after')) bad.push(name + ': went on although the query is wrong'); continue; }
    const got = [[...document.querySelectorAll('#form .map select')].map(s => s.value).filter(Boolean).join(), $q('#form .opt[aria-pressed=true]').firstChild.textContent, ![...document.querySelectorAll('#form .btn.main')].at(-1).disabled];
    if (JSON.stringify(got) !== JSON.stringify([map, mode, ok])) bad.push(`${name}: ${JSON.stringify(got)}, expected ${JSON.stringify([map, mode, ok])}`);
  }
  $('form').hidden = true;
  return bad.length ? bad.join('\n') : `PASS ${Object.keys(cases).length} queries`;
})()
