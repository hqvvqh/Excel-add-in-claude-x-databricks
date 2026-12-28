/* The report with a column for each month, for the pictures and films of auto ranges: a made-up sheet, filled by the made-up Databricks */
const SQL = `SELECT substr(order_date, 1, 7) AS month,
  region, category,
  round(SUM(net_sales) / 1000, 1) AS net_sales
FROM main.sales.orders
WHERE order_date BETWEEN :from_date AND :to_date
  AND region <> 'Centre'
GROUP BY 1, 2, 3`;
const NAME = 'Net sales by region', REF = 'Monthly!A4:E13', TOP = 4;

/* In the page. until: the last month that is in the sheet. ask: leave the card open that saves the setup */
const add = async ({ sql, name, ref, months, period, ask }) => {
  const days = m => [`${m}-01`, new Date(Date.UTC(+m.slice(0, 4), +m.slice(5), 0)).toISOString().slice(0, 10)], used = m => ['from_date', 'to_date'].map((n, i) => ({ name: n, type: 'date', value: days(m)[i] }));
  const got = Object.fromEntries(await Promise.all(months.map(async m => [m, await call('examples', { sql, params: used(m), many: true })]))), regions = ['North', 'South'], items = ['Chairs', 'Desks', 'Lamps'];
  const s = { name: 'Monthly', cells: new Map(), charts: [], visibility: 'Visible', locked: false }; Mock.wb.sheets.push(s);
  const last = 'ABCDEFG'[months.length], value = (m, r, i) => got[m].find(x => x[1] === r && x[2] === i)[3], rows = [["'Month", ...months.map(m => "'" + m), 'Total']];
  for (const r of regions) { const at = 5 + rows.length - 1; rows.push([r, ...months.map((m, k) => `=SUM(${'BCDEFG'[k]}${at + 1}:${'BCDEFG'[k]}${at + 3})`), null], ...items.map(i => [i, ...months.map(m => value(m, r, i)), null])); }
  rows.push(['Total', ...months.map((m, k) => `=${'BCDEFG'[k]}5+${'BCDEFG'[k]}9`), null]); rows.forEach((r, i) => { if (i) r[r.length - 1] = `=SUM(B${4 + i}:${last}${4 + i})`; });
  [['Net sales by month, in thousands'], [], [], ...rows].forEach((r, i) => r.forEach((x, j) => s.cells.set(i * 20000 + j, { x, nf: i > 3 && j ? '#,##0.0' : 'General' })));
  const id = 900 + XL.store().jobs.length, m = months.at(-1);
  await XL.run('load_start', { load: id, job: { name, sql, kind: 'months', ref, cols: { month: 'month', group: 'region', name: 'category', value: 'net_sales' } }, used: used(m), columns: ['month', 'region', 'category', 'net_sales'], kinds: ['text', 'text', 'text', 'number'], by: 'Lan Nguyen' });
  await XL.run('load_rows', { load: id, rows: got[m] }); const saved = XL.run('range_save', { loads: [id] }); if (ask) return;
  await until(() => document.querySelector('.card .btn.main')); [...document.querySelectorAll('.card .btn.main')].at(-1).click(); await saved; clearLog();
  const a = Date.parse(period.at + 'T08:04:00Z'), job = XL.store().jobs.at(-1); await XL.saveJob({ key: job.key, at: a, rows: 6, used: used(m), by: 'Lan Nguyen' });
};
/* In the page: what the sheet holds now */
const look = () => Excel.run(async c => { const r = c.workbook.worksheets.getItem('Monthly').getRange('A1:H14'); r.load('values,formulas'); await c.sync(); return { values: r.values, formulas: r.formulas }; });
/* For sheet() in windows.js. fresh: a month whose column is new */
const cells = (values, fresh) => {
  const out = { A1: [values[0][0], 'title'] }, head = values[TOP - 1], total = head.indexOf('Total');
  values.slice(TOP - 1).forEach((r, i) => { if (r[0] === '') return; const bold = i && (/^(North|South|Total)$/.test(r[0])); r.slice(0, total + 1).forEach((v, j) => {
    out['ABCDEFGH'[j] + (TOP + i)] = [typeof v === 'number' ? v.toLocaleString('en-US', { minimumFractionDigits: 1, maximumFractionDigits: 1 }) : j || bold || !i ? v : '\u00a0\u00a0' + v, [i ? r[0] === 'Total' ? 'sum' : bold ? 'band' : '' : 'h', j ? 'n' : '', bold ? 'b' : '', i && fresh && head[j] === fresh ? 'new' : ''].join(' ')]; }); });
  return out;
};
module.exports = { SQL, NAME, REF, TOP, add, look, cells };
