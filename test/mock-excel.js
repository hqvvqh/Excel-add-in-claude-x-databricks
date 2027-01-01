/* Stand-in for the add-in in tests: a small workbook in memory that carries out the steps of pane/bridge.js, as addin/Steps.cs does in Excel.
   It does not prove that real Excel behaves the same. */
const Mock = (() => {
  const wb = { name: 'Sales pack Nov-26.xlsx', sheets: [], tables: [], names: [], active: null, sel: null, setup: null, calc: 'Automatic', locked: false, behind: false };
  const err = (code, text) => Object.assign(new Error(text), { code });
  const addSheet = name => { const s = { name, cells: new Map(), charts: [], visibility: 'Visible', locked: false }; wb.sheets.push(s); return s; };
  const k = (r, c) => r * 20000 + c, at = key => [Math.floor(key / 20000), key % 20000];
  const cell = (s, r, c) => s.cells.get(k(r, c)) || { x: '', nf: 'General' };
  const colNo = t => [...t].reduce((a, ch) => a * 26 + ch.charCodeAt(0) - 64, 0) - 1;
  const colName = i => { let s = ''; for (i++; i; i = Math.floor((i - 1) / 26)) s = String.fromCharCode(65 + (i - 1) % 26) + s; return s; };
  function parse(a) {
    const m = a.replace(/\$/g, '').match(/^([A-Z]+)?(\d+)?(?::([A-Z]+)?(\d+)?)?$/i); if (!m || !(m[1] || m[2])) throw err('InvalidArgument', `“${a}” is not a range of cells`);
    const c = m[1] ? colNo(m[1].toUpperCase()) : 0, r = m[2] ? m[2] - 1 : 0, two = a.includes(':');
    return { r, c, nr: (m[4] ? m[4] - 1 : m[2] && !two ? r : 9999) - r + 1, nc: (m[3] ? colNo(m[3].toUpperCase()) : m[1] && !two ? c : 199) - c + 1 };
  }
  const isF = x => typeof x === 'string' && x[0] === '=';
  function value(s, r, c, depth = 0) {
    const { x } = cell(s, r, c); if (!isF(x)) return typeof x === 'string' && x[0] === "'" ? x.slice(1) : x;
    if (depth > 20) return '#REF!';
    try {
      const there = {}, own = x.slice(1).replace(/"[^"]*"/g, m => m).replace(/(?:'([^']+)'|([A-Za-z_]\w*))!/g, (_, a, b) => { const i = Object.keys(there).length; there[i] = find(wb.sheets, a || b); return `\u0002${i}\u0003`; }).replace(/\$/g, '');
      const REF = '(?:\\u0002(\\d)\\u0003)?([A-Z]+\\d+)', on = i => i === undefined ? s : there[i], get = (i, a) => { const p = parse(a); return value(on(i), p.r, p.c, depth + 1); }, alone = own.match(new RegExp(`^${REF}$`)); if (alone) return get(alone[1], alone[2]);
      const later = own.match(/^EDATE\(([A-Z]+\d+),(-?\d+)\)$/); if (later) { const p = parse(later[1]), d = new Date((value(s, p.r, p.c, depth + 1) - 25569) * 864e5); return Date.UTC(d.getUTCFullYear(), d.getUTCMonth() + +later[2], d.getUTCDate()) / 864e5 + 25569; }
      let e = own.replace(new RegExp(`SUM\\(((?:${REF}(?::[A-Z]+\\d+)?,?)+)\\)`, 'g'), (_, all) => { let t = 0; for (const [, i, a, b] of all.matchAll(new RegExp(`${REF}(?::([A-Z]+\\d+))?`, 'g'))) { const p = parse(b ? a + ':' + b : a); for (let y = 0; y < p.nr; y++) for (let z = 0; z < p.nc; z++) t += Number(value(on(i), p.r + y, p.c + z, depth + 1)) || 0; } return t; });
      e = e.replace(new RegExp(REF, 'g'), (_, i, a) => Number(get(i, a)) || 0);
      const v = Function(`return (${e})`)(); return Number.isFinite(v) ? v : '#DIV/0!';
    } catch { return '#NAME?'; }
  }
  const toR1C1 = (f, r, c) => isF(f) ? f.replace(/(\$?)\b([A-Z]{1,3})(\$?)(\d+)\b(?!\()/g, (_, x, a, y, b) => (y ? `R${b}` : `R[${b - 1 - r}]`) + (x ? `C${colNo(a) + 1}` : `C[${colNo(a) - c}]`)) : f;
  const fromR1C1 = (f, r, c) => isF(f) ? f.replace(/R(?:\[(-?\d+)\]|(\d+))C(?:\[(-?\d+)\]|(\d+))/g, (_, a, y, b, x) => (x ? '$' + colName(x - 1) : colName(c + +b)) + (y ? '$' + y : r + +a + 1)) : f;
  const put = (s, r, c, o) => { const n = { ...cell(s, r, c), ...o }; n.x === '' && n.nf === 'General' && !n.looks ? s.cells.delete(k(r, c)) : s.cells.set(k(r, c), n); };
  const store = (s, r, c, v) => {
    if (v === null) return;
    if (typeof v === 'string' && cell(s, r, c).nf !== '@' && v !== '' && v[0] !== "'" && !isNaN(v)) v = Number(v);  // Excel turns "0123" into 123
    put(s, r, c, { x: v });
  };
  const inside = (b, r, c) => r >= b.r && r < b.r + b.nr && c >= b.c && c < b.c + b.nc, meet = (a, b) => a.s === b.s && a.r < b.r + b.nr && b.r < a.r + a.nr && a.c < b.c + b.nc && b.c < a.c + a.nc;
  function used(s, box) {
    let a = 1e9, b = 1e9, y = -1, x = -1;
    for (const [key, v] of s.cells) { const [r, c] = at(key); if (v.x === '' || box && !inside(box, r, c)) continue; a = Math.min(a, r); y = Math.max(y, r); b = Math.min(b, c); x = Math.max(x, c); }
    return y < 0 ? null : { s, r: a, c: b, nr: y - a + 1, nc: x - b + 1 };
  }
  const quote = n => /^\w+$/.test(n) ? n : `'${n}'`;
  const addr = p => `${quote(p.s.name)}!${colName(p.c)}${p.r + 1}` + (p.nr * p.nc > 1 ? `:${colName(p.c + p.nc - 1)}${p.r + p.nr}` : '');
  const grid = (p, f) => Array.from({ length: p.nr }, (_, i) => Array.from({ length: p.nc }, (_, j) => f(p.s, p.r + i, p.c + j)));
  const each = (p, f) => { for (let i = 0; i < p.nr; i++) for (let j = 0; j < p.nc; j++) f(p.r + i, p.c + j, i, j); };
  const part = (o, r, c, nr, nc) => { if (nr < 1 || nc < 1) throw err('InvalidArgument', 'The range has no cells'); return { s: o.s, r: o.r + r, c: o.c + c, nr, nc }; };
  const find = (list, name, orNull) => list.find(x => x.name.toLowerCase() === String(name).toLowerCase()) || (orNull ? null : (() => { throw err('ItemNotFound', `There is no “${name}”`); })());
  const free = s => { if (s.locked) throw err('AccessDenied', 'The sheet is protected'); };

  /* Formulas on a sheet whose cells moved: to(row, column, last) says where a cell is now. last: the end of a range, of which a part may be gone. A range stays as it is when only a part of its width moves (among) */
  const follow = (s, among, to) => {
    const ref = (was, r, c) => { const [, x, , y] = was.match(/(\$?)([A-Z]+)(\$?)(\d+)/); return x + colName(c) + y + (r + 1); }, read = a => { const p = parse(a); return [p.r, p.c]; };
    const go = (f, home) => f.replace(/((?:'[^']+'|(?<![\w'.])[A-Za-z_]\w*)!)?(?<![\w'.$])(\$?[A-Z]{1,3}\$?\d+)(?::(\$?[A-Z]{1,3}\$?\d+))?(?![\w(])/g, (was, on, a, b) => {
      if ((on ? on.slice(0, -1).replace(/'/g, '') : home) !== s.name || b && !(among(...read(a)) && among(...read(b)))) return was;
      const x = to(...read(a), false), y = b && to(...read(b), true);
      return (x && on || '') + (!x || b && (!y || y[0] < x[0] || y[1] < x[1]) || !b && !to(...read(a), true) ? '#REF!' : ref(a, ...x) + (b ? ':' + ref(b, ...y) : ''));
    });
    for (const h of wb.sheets) for (const [key, v] of [...h.cells]) if (isF(v.x)) { const x = go(v.x, h.name); if (x !== v.x) h.cells.set(key, { ...v, x }); }
    for (const n of wb.names) n.formula = go(n.formula, '');
  };
  /* Put n rows or columns of cells in at a range (across: columns), or take them out when n is below 0. The rest moves */
  const shift = (o, across, n) => {
    free(o.s);
    const s = o.s, from = across ? o.c : o.r, low = across ? o.r : o.c, high = low + (across ? o.nr : o.nc), [start, size, side, wide] = across ? ['c', 'nc', 'r', 'nr'] : ['r', 'nr', 'c', 'nc'];
    const hit = t => t.s === s && t[start] + t[size] > from && t[side] < high && t[side] + t[wide] > low;
    if (wb.tables.some(t => hit(t) && (t[side] < low || t[side] + t[wide] > high))) throw err('InsertDeleteConflict', "This won't work because it would move cells in a table on your worksheet.");
    const moved = (r, c) => { const [m, x] = across ? [c, r] : [r, c]; return x >= low && x < high && m >= from; }, gone = (r, c) => n < 0 && (across ? c : r) < from - n;
    follow(s, (r, c) => across ? r >= low && r < high : c >= low && c < high, (r, c, last) => !moved(r, c) ? [r, c] : gone(r, c) ? (across ? [r, last ? from - 1 : from] : [last ? from - 1 : from, c]) : across ? [r, c + n] : [r + n, c]);
    const all = [...s.cells].filter(([key]) => moved(...at(key)));
    for (const [key] of all) s.cells.delete(key);
    for (const [key, v] of all) { const [r, c] = at(key); if (!gone(r, c)) s.cells.set(across ? k(r, c + n) : k(r + n, c), v); }
    if (n > 0 && from) for (const [key, v] of [...s.cells]) { const [r, c] = at(key), m = across ? c : r, x = across ? r : c; if (m === from - 1 && x >= low && x < high) for (let i = 0; i < n; i++) put(s, across ? r : from + i, across ? from + i : c, { nf: v.nf, looks: v.looks }); }
    for (const t of wb.tables.filter(hit)) {
      if (n > 0) t[t[start] >= from ? start : size] += n;
      else { const end = t[start] + t[size]; t[size] -= Math.max(0, Math.min(end, from - n) - Math.max(t[start], from)); if (t[start] > from) t[start] -= Math.min(-n, t[start] - from); }
    }
  };

  /* what can be read */
  const book = { name: () => wb.name, protected: () => wb.locked, calculationMode: () => wb.calc };
  const sheet = { name: s => s.name, visibility: s => s.visibility, protected: s => s.locked, position: s => wb.sheets.indexOf(s) + 1, tabColor: s => s.tabColor ?? 'none', gridlines: s => s.gridlines ?? true, filter: () => null, isFiltered: s => !!s.filtered, circular: () => null };
  const range = { address: addr, rowIndex: o => o.r, columnIndex: o => o.c, rowCount: o => o.nr, columnCount: o => o.nc, cellCount: o => o.nr * o.nc, columnWidth: () => 12,
    values: o => grid(o, value), text: o => grid(o, (...a) => { const v = value(...a); return typeof v === 'number' ? v.toLocaleString('en-US') : String(v); }),
    formulas: o => grid(o, (...a) => isF(cell(...a).x) ? cell(...a).x : value(...a)), formulasR1C1: o => grid(o, (s, r, c) => isF(cell(s, r, c).x) ? toR1C1(cell(s, r, c).x, r, c) : value(s, r, c)), numberFormat: o => grid(o, (...a) => cell(...a).nf) };
  const table = { name: t => t.name, mark: t => t.mark ?? null, style: t => t.style ?? 'TableStyleMedium2', showHeaders: () => true, showTotals: () => false, isDataFiltered: () => false, criteria: () => [] };
  const PLAIN = { bold: false, italic: false, underline: false, strike: false, rowHidden: false, columnHidden: false, rowHeight: 15 };  // of a cell that nobody touched
  const list = (items, names, get) => items.map(x => [newId(x), ...names.map(n => get[n](x))]);
  let newId;

  /* A made-up PowerPoint. open: the presentations, the first is in front */
  const ppt = { open: [], pasted: null, linked: true, last: 256 };
  const deck = name => name === null ? ppt.open[0] : find(ppt.open, name);

  const STEPS = {
    goal: (o, target, id) => {  // Goal Seek: along the line through the last two tries
      const i = made(id), was = cell(i.s, i.r, i.c).x, f = x => { put(i.s, i.r, i.c, { x }); return value(o.s, o.r, o.c); };
      let a = Number(was) || 0, b = a ? a * 1.01 : 1, fa = f(a), fb = f(b);
      for (let n = 0; n < 100 && fb !== target && fb !== fa; n++) [a, b, fa] = [b, b - (fb - target) * (b - a) / (fb - fa), fb], fb = f(b);
      put(i.s, i.r, i.c, { x: was }); return [b, typeof fb === 'number' ? fb : null];
    },
    evaluate: (s, list, most) => list.map(f => {  // only what value() knows, and COUNT
      const bad = f.replace(/"[^"]*"/g, '').match(/([A-Z.]+)\(/gi)?.find(x => !/^(SUM|COUNT|EDATE)\($/i.test(x)); if (bad) return `${bad.slice(0, -1)} is not a function that can be calculated here`;
      const only = f.replace(/^=/, '').match(/^(COUNT\()?([A-Z]+\d+(?::[A-Z]+\d+)?)\)?$/), o = only && { s, ...parse(only[2]) }, all = o && grid(o, value);
      if (only?.[1]) return [1, 1, [[all.flat().filter(v => typeof v === 'number').length]]];
      if (all) return [o.nr, o.nc, all.slice(0, Math.max(1, Math.floor(most / o.nc)))];
      const key = k(9999, 199); s.cells.set(key, { x: '=' + f.replace(/^=/, ''), nf: 'General' }); try { return [1, 1, [[value(s, 9999, 199)]]]; } finally { s.cells.delete(key); }
    }),
    formulas: (o, most) => {
      const done = [], numbers = new Map(); let above = new Map();
      const box = used(o.s, o); if (!box) return done;
      for (let i = box.r; i < box.r + box.nr; i++) {
        const here = new Map(), f = j => { const x = cell(o.s, i, j).x; return isF(x) ? toR1C1(x, i, j) : null; };
        for (let j = box.c; j < box.c + box.nc; j++) {
          const t = f(j), from = j; if (!t) continue;
          while (j + 1 < box.c + box.nc && f(j + 1) === t) j++;
          const key = `${from}:${j}:${t}`; let b = above.get(key);
          if (b) b[2]++; else { if (done.length === most) return [...done, null]; if (!numbers.has(t)) numbers.set(t, numbers.size + 1); done.push(b = [i, from, 1, j - from + 1, cell(o.s, i, from).x, numbers.get(t)]); }
          here.set(key, b);
        }
        above = here;
      }
      return done;
    },
    try: (_, inputs, cases, results) => {
      const I = inputs.map(made), was = I.map(i => cell(i.s, i.r, i.c).x);
      try { return cases.map(c => { I.forEach((i, n) => put(i.s, i.r, i.c, { x: c[n] ?? was[n] })); return results.map(made).map(o => value(o.s, o.r, o.c)); }); } finally { I.forEach((i, n) => put(i.s, i.r, i.c, { x: was[n] })); }
    },
    'data.table': (o, row, column) => {  // here the results stay as they are; in Excel they follow the model
      const R = row && made(row), C = column && made(column), v = grid(o, value), two = R && C;
      each(part(o, 1, 1, o.nr - 1, o.nc - 1), (r, c, i, j) => {
        const set = [...(R ? [[R, v[0][j + 1]]] : []), ...(C ? [[C, v[i + 1][0]]] : [])], was = set.map(([x]) => cell(x.s, x.r, x.c).x); set.forEach(([x, y]) => put(x.s, x.r, x.c, { x: y }));
        const out = two ? value(o.s, o.r, o.c) : R ? value(o.s, r, o.c) : value(o.s, o.r, c); set.forEach(([x], n) => put(x.s, x.r, x.c, { x: was[n] })); v[i + 1][j + 1] = out;
      });
      each(part(o, 1, 1, o.nr - 1, o.nc - 1), (r, c, i, j) => put(o.s, r, c, { x: v[i + 1][j + 1] }));
    },
    scenarios: s => s.scenarios || [], 'scenario.add': (s, name, cells, values, comment) => { s.scenarios ||= []; if (s.scenarios.some(x => x.name === name)) throw err('InvalidArgument', `Excel does not accept the scenario “${name}”`); s.scenarios.push({ name, cells, values, comment }); },
    'scenario.show': (s, name) => { const x = find(s.scenarios || [], name), at = x.cells.split(',').flatMap(a => { const p = { s, ...parse(a) }, all = []; each(p, (r, c) => all.push([r, c])); return all; }); at.forEach(([r, c], i) => store(s, r, c, x.values[i])); },
    'scenario.delete': (s, name) => { const x = find(s.scenarios || [], name); s.scenarios = s.scenarios.filter(y => y !== x); },
    'slides.get': () => ppt.open.map(d => ({ name: d.name, titles: d.slides.map(s => s.title) })),
    'slides.add': (_, want, id) => {
      const item = id ? made(id) : null, d = want.fresh || !ppt.open.length && !want.file ? (ppt.open.unshift({ name: `Presentation${ppt.open.length + 1}`, slides: [] }), ppt.open[0]) : deck(want.file);
      if (want.slide && !d.slides[want.slide - 1]) throw err('ItemNotFound', `There is no slide ${want.slide} in ${d.name}. It has ${d.slides.length}`);
      const as = !item ? undefined : want.as || (item.nr ? item.nr > 15 || item.nc > 8 ? 'picture' : 'table' : ppt.linked ? 'chart' : 'picture'), shapes = [...(want.text.length ? ['Text'] : []), ...(as ? [as] : [])];
      const s = want.slide ? d.slides[want.slide - 1] : { id: ++ppt.last, title: want.title, shapes: [] }; if (!want.slide) d.slides.push(s);
      s.shapes.push(...shapes); return { file: d.name, slide: d.slides.indexOf(s) + 1, id: s.id, shapes: want.slide ? shapes : null, as };
    },
    'slides.picture': (_, file, n) => { if (!deck(file)?.slides[n - 1]) throw err('ItemNotFound', 'There is no such slide'); return 'iVBORw0KGgo='; },
    'slides.remove': (_, file, id, shapes) => {
      const d = deck(file), s = d.slides.find(x => x.id === id); if (!s) throw err('ItemNotFound', 'This slide is not there any more');
      if (shapes) s.shapes = s.shapes.filter(x => !shapes.includes(x)); else d.slides = d.slides.filter(x => x !== s);
    },
    'book.get': (_, ...p) => p.map(n => book[n]()), 'book.calculation': (_, v) => { wb.calc = v; },
    sheets: (_, ...p) => list(wb.sheets, p, sheet), sheet: (_, n, orNull) => n === null ? wb.active : typeof n === 'number' ? wb.sheets[n - 1] : find(wb.sheets, n, orNull),
    'sheet.add': (_, n) => { if (wb.locked) throw err('AccessDenied', 'The workbook is protected'); return addSheet(n); },
    tables: (o, ...p) => list(wb.tables.filter(t => !o || (o.cells ? t.s === o : meet(t, o))), p, table), table: (_, n, orNull) => find(wb.tables, n, orNull),
    pivots: () => [], pivot: () => null, shapes: () => [], notes: () => [], links: () => [], rules: () => [], 'validation.get': () => null, unmerge() {},  // none of these in the stand-in
    names: (_, ...p) => list(wb.names, p, { name: n => n.name, formula: n => n.formula, visible: () => true }), 'name.set': (_, name, formula) => { STEPS['name.delete'](_, name); wb.names.push({ name, formula }); }, 'name.delete': (_, name) => { wb.names = wb.names.filter(n => n.name !== name); }, 'chart.active': () => null, selection: () => wb.sel, 'cell.active': () => part(wb.sel, 0, 0, 1, 1), 'setup.get': () => wb.setup, 'setup.set': (_, s) => { wb.setup = s; },
    'sheet.get': (s, ...p) => p.map(n => sheet[n](s)),
    'sheet.set': (s, p, v) => {
      if (p === 'name') { const was = new RegExp(`(?<![\\w'])(?:'${s.name}'|${s.name})!`, 'g'), now = quote(v) + '!'; for (const h of wb.sheets) for (const [key, c] of h.cells) if (isF(c.x)) h.cells.set(key, { ...c, x: c.x.replace(was, now) }); for (const n of wb.names) n.formula = n.formula.replace(was, now); }
      if (p === 'position') { wb.sheets = wb.sheets.filter(x => x !== s); wb.sheets.splice(v - 1, 0, s); } else s[p] = p === 'tabColor' && v !== 'none' ? parseInt(v.slice(5) + v.slice(3, 5) + v.slice(1, 3), 16) : v; },
    'sheet.copy': (s, name) => { const n = addSheet(name); n.cells = new Map(s.cells); STEPS['sheet.set'](n, 'position', wb.sheets.indexOf(s) + 2); for (const t of wb.tables.filter(t => t.s === s)) STEPS['table.add'](n, addr(t).split('!')[1]); return n; },
    'sheets.from': (_, from, names) => {  // Mock.others: what the tests say that Excel found there, by file name
      const file = from.split(/[\\/]/).pop(), b = Mock.others?.[file]; if (!b) throw err('NoFile', `No open workbook has the name “${from}”`);
      if (!names) return { sheets: b.sheets.map(s => ({ name: s.name, visibility: s.visibility || 'Visible', used: 'A1' })) };
      const gone = names.find(n => !find(b.sheets, n, true)); if (gone) throw err('NoSheet', `${file} has no sheet named “${gone}”. It has: ${b.sheets.map(s => s.name).join(', ')}`);
      const sheets = b.sheets.filter(s => names.includes(s.name)).map(s => {
        let name = s.name, i = 2; while (find(wb.sheets, name, true)) name = `${s.name} (${i++})`;
        const n = addSheet(name); n.visibility = s.visibility || 'Visible'; s.rows.forEach((row, r) => row.forEach((v, c) => store(n, r, c, v))); return { from: s.name, name };
      });
      for (const n of b.names || []) wb.names.push({ name: n, formula: '=1' });
      return { sheets, file, names: b.names || [], renamed: b.renamed || [], still: b.still || null, macros: !!b.macros, rules: b.rules || 0, checks: b.checks || 0 };
    },
    range: (s, a) => ({ s, ...(a ? parse(a) : { r: 0, c: 0, nr: 10000, nc: 200 }) }), 'range.at': (s, r, c, nr, nc) => part({ s, r: 0, c: 0 }, r, c, nr, nc),
    used: s => used(s) || { s, r: 0, c: 0, nr: 1, nc: 1 }, filled: o => o.cells ? used(o) : used(o.s, o),
    find: (s, text) => { const n = text.toLowerCase(); return found(s, (v, x) => String(v).toLowerCase().includes(n) || String(x).toLowerCase().includes(n)); },
    errors: (s, kind) => found(s, (v, x) => typeof v === 'string' && v[0] === '#' && isF(x) === (kind === 'Formulas')), merged: o => { const all = (o.s.merged || []).map(a => parse(a)).filter(m => m.r < o.r + o.nr && o.r < m.r + m.nr && m.c < o.c + o.nc && o.c < m.c + m.nc); return all.length ? { count: all.length, areas: all.map(m => [m.r, m.c, m.nr, m.nc]) } : null; },
    charts: (s, ...p) => list(s.charts, p, { name: c => c.name }), chart: (s, n, orNull) => find(s.charts, n, orNull), 'chart.add': (s, type, src) => { const c = { s, name: '', type, series: Array.from({ length: made(src).nc - 1 }, (_, i) => ({ name: 'S' + i })) }; s.charts.push(c); return c; },
    'table.add': (s, r) => { if (!s) throw err('GeneralException', 'A table is added to a sheet'); const o = typeof r === 'string' ? { s, ...parse(r) } : made(r), names = new Set(wb.tables.map(t => t.name)); let i = 1; while (names.has('Table' + i)) i++; const t = { ...o, name: 'Table' + i }; wb.tables.push(t); return t; },
    freeze() {}, activate: s => { if (wb.behind) throw err('InactiveWorkbook', 'Another workbook is in front'); wb.active = s; }, protect: s => { s.locked = true; }, unprotect: s => { s.locked = false; },
    'sheet.delete': s => { follow(s, () => true, () => null); wb.sheets = wb.sheets.filter(x => x !== s); wb.tables = wb.tables.filter(t => t.s !== s); if (wb.active === s) wb.active = wb.sheets[0]; },
    'range.get': (o, ...p) => p.map(n => range[n](o)),
    'range.set': (o, p, v) => {
      free(o.s);
      if (Array.isArray(v) && (v.length !== o.nr || v.some(r => r.length !== o.nc))) throw err('InvalidArgument', 'The number of rows or columns does not match the range');
      each(o, (r, c, i, j) => { const x = Array.isArray(v) ? v[i][j] : v; store(o.s, r, c, p === 'formulasR1C1' ? fromR1C1(x, r, c) : x); });
    },
    'range.look': (o, name, v) => { free(o.s); if (name === 'columnWidth') return; if (o.nr > 5000) o = { ...o, nr: 50 }; each(o, (r, c) => put(o.s, r, c, name === 'numberFormat' ? { nf: v } : { looks: { ...cell(o.s, r, c).looks, [name]: v } })); },
    border: o => free(o.s), autofit() {}, merge() {},
    'looks.get': (o, ...names) => Object.fromEntries(names.map(n => { const all = []; each(o, (r, c, i, j) => all.push([i, j, 1, 1, n === 'numberFormat' ? cell(o.s, r, c).nf : cell(o.s, r, c)?.looks?.[n] ?? PLAIN[n] ?? null])); return [n, all.every(b => b[4] === all[0][4]) ? [[0, 0, o.nr, o.nc, all[0][4]]] : all]; })),
    'looks.set': (o, looks) => { for (const [n, all] of Object.entries(looks)) for (const [i, j, nr, nc, v] of all) STEPS['range.look'](part(o, i, j, nr, nc), n, v); },
    cell: (o, r, c) => part(o, r, c, 1, 1), row: (o, i) => part(o, i, 0, 1, o.nc), column: (o, i) => part(o, 0, i, o.nr, 1), 'last.row': o => part(o, o.nr - 1, 0, 1, o.nc), offset: (o, r, c) => part(o, r, c, o.nr, o.nc),
    resized: (o, r, c) => part(o, 0, 0, o.nr + r, o.nc + c), below: (o, n) => part(o, o.nr, 0, n, o.nc), after: (o, n) => part(o, 0, o.nc, o.nr, n), 'entire.column': o => ({ ...o, r: 0, nr: 10000 }), 'entire.row': o => ({ ...o, c: 0, nc: 200 }),
    intersection: (o, id) => { const p = made(id), r = Math.max(o.r, p.r), c = Math.max(o.c, p.c); return part({ s: o.s, r: 0, c: 0 }, r, c, Math.min(o.r + o.nr, p.r + p.nr) - r, Math.min(o.c + o.nc, p.c + p.nc) - c); },
    'sheet.of': o => o.s, select: o => { wb.active = o.s; wb.sel = o; setTimeout(() => say({ event: 'selection' })); }, picture: () => 'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNk+M9QDwADhgGAWjR9awAAAABJRU5ErkJggg==',
    clear: (o, contents) => { free(o.s); each(o, (r, c) => { store(o.s, r, c, ''); if (!contents) o.s.cells.delete(k(r, c)); }); },
    insert: (o, right) => shift(o, right, right ? o.nc : o.nr), remove: (o, left) => shift(o, left, left ? -o.nc : -o.nr), group() {}, outline() {}, 'autofilter.off'() {}, showall: s => { s.filtered = false; },
    'clear.formats': o => { free(o.s); each(o, (r, c) => { const { x } = cell(o.s, r, c); o.s.cells.delete(k(r, c)); if (x !== '') put(o.s, r, c, { x }); }); },
    copy: (o, id, what, turned) => {
      if (what !== 'All' || turned) throw err('NotImplemented', 'The stand-in for Excel copies everything only');
      const to = made(id); free(to.s); const all = grid(o, (s, r, c) => s.cells.get(k(r, c)));
      each(o, (r, c, i, j) => { const v = all[i][j], y = to.r + i, x = to.c + j; v ? to.s.cells.set(k(y, x), { ...v, x: fromR1C1(toR1C1(v.x, r, c), y, x) }) : to.s.cells.delete(k(y, x)); });
    },
    cut: (o, id) => {
      const to = made(id), dr = to.r - o.r, dc = to.c - o.c, all = grid(o, (s, r, c) => s.cells.get(k(r, c))); free(o.s); free(to.s);
      each(o, (r, c) => o.s.cells.delete(k(r, c))); each(o, (r, c, i, j) => all[i][j] ? to.s.cells.set(k(r + dr, c + dc), all[i][j]) : to.s.cells.delete(k(r + dr, c + dc)));
      for (const t of wb.tables) if (t.s === o.s && inside(o, t.r, t.c)) Object.assign(t, { s: to.s, r: t.r + dr, c: t.c + dc });
      follow(o.s, (r, c) => inside(o, r, c), (r, c) => inside(o, r, c) ? [r + dr, c + dc] : [r, c]);
    },
    'table.get': (t, ...p) => p.map(n => table[n](t)), 'table.set': (t, p, v) => { if (p === 'name' && wb.tables.some(x => x !== t && x.name === v)) throw err('GeneralException', 'The name is taken'); t[p] = v; },
    'table.range': t => part(t, 0, 0, t.nr, t.nc), 'table.header': t => part(t, 0, 0, 1, t.nc), 'table.body': t => part(t, 1, 0, t.nr - 1, t.nc),
    'table.resize': (t, id) => {
      const o = made(id), end = t.r + t.nr, right = t.c + t.nc;
      for (let i = end; i < o.r + o.nr; i++) for (let j = t.c; j < right; j++) { const { x } = cell(t.s, end - 1, j); if (isF(x)) store(t.s, i, j, fromR1C1(toR1C1(x, end - 1, j), i, j)); }  // Excel copies formulas down
      for (let j = right; j < o.c + o.nc; j++) store(t.s, t.r, j, 'Column' + (j - t.c + 1));
      t.nr = o.nr; t.nc = o.nc;
    },
    'table.delete': t => { each(t, (r, c) => t.s.cells.delete(k(r, c))); wb.tables = wb.tables.filter(x => x !== t); }, 'filter.clear'() {},
    'column.add': t => { store(t.s, t.r, t.c + t.nc, 'Column' + (t.nc + 1)); t.nc++; },
    'column.delete': (t, n) => {
      let j = 0; while (j < t.nc && value(t.s, t.r, t.c + j) !== n) j++;
      for (let i = t.r; i < t.r + t.nr; i++) for (let c = t.c + j; c < t.c + t.nc; c++) { const x = c + 1 < t.c + t.nc && t.s.cells.get(k(i, c + 1)); x ? t.s.cells.set(k(i, c), x) : t.s.cells.delete(k(i, c)); }
      t.nc--;
    },
    'chart.get': (c, ...p) => p.map(n => ({ name: c.name, chartType: c.type })[n]), 'chart.set': (c, p, v) => { c[p === 'chartType' ? 'type' : p] = v; }, 'chart.data'() {}, 'chart.place'() {}, 'chart.delete': c => { c.s.charts = c.s.charts.filter(x => x !== c); },
    'chart.picture': () => STEPS.picture(), series: (c, ...p) => list(c.series, p, { name: s => s.name }), 'series.set': (s, p, v) => { s[p] = v; },
  };
  const found = (s, test) => {
    const areas = [...s.cells.keys()].filter(key => test(value(s, ...at(key)), cell(s, ...at(key)).x)).sort((a, b) => a - b).map(key => [...at(key), 1, 1]);
    return areas.length ? { count: areas.length, areas: areas.slice(0, 100) } : null;
  };

  /* the way messages come and go, see addin/Bridge.cs */
  const runs = new Map();
  let hear = () => {}, made;
  const say = m => hear({ data: JSON.stringify(m) });
  function carry({ id, run, steps }) {
    if (!runs.has(run)) runs.set(run, new Map());
    const mine = runs.get(run), values = [];
    newId = x => { const n = -1 - mine.size; mine.set(n, x); return n; }; made = n => mine.get(n);
    try {
      for (const [name, to, on, ...a] of steps) {
        let v = null;
        if (Mock.fail?.(name, on && mine.get(on))) throw err('GeneralException', 'Excel could not do this');  // a test of what happens then
        if (!STEPS[name]) throw err('NotImplemented', `The stand-in for Excel has no step “${name}”`);
        if (!on || mine.get(on)) v = STEPS[name](on ? mine.get(on) : null, ...a) ?? null; else if (!/get$|^(range|sheet|cell|row|column|filled|used|resized|offset|below|after)/.test(name)) throw err('ItemNotFound', 'Not there');
        if (to) { mine.set(to, v); v = v !== null; }
        values.push(v);
      }
      say({ id, values, error: null });
    } catch (e) { say({ id, values, error: { code: e.code || 'GeneralException', text: e.message } }); }
  }
  const webview = { addEventListener: (_, f) => { hear = f; }, postMessage: m => { if (m[0] !== '{') return; m = JSON.parse(m); m.end ? runs.delete(m.end) : setTimeout(() => carry(m)); } };

  /* sample workbook */
  const d = addSheet('Data'), r = addSheet('Report'); wb.active = d;
  const rows = [['Month', 'Store', 'Net sales', 'Note', 'VAT'], ['2026-10', '0101', 1200, 'ok', '=C2*0.1'], ['2026-10', '0102', 900, '', '=C3*0.1'], ['2026-11', '0101', 5, 'old', '=C4*0.1'], ['2026-11', '0102', 6, '', '=C5*0.1']];
  rows.forEach((row, i) => row.forEach((v, j) => { if (j < 2) put(d, i, j, { nf: '@' }); store(d, i, j, v); }));
  store(d, 7, 0, 'Below the table'); store(r, 0, 0, 'Total'); store(r, 0, 1, '=1/0');
  wb.tables.push({ name: 'tblSales', s: d, r: 0, c: 0, nr: 5, nc: 5 });
  wb.sel = { s: d, r: 0, c: 0, nr: 3, nc: 3 };
  return { wb, ppt, webview, press: (event, more) => say({ event, ...more }) };  // press: 'tables' or 'settings', as from the menu of the ribbon button, or 'quote' with { sheet, areas, text, send }, as from the box at the cells
})();
window.chrome = { webview: Mock.webview };
