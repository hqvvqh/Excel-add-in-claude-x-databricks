/* Tools that only look: calculate without writing, compare two tables, follow a number through the formulas, and check a workbook before it is sent.
   Nothing here changes what is in the workbook. Only compare can add a sheet with its list, which Undo takes away again. */
(() => {
  const { ops, run, quiet, split, quote, bare, colName, sheet, range, dropSheet, refOf, asText, plain, isBlank, isF, target, place, readCols, n } = XL.kit;
  const isError = v => typeof v === 'string' && /^#[A-Z0-9/_]+[!?]?$/.test(v);
  const area = (r, c, rows = 1, cols = 1) => colName(c) + (r + 1) + (rows * cols > 1 ? ':' + colName(c + cols - 1) + (r + rows) : '');
  const at = (name, ...x) => quote(name) + '!' + area(...x);
  const round = v => Math.round(v * 1e6) / 1e6;

  /* ---------- calculating without writing ---------- */
  const SHOWN = 2000;  // values that go to Claude in one answer
  ops.calculate = a => run(async ctx => {
    const list = [a.formulas].flat().filter(f => f != null && String(f).trim()).map(String);
    if (!list.length || list.length > 50) throw new Error('Give formulas: 1 to 50 of them.');
    const got = sheet(ctx, a.sheet).calculate(list, Math.max(20, Math.floor(SHOWN / list.length))); ctx.workbook.load('calculationMode');
    await ctx.sync();
    return {
      results: got.value.map((v, i) => {
        if (typeof v === 'string') return { formula: list[i], error: v };
        const [rows, columns, values] = v;
        if (rows * columns === 1) return { formula: list[i], value: values[0][0] };
        return { formula: list[i], rows, columns, values, ...(values.length < rows || values[0].length < columns ? { shown: `only the first ${values.length} of ${rows} rows${values[0].length < columns ? ` and ${values[0].length} of ${columns} columns` : ''}` } : {}) };
      }),
      ...(ctx.workbook.calculationMode === 'Manual' ? { note: 'Calculation in this Excel is on Manual, so cells with formulas can still show old values.' } : {}),
    };
  });

  /* ---------- what a formula reads ---------- */
  const TOKEN = new RegExp([
    '"(?:[^"]|"")*"', '#(?:REF!|N/A|DIV/0!|VALUE!|NAME\\?|NUM!|NULL!|[A-Z_]+!)',
    "(?:(?<at>'(?:[^']|'')+'|[\\p{L}\\p{N}_.\\\\:\\[\\]]+)!)?(?:(?<cells>\\$?[A-Z]{1,3}\\$?\\d+(?::\\$?[A-Z]{1,3}\\$?\\d+)?|\\$?[A-Z]{1,3}:\\$?[A-Z]{1,3}|\\$?\\d+:\\$?\\d+)(?![\\p{L}\\p{N}_.(\\[])|(?<name>[\\p{L}_\\\\][\\p{L}\\p{N}_.\\\\?]*)(?<open>\\s*\\()?)",
    '\\d+(?:\\.\\d+)?(?:E[+-]?\\d+)?', '\\[',
  ].join('|'), 'giu');
  const number = letters => [...letters.toUpperCase()].reduce((t, ch) => t * 26 + ch.charCodeAt(0) - 64, 0) - 1;
  const LAST = { r: 1048575, c: 16383 };
  /* 'B$2:C5' → its first and last row and column, from 0. Those with a $ stay where they are when the formula is copied */
  function corners(text) {
    const [p, q = p] = text.split(':').map(x => /^(\$?)([A-Z]*)(\$?)(\d*)$/i.exec(x)), whole = { c: !p[2], r: !p[4] };
    const end = (m, last) => ({ c: m[2] ? number(m[2]) : last ? LAST.c : 0, cFix: whole.c || !!m[1], r: m[4] ? m[4] - 1 : last ? LAST.r : 0, rFix: whole.r || !!(m[2] ? m[3] : m[1]) });
    let x = end(p), y = end(q, true);
    const o = { r1: x.r, r1Fix: x.rFix, r2: y.r, r2Fix: y.rFix, c1: x.c, c1Fix: x.cFix, c2: y.c, c2Fix: y.cFix };
    if (o.r1 > o.r2) [o.r1, o.r2, o.r1Fix, o.r2Fix] = [o.r2, o.r1, o.r2Fix, o.r1Fix];
    if (o.c1 > o.c2) [o.c1, o.c2, o.c1Fix, o.c2Fix] = [o.c2, o.c1, o.c2Fix, o.c1Fix];
    return o;
  }
  /* 'Sales[[#Totals],[Net]:[Cost]]': inside is what stands between the outer brackets */
  function ofTable(t, inside, home) {
    const own = s => s.replace(/'(.)/g, '$1'), here = inside[0] === '@'; if (here) inside = inside.slice(1);
    const parts = inside.includes('[') ? [...inside.matchAll(/\[((?:'.|[^[\]'])*)\]/g)].map(m => m[1]) : inside ? [inside] : [];
    const what = parts.filter(p => p[0] === '#').map(p => p.toLowerCase()), cols = parts.filter(p => p[0] !== '#').map(p => t.heads.findIndex(h => XL.norm(h) === XL.norm(own(p))));
    if (cols.includes(-1)) return null;
    const first = t.r + (t.headed ? 1 : 0), last = t.r + t.rows - 1 - (t.totals ? 1 : 0), rows = [];
    if (here || what.includes('#this row')) rows.push(home.r, home.r);
    else {
      if (!what.length || what.includes('#data') || what.includes('#all')) rows.push(first, last);
      if (what.includes('#all') || what.includes('#headers')) rows.push(t.r);
      if (what.includes('#all') || what.includes('#totals')) rows.push(t.r + t.rows - 1);
    }
    const moves = here || what.includes('#this row');
    return { sheets: [t.sheet], r1: Math.min(...rows), r2: Math.max(...rows), r1Fix: !moves, r2Fix: !moves, c1: t.c + (cols.length ? Math.min(...cols) : 0), c2: t.c + (cols.length ? Math.max(...cols) : t.cols - 1), c1Fix: true, c2Fix: true };
  }
  /* The cells that a formula names, seen from the cell it is in. files: other workbooks. vague: what it reads is only known while it calculates. bones: the formula without them, for check */
  function reads(f, book, home, deep = 0) {
    const out = { refs: [], files: [], vague: false, bones: '' };
    let m, end = 0;
    const re = new RegExp(TOKEN), step = s => { out.bones += f.slice(end, m.index) + s; end = re.lastIndex; };
    while ((m = re.exec(f))) {
      const g = m.groups, text = m[0];
      if (text === '[' || g.name && !g.open && f[re.lastIndex] === '[') {  // of a table: up to the bracket that closes this one
        let i = text === '[' ? m.index : re.lastIndex, open = 0;
        const from = i;
        do { if (f[i] === "'") i++; else if (f[i] === '[') open++; else if (f[i] === ']') open--; i++; } while (open && i < f.length);
        re.lastIndex = i; step('R');
        const t = g.name ? book.tables.get(g.name.toLowerCase()) : [...book.tables.values()].find(t => t.sheet === home.sheet && home.r >= t.r && home.r < t.r + t.rows && home.c >= t.c && home.c < t.c + t.cols);
        const ref = t && ofTable(t, f.slice(from + 1, i - 1), home); if (ref) out.refs.push(ref);
        continue;
      }
      if (text[0] === '"') { step('S'); continue; }
      if (g.open) { if (/^(INDIRECT|OFFSET)$/i.test(g.name)) out.vague = true; step(text); continue; }
      if (!g.cells && !g.name) { step(text); continue; }
      step('R');
      const on = g.at?.replace(/^'|'$/g, '').replace(/''/g, "'");
      let sheets = [home.sheet];
      if (on) {
        const names = book.sheets.map(s => s.name), find = x => names.findIndex(y => y.toLowerCase() === x.toLowerCase()), [p, q] = on.split(':').map(find);
        if (/[[\]\\/]|\.xl\w+$/i.test(on)) { out.files.push(/\[([^\]]+)\]/.exec(on)?.[1] || on.split(/[\\/]/).pop()); continue; }
        if (p < 0 || q < 0) continue;
        sheets = q === undefined ? [names[p]] : names.slice(Math.min(p, q), Math.max(p, q) + 1);
      }
      if (g.cells) out.refs.push({ sheets, ...corners(g.cells) });
      else {
        const t = book.tables.get(g.name.toLowerCase()), formula = book.names.get(`${sheets[0]}!${g.name}`.toLowerCase()) || book.names.get(g.name.toLowerCase());
        if (t) out.refs.push(ofTable(t, '', home));
        else if (formula && deep < 5) { const x = reads(formula, book, home, deep + 1); out.refs.push(...x.refs.map(r => ({ ...r, name: g.name }))); out.files.push(...x.files); out.vague ||= x.vague; }
      }
    }
    out.bones += f.slice(end);
    return out;
  }
  async function describe(ctx) {
    const { worksheets: S, tables: T, names: N } = ctx.workbook;
    S.load('items/name,items/visibility,items/circular,items/isFiltered'); T.load('items/name,items/showHeaders,items/showTotals'); N.load('items/name,items/formula'); await ctx.sync();
    const all = T.items.map(t => { const r = t.getRange(), h = r.getRow(0); r.load('address,rowIndex,columnIndex,rowCount,columnCount'); h.load('values'); return [t, r, h]; }); await ctx.sync();
    return { sheets: S.items, names: new Map(N.items.map(x => [x.name.toLowerCase().replace(/^'|'(?=!)/g, '').replace(/''/g, "'"), String(x.formula)])),
      tables: new Map(all.map(([t, r, h]) => [t.name.toLowerCase(), { name: t.name, sheet: split(r.address)[0], r: r.rowIndex, c: r.columnIndex, rows: r.rowCount, cols: r.columnCount, headed: t.showHeaders, totals: t.showTotals, heads: h.values[0].map(String) }])) };
  }
  /* The formulas on these sheets, in blocks */
  const MOST = 20000;
  async function formulasOn(ctx, book, sheets) {
    const all = []; let cut = false;
    for (const s of sheets) {
      const got = s.getRange().getFormulas(MOST); await ctx.sync();
      for (const b of got.value) {
        if (!b) { cut = true; continue; }
        const [r, c, rows, cols, f, same] = b, x = { sheet: s.name, r, c, rows, cols, f, same };
        all.push(Object.assign(x, reads(f, book, x)));
      }
    }
    return { all, cut };
  }
  /* All cells that the copies of a formula read together */
  const reach = (b, x) => ({ r: x.r1, c: x.c1, rows: x.r2 - x.r1 + 1 + (x.r2Fix ? 0 : b.rows - 1), cols: x.c2 - x.c1 + 1 + (x.c2Fix ? 0 : b.cols - 1) });
  /* Which copies, counted from the first, read something between lo and hi */
  function copies(from, fromFix, to, toFix, count, lo, hi) {
    let a = 0, z = count - 1;
    if (fromFix) { if (from > hi) return null; } else z = Math.min(z, hi - from);
    if (toFix) { if (to < lo) return null; } else a = Math.max(a, lo - to);
    return a <= z ? [a, z] : null;
  }

  /* ---------- where a number comes from, and what it goes into ---------- */
  const NODES = 80;
  ops.trace = a => run(async ctx => {
    if (!a.cell) throw new Error('Give cell, e.g. Report!B5.');
    if (!['uses', 'used_by'].includes(a.direction)) throw new Error('direction must be uses or used_by.');
    const r = range(ctx, { range: a.cell, sheet: a.sheet }), depth = Math.min(10, Math.max(1, a.depth || 3)); r.load('address,rowIndex,columnIndex,rowCount,columnCount');
    const book = await describe(ctx), name = split(r.address)[0], start = { sheet: name, r: r.rowIndex, c: r.columnIndex, rows: r.rowCount, cols: r.columnCount };
    const on = x => sheet(ctx, x.sheet).getRangeByIndexes(x.r, x.c, x.rows, x.cols), key = x => at(x.sheet, x.r, x.c, x.rows, x.cols), steps = [], seen = new Set([key(start)]);
    let now = [start], cut = false; const files = new Set(), vague = [];
    /* One cell has a value; of more cells their number and sum */
    const worth = async list => {
      const asked = list.map(x => { if (x.rows * x.cols > 1) return sheet(ctx, x.sheet).calculate([`SUM(${area(x.r, x.c, x.rows, x.cols)})`, `COUNT(${area(x.r, x.c, x.rows, x.cols)})`], 1); const c = on(x); c.load('values,formulas'); return c; });
      await ctx.sync();
      return asked.map((g, i) => {
        if (list[i].rows * list[i].cols === 1) return { value: g.values[0][0], ...(g.formulas[0][0] === '' && !isBlank(g.values[0][0]) ? { part_of: 'the result of a formula that fills more cells, above it or to the left' } : {}) };
        const [sum, count] = g.value.map(v => Array.isArray(v) ? v[2][0][0] : null); return { size: list[i].rows * list[i].cols, numbers: count, sum };
      });
    };
    if (a.direction === 'uses') {
      for (let level = 0; now.length && level <= depth; level++) {
        const got = now.map(x => on(x).getFormulas(20)), value = await worth(now), next = [];
        now.forEach((x, i) => {
          const blocks = got[i].value, base = { cells: key(x), level, ...value[i] };
          if (!blocks.length) { steps.push({ ...base, ...(base.part_of ? {} : { typed: true }) }); return; }
          const list = blocks.filter(Boolean).map(([r, c, rows, cols, f]) => { const b = { sheet: x.sheet, r, c, rows, cols }; return { b, f, ...reads(f, book, b) }; });
          const into = ({ b, f, refs, files: F, vague: V }) => {
            F.forEach(f => files.add(f)); if (V) vague.push(key(b));
            const to = refs.flatMap(x => x.sheets.map(s => ({ sheet: s, ...reach(b, x), name: x.name })));
            for (const y of to) if (!seen.has(key(y))) { seen.add(key(y)); next.push({ sheet: y.sheet, r: y.r, c: y.c, rows: y.rows, cols: y.cols }); }
            return { formula: f, reads: [...new Set(to.map(y => key(y) + (y.name ? ` (${y.name})` : '')))] };
          };
          if (list.length === 1 && list[0].b.rows === x.rows && list[0].b.cols === x.cols) steps.push({ ...base, ...into(list[0]) });
          else steps.push({ ...base, formulas: list.map(y => ({ cells: area(y.b.r, y.b.c, y.b.rows, y.b.cols), ...into(y) })), ...(blocks.length > list.length ? { more_formulas: true } : {}) });
        });
        if (level === depth && next.length || steps.length + next.length > NODES) cut = true;
        now = next.slice(0, Math.max(0, NODES - steps.length));
      }
    } else {
      const { all, cut: part } = await formulasOn(ctx, book, book.sheets), nodes = []; cut = part;
      for (const b of all) { if (b.vague) vague.push(key(b)); }
      const first = await worth([start]); steps.push({ cells: key(start), level: 0, ...first[0] });
      for (let level = 1; now.length && level <= depth; level++) {
        const next = [];
        for (const b of all) for (const t of now) for (const x of b.refs) {
          if (!x.sheets.includes(t.sheet)) continue;
          const rows = copies(x.r1, x.r1Fix, x.r2, x.r2Fix, b.rows, t.r, t.r + t.rows - 1), cols = copies(x.c1, x.c1Fix, x.c2, x.c2Fix, b.cols, t.c, t.c + t.cols - 1);
          if (!rows || !cols) continue;
          const hit = { sheet: b.sheet, r: b.r + rows[0], c: b.c + cols[0], rows: rows[1] - rows[0] + 1, cols: cols[1] - cols[0] + 1 }, k = key(hit);
          if (seen.has(k)) continue;
          seen.add(k); next.push(hit); nodes.push({ x: hit, level, formula: b.f, ...(hit.r === b.r && hit.c === b.c ? {} : { formula_is_of: area(b.r, b.c) }), reads: key(t) });
        }
        if (level === depth && next.length || nodes.length > NODES) cut = true;
        now = nodes.length > NODES ? [] : next;
      }
      const shown = nodes.slice(0, NODES), value = await worth(shown.map(y => y.x));
      shown.forEach(({ x, ...y }, i) => steps.push({ cells: key(x), ...y, ...value[i] }));
      if (!nodes.length) steps[0].used_by = 'No formula in this workbook.';
    }
    return { direction: a.direction, steps, ...(cut ? { not_complete: `There is more. Ask again from one of the last cells, or with a larger depth (now ${depth}).` } : {}),
      ...(files.size ? { other_files: [...files] } : {}), ...(vague.length ? { cannot_be_followed: { why: 'INDIRECT and OFFSET choose their cells while they calculate', cells: vague.slice(0, 20), count: vague.length } } : {}),
      ...(a.direction === 'used_by' ? { note: 'Charts, pivot tables, colour rules, dropdowns and other workbooks can use these cells too; Excel does not tell.' } : {}) };
  });

  /* ---------- checking a workbook ---------- */
  const GRID = 400000, EXAMPLES = 20, ADDS = /\b(SUM|SUBTOTAL|AGGREGATE|AVERAGE)\s*\(/i;
  const NUMBER_TEXT = /^[-(]?[$€£¥₫]?\d{1,3}([.,\s]\d{3})+([.,]\d+)?\)?%?$|^[-(]?[$€£¥₫]?(0|[1-9]\d*)([.,]\d+)?\)?%?$/;
  ops.check = a => run(async ctx => {
    const book = await describe(ctx); ctx.workbook.load('calculationMode'); await ctx.sync();
    const want = (a.sheets || []).map(s => s.toLowerCase()), sheets = book.sheets.filter(s => !want.length || want.includes(s.name.toLowerCase()));
    const missing = want.filter(w => !book.sheets.some(s => s.name.toLowerCase() === w)); if (missing.length) throw new Error(`There is no sheet named ${missing.join(', ')}.`);
    const found = {}, add = (what, cell, more) => { const f = found[what] ||= { count: 0, examples: [] }; f.count += more?.cells || 1; if (f.examples.length < EXAMPLES) f.examples.push({ cell, ...more }); };
    const { all, cut } = await formulasOn(ctx, book, sheets), parts = [], sending = {};
    let cells = 0;
    for (const s of sheets) {
      const u = s.getUsedRangeOrNullObject(true); u.load('rowIndex,columnIndex,rowCount,columnCount'); await ctx.sync();
      if (u.isNullObject) continue;
      const cols = u.columnCount, rows = Math.min(u.rowCount, Math.max(1, Math.floor(GRID / cols))), top = u.rowIndex, left = u.columnIndex;
      if (rows < u.rowCount) parts.push(`${s.name}: cells only to row ${top + rows} of ${top + u.rowCount}; its formulas all`);
      const v = await readCols(ctx, u, rows, [...Array(cols).keys()], 'values'), mine = all.filter(b => b.sheet === s.name), of = new Int32Array(rows * cols).fill(-1);
      cells += rows * cols;
      mine.forEach((b, k) => { for (let i = Math.max(0, b.r - top); i < Math.min(rows, b.r - top + b.rows); i++) for (let j = Math.max(0, b.c - left); j < Math.min(cols, b.c - left + b.cols); j++) of[i * cols + j] = k; });
      const block = (i, j) => i < 0 || j < 0 || i >= rows || j >= cols ? undefined : mine[of[i * cols + j]], cell = (i, j) => at(s.name, top + i, left + j), isNumber = (i, j) => typeof v[i]?.[j] === 'number';
      /* The formula that stands on both sides of a cell, at most 3 cells apart */
      const beside = (i, j, di, dj, most) => {
        let k = 1, l = 1; while (k < most && !block(i - k * di, j - k * dj)) k++; while (l < most && !block(i + l * di, j + l * dj)) l++;
        const p = block(i - k * di, j - k * dj), q = block(i + l * di, j + l * dj);
        return p && q && p.same === q.same && k + l <= most + 1 ? [p, cell(i - k * di, j - k * dj)] : null;
      };
      for (let i = 0; i < rows; i++) for (let j = 0; j < cols; j++) {
        const x = v[i][j], b = block(i, j);
        if (isBlank(x)) continue;
        if (isError(x)) { add('errors', cell(i, j), { value: x, ...(b ? { formula_of_block: b.f } : {}) }); continue; }
        if (!b && typeof x === 'number') {
          const p = beside(i, j, 1, 0, 3) || beside(i, j, 0, 1, 3);
          if (p) add('number_typed_over_a_formula', cell(i, j), { value: x, formula_beside_it: `${p[1].split('!').pop()} has ${p[0].same === undefined ? '' : 'the formula of ' + area(p[0].r, p[0].c) + ': '}${p[0].f}` });
        }
        if (b && !ADDS.test(b.f)) {
          const same = (k, l) => block(k, l)?.same === b.same, down = !same(i, j - 1) && !same(i, j + 1) && beside(i, j, 1, 0, 1), across = !same(i - 1, j) && !same(i + 1, j) && beside(i, j, 0, 1, 1), p = down || across;
          if (p && p[0].same !== b.same) add('formula_differs_from_its_neighbours', cell(i, j), { formula: b.r - top === i && b.c - left === j ? b.f : `as in ${area(b.r, b.c)}: ${b.f}`, neighbours: `as in ${area(p[0].r, p[0].c)}: ${p[0].f}` });
        }
      }
      /* Numbers stored as text: where the column has real numbers as well, or with signs that only numbers have */
      for (let j = 0; j < cols; j++) {
        let numbers = 0; const text = [];
        for (let i = 0; i < rows; i++) { const x = v[i][j]; if (typeof x === 'number') numbers++; else if (typeof x === 'string' && x && !block(i, j) && NUMBER_TEXT.test(x.trim()) && x.replace(/\D/g, '').length < 16) text.push(i); }
        const year = i => /^(19|20)\d\d$/.test(v[i][j].trim()) && !(typeof v[i + 1]?.[j] === 'string' && text.includes(i + 1));  // a heading
        if (numbers) for (const i of text) if (!year(i)) add('numbers_stored_as_text', cell(i, j), { value: v[i][j] });
      }
      /* Totals that stop before a number right next to their range */
      for (const b of mine) {
        const inside = /\bSUM\s*\(([^()]+)\)/i.exec(b.f); if (!inside) continue;
        const covered = (r, c) => b.refs.some(x => x.sheets.includes(s.name) && r >= x.r1 && r <= x.r2 && c >= x.c1 && c <= x.c2);
        for (const x of reads('=' + inside[1], book, b).refs) {
          if (x.name || !x.sheets.includes(s.name) || x.sheets.length > 1) continue;
          const col = x.c1 === x.c2 && x.r2 > x.r1 && b.c === x.c1 && b.r > x.r2, row = x.r1 === x.r2 && x.c2 > x.c1 && b.r === x.r1 && b.c > x.c2; if (!col && !row) continue;
          const miss = (r, c) => isNumber(r - top, c - left) && !covered(r, c) && !(r === b.r && c === b.c) && !ADDS.test(block(r - top, c - left)?.f || ''), out = [];
          for (let k = 1; col ? x.r2 + k < b.r && miss(x.r2 + k, x.c1) : x.c2 + k < b.c && miss(x.r1, x.c2 + k); k++) out.push(col ? [x.r2 + k, x.c1] : [x.r1, x.c2 + k]);
          const [r, c] = col ? [x.r1 - 1, x.c1] : [x.r1, x.c1 - 1], above = v[r - top]?.[c - left];
          if (r >= 0 && c >= 0 && miss(r, c) && !(Number.isInteger(above) && (above >= 1900 && above <= 2100 || above >= 36526 && above <= 73050))) out.unshift([r, c]);  // not a year or a date in the heading
          if (out.length) add('total_that_leaves_out_cells', at(s.name, b.r, b.c, b.rows, b.cols), { formula: b.f, left_out: out.slice(0, 5).map(([r, c]) => `${area(r, c)} (${v[r - top][c - left]})`).join(', ') + (out.length > 5 ? ', …' : '') });
        }
      }
      const notes = s.getNotes(), looks = u.getRow(0).getLooks(['columnHidden']); await ctx.sync();
      const more = (k, x) => { (sending[k] ||= []).push(x); };
      if (s.visibility !== 'Visible') more('hidden_sheets', s.name);
      const gone = []; for (const [, j, , cols, hides] of looks.value.columnHidden) if (hides) { const last = gone.at(-1); if (last && last[1] === j) last[1] = j + cols; else gone.push([j, j + cols]); }
      if (gone.length) more('hidden_columns', `${s.name} ${gone.map(([a, b]) => `${colName(left + a)}:${colName(left + b - 1)}`).join(', ')}`);
      if (notes.value.length) more('notes_and_comments', `${s.name}: ${notes.value.length}`);
      if (s.isFiltered) more('sheets_with_a_filter_on', s.name);
      if (s.circular) add('formula_that_refers_to_itself', quote(s.name) + '!' + s.circular);
    }
    for (const b of all) {
      const where = at(b.sheet, b.r, b.c, b.rows, b.cols), typed = [...b.bones.matchAll(/(?<=[RS)%\d]\s*[+-]\s*)\d+(?:\.\d+)?(?!\s*[*/^%.\d])|(?<=^=\s*-?\s*)\d+(?:\.\d+)?(?=\s*[+-])/g)].map(m => +m[0]).filter(x => x >= 100);
      if (typed.length) add('numbers_typed_inside_a_formula', where, { formula: b.f });
      for (const f of new Set(b.files)) add('links_to_other_files', where, { file: f, formula: b.f });
    }
    for (const [x, f] of book.names) if (/#REF!/.test(f) && !/^(.*!)?autorange_/.test(x)) add('names_that_lost_their_cells', x);
    if (ctx.workbook.calculationMode === 'Manual') sending.calculation = 'Manual: formulas can show old values. Calculate before you send it.';
    const CHECKS = ['errors', 'number_typed_over_a_formula', 'formula_differs_from_its_neighbours', 'total_that_leaves_out_cells', 'numbers_stored_as_text', 'numbers_typed_inside_a_formula', 'formula_that_refers_to_itself', 'links_to_other_files', 'names_that_lost_their_cells'];
    return { checked: { sheets: sheets.map(s => s.name), cells, formulas: all.reduce((t, b) => t + b.rows * b.cols, 0), ...(parts.length ? { only_in_part: parts } : {}), ...(cut ? { formulas_only_in_part: `a sheet has more than ${MOST} different formulas` } : {}) },
      findings: Object.fromEntries(CHECKS.filter(k => found[k]).map(k => [k, found[k]])), nothing_found_for: CHECKS.filter(k => !found[k]), before_sending: sending,
      note: 'These are signs, not proof: look at the cells before you call something wrong, and change nothing that the user did not ask for.' };
  });

  /* ---------- comparing two tables ---------- */
  const SIDE = 1000000, LIST = 50;
  /* The rows of a table or a range, with its headings. only: the columns to read. Also asked by another workbook, in parts of at most `cells` cells */
  async function rowsOf(ctx, a, only) {
    const { r, heads, name, addr, table } = await target(ctx, a), filled = r.getUsedRangeOrNullObject(true); filled.load('rowIndex,rowCount'); await ctx.sync();
    const cols = only ? only.map(c => place(c, heads, r)) : heads.map((_, j) => j), rows = filled.isNullObject ? 0 : Math.max(0, filled.rowIndex + filled.rowCount - r.rowIndex - 1);
    if (rows * cols.length > SIDE) throw new Error(`${table || addr} has ${(rows * cols.length).toLocaleString('en-GB')} cells to compare; at most ${SIDE.toLocaleString('en-GB')}. Give columns, or a part of the rows.`);
    return { r, rows, cols, ref: quote(name) + '!' + addr, sheet: name, table, row: r.rowIndex + 1, heads: cols.map(j => heads[j]), letters: cols.map(j => colName(r.columnIndex + j)) };
  }
  const naming = match => { const m = new Map(Object.entries(match || {}).map(([l, r]) => [XL.norm(l), r])); return c => m.get(XL.norm(c)) ?? c; };  // what a column is called on the right
  ops.rows = a => run(async ctx => {
    const s = await rowsOf(ctx, a, a.only?.map(naming(a.match))), step = Math.max(1, Math.floor(50000 / Math.max(1, s.cols.length))), from = a.from || 0, count = Math.max(0, Math.min(step, s.rows - from));
    const body = s.r.getCell(1 + from, 0).getResizedRange(Math.max(0, count - 1), s.r.columnCount - 1), got = count ? await readCols(ctx, body, count, s.cols, 'values') : [];
    return { ref: s.ref, sheet: s.sheet, row: s.row, heads: s.heads, letters: s.letters, rows: s.rows, values: got.map(x => s.cols.map(j => x[j])) };
  });
  const same = v => typeof v === 'number' ? String(round(v)) : plain(String(v).trim()) ? String(round(+v)) : String(v).normalize('NFC').replace(/[\s\u00a0]+/g, ' ').trim().toLowerCase();
  const asNumber = v => typeof v === 'number' ? v : isBlank(v) ? 0 : typeof v === 'string' && plain(v.trim()) ? +v : null;
  ops.compare = a => run(async ctx => {
    for (const k of ['left', 'right']) if (!a[k] || !a[k].range && !a[k].table && !a[k].values) throw new Error(`Give ${k}: a table, or the range with its header row.`);
    const other = naming(a.match), keys = a.keys || [];
    if (a.to_sheet) { const s = ctx.workbook.worksheets.getItemOrNullObject(a.to_sheet); s.load('name'); ctx.workbook.load('protected'); await ctx.sync(); if (!s.isNullObject) throw new Error(`There is a sheet named ${a.to_sheet} already. Give another name.`); if (ctx.workbook.protected) throw new Error('The structure of this workbook is locked. Only the user can unlock it, on the Review tab.'); }
    const load = async (s, only) => { if (s.values) return s; const x = await rowsOf(ctx, s, only), rows = x.rows ? await readCols(ctx, x.r.getCell(1, 0).getResizedRange(x.rows - 1, x.r.columnCount - 1), x.rows, x.cols, 'values') : []; return { ...x, values: rows.map(y => x.cols.map(j => y[j])) }; };
    const L = await load(a.left, a.columns && [...keys, ...a.columns]), R = await load(a.right, a.columns && [...keys, ...a.columns].map(other));
    const where = (s, c) => { const i = s.heads.findIndex(h => XL.norm(h) === XL.norm(c)); if (i >= 0) return i; const j = s.letters.indexOf(String(c).toUpperCase()); if (j >= 0) return j; throw new Error(`There is no column ${c} in ${s.ref}. Columns: ${s.heads.join(', ')}`); };
    const names = L.workbook || R.workbook ? [L.workbook || 'this workbook', R.workbook || 'this workbook'] : [L.table || L.sheet, R.table || R.sheet], [left, right] = names[0] === names[1] ? [L.ref, R.ref] : names;
    if (!keys.length) return byPlace(L, R, left, right);
    const kl = keys.map(k => where(L, k)), kr = keys.map(k => where(R, other(k)));
    const columns = a.columns || L.heads.filter((h, i) => h && !kl.includes(i) && R.heads.some((x, j) => !kr.includes(j) && XL.norm(x) === XL.norm(other(h))));
    if (!columns.length) throw new Error(`Besides the keys, no column has the same name on both sides. Give match, e.g. {"Amount": "Net amount"}. Left: ${L.heads.join(', ')}. Right: ${R.heads.join(', ')}`);
    const cl = columns.map(c => where(L, c)), cr = columns.map(c => where(R, other(c))), blankKeys = [0, 0];
    const group = (s, k, c, side) => {
      const m = new Map();
      s.values.forEach((v, i) => {
        const key = k.map(j => same(v[j])).join('\u0001'); if (!key.replace(/\u0001/g, '')) { if (v.some(x => !isBlank(x))) blankKeys[side]++; return; }
        const row = { at: s.row + i, key: k.map(j => v[j]), v: c.map(j => v[j]) }, had = m.get(key);
        if (!had) m.set(key, [row]);
        else if (!a.add_up) had.push(row);
        else { const o = had[0]; o.rows = (o.rows || 1) + 1; o.v = o.v.map((x, j) => { const p = asNumber(x), q = asNumber(row.v[j]); return p !== null && q !== null ? isBlank(x) && isBlank(row.v[j]) ? x : p + q : same(x) === same(row.v[j]) ? x : '(several)'; }); }
      });
      return m;
    };
    const A = group(L, kl, cl, 0), B = group(R, kr, cr, 1), loose = a.tolerance || 0, total = columns.map(c => ({ column: c, left: 0, right: 0, rows_different: 0, numeric: false }));
    const diffs = [], onlyLeft = [], onlyRight = []; let equal = 0, unlike = 0, spelling = 0;
    const count = (row, side) => row.v.forEach((v, j) => { if (typeof v === 'number') { total[j][side] += v; total[j].numeric = true; } });
    const pair = (x, y) => {
      let bad = false;
      columns.forEach((c, j) => {
        const p = x.v[j], q = y.v[j], m = asNumber(p), k = asNumber(q);
        const numbers = m !== null && k !== null && (typeof p === 'number' || typeof q === 'number'), d = numbers ? round(k - m) : null;
        if (numbers ? Math.abs(d) <= loose : same(p) === same(q)) { if (!numbers && String(p).normalize('NFC').trim() !== String(q).normalize('NFC').trim()) spelling++; return; }
        bad = true; total[j].rows_different++; diffs.push({ x, y, j, left: p, right: q, d });
      });
      bad ? unlike++ : equal++;
    };
    const twice = [[], []];
    for (const [k, xs] of A) { const ys = B.get(k) || []; xs.forEach((x, i) => { count(x, 'left'); ys[i] ? pair(x, ys[i]) : onlyLeft.push(x); }); if (xs.length > 1) twice[0].push(xs[0].key.join(' · ')); }
    for (const [k, ys] of B) { const xs = A.get(k) || []; ys.forEach((y, i) => { count(y, 'right'); if (!xs[i]) onlyRight.push(y); }); if (ys.length > 1) twice[1].push(ys[0].key.join(' · ')); }
    const size = x => x.d === null ? -1 : Math.abs(x.d); diffs.sort((p, q) => size(q) - size(p));
    const key = x => Object.fromEntries(keys.map((k, i) => [k, x.key[i]])), rowsOfIt = x => x.rows ? `${x.rows} rows` : x.at + 1, show = x => ({ ...key(x), row: rowsOfIt(x), ...Object.fromEntries(columns.slice(0, 6).map((c, j) => [c, x.v[j]])) });
    const out = {
      left: { name: left, ref: L.ref, rows: L.values.length }, right: { name: right, ref: R.ref, rows: R.values.length }, keys, columns_compared: columns,
      rows_equal: equal, rows_different: unlike, rows_only_left: onlyLeft.length, rows_only_right: onlyRight.length,
      totals: total.filter(t => t.numeric).map(({ numeric, left, right, ...t }) => ({ column: t.column, left: round(left), right: round(right), difference: round(right - left), rows_different: t.rows_different })),
      largest_differences: diffs.slice(0, LIST).map(x => ({ ...key(x.x), column: columns[x.j], left: x.left, right: x.right, ...(x.d === null ? {} : { difference: x.d }), left_row: rowsOfIt(x.x), right_row: rowsOfIt(x.y) })),
      ...(diffs.length > LIST ? { differences_in_all: diffs.length } : {}), only_left: onlyLeft.slice(0, 25).map(show), only_right: onlyRight.slice(0, 25).map(show),
      ...(twice[0].length || twice[1].length ? { keys_that_come_more_than_once: { left: twice[0].length, right: twice[1].length, examples: [...new Set([...twice[0], ...twice[1]])].slice(0, 10), note: 'Paired in the order of the rows. With add_up they are added up first; or give another key.' } } : {}),
      ...(blankKeys[0] || blankKeys[1] ? { rows_without_a_key: { left: blankKeys[0], right: blankKeys[1], note: 'Left out' } } : {}), ...(spelling ? { same_except_for_capitals_or_spaces: spelling } : {}),
      not_compared: [...L.heads.filter((h, i) => h && !kl.includes(i) && !cl.includes(i)).map(h => `${h} (left)`), ...R.heads.filter((h, i) => h && !kr.includes(i) && !cr.includes(i)).map(h => `${h} (right)`)].slice(0, 40),
      note: 'difference is right minus left. A blank counts as 0 next to a number. Text such as 0101 is another key than the number 101.',
    };
    if (!a.to_sheet) return out;
    const heads = ['Status', ...keys, 'Column', left, right, 'Difference', `Row in ${left}`, `Row in ${right}`], lines = [];
    const line = (status, x, j, p, q, d, l, r) => lines.push([status, ...x.key, columns[j] ?? '', p, q, d ?? '', l, r]);
    for (const x of diffs) line('Different', x.x, x.j, x.left, x.right, x.d, rowsOfIt(x.x), rowsOfIt(x.y));
    const lone = (list, status, isLeft) => { for (const x of list) { const js = columns.map((_, j) => j).filter(j => typeof x.v[j] === 'number' && x.v[j]); for (const j of js.length ? js : [-1]) { const v = j < 0 ? '' : x.v[j]; line(status, x, j, isLeft ? v : '', isLeft ? '' : v, j < 0 ? '' : isLeft ? -v : v, isLeft ? rowsOfIt(x) : '', isLeft ? '' : rowsOfIt(x)); } } };
    lone(onlyLeft, `Only in ${left}`, true); lone(onlyRight, `Only in ${right}`, false);
    if (lines.length > 200000) throw new Error(`The list would have ${lines.length.toLocaleString('en-GB')} rows. Compare fewer columns, or a part of the rows.`);
    if (!lines.length) return { ...out, sheet: 'Not made: there is nothing different.' };
    await quiet(ctx, async () => {
      const ws = ctx.workbook.worksheets.add(a.to_sheet), step = Math.floor(50000 / heads.length), used = new Map(), width = heads.length;
      const unique = heads.map(h => { const k = XL.norm(h), i = (used.get(k) || 0) + 1; used.set(k, i); return i > 1 ? `${h} ${i}` : h; });
      ws.getRangeByIndexes(0, 0, 1, width).values = [unique.map(asText)];
      for (let i = 0; i < lines.length; i += step) { const part = lines.slice(i, i + step); ws.getRangeByIndexes(1 + i, 0, part.length, width).values = part.map(r => r.map(asText)); await ctx.sync(); }
      const all = ws.getRangeByIndexes(0, 0, lines.length + 1, width); ws.tables.add(all, true);
      ws.getRangeByIndexes(1, keys.length + 2, lines.length, 3).numberFormat = '#,##0.######'; all.autofitColumns(); ws.freezeRows(1); await ctx.sync();
    });
    const address = area(0, 0, lines.length + 1, heads.length); UI.changed({ text: 'Put the differences in', ref: quote(a.to_sheet) + '!' + address, undo: () => dropSheet(a.to_sheet, address) });
    return { ...out, sheet: { name: a.to_sheet, rows: lines.length } };
  });
  /* Without keys: two versions of one sheet, cell by cell. The first row counts too */
  function byPlace(L, R, left, right) {
    const A = [L.heads, ...L.values], B = [R.heads, ...R.values], rows = Math.max(A.length, B.length), width = Math.max(L.heads.length, R.heads.length), list = []; let count = 0;
    for (let i = 0; i < rows; i++) for (let j = 0; j < width; j++) {
      const p = A[i]?.[j] ?? '', q = B[i]?.[j] ?? '';
      if (p === q || isBlank(p) && isBlank(q) || typeof p === 'number' && typeof q === 'number' && round(p) === round(q) || i === 0 && String(p) === String(q)) continue;
      count++; if (list.length < 200) list.push({ left_cell: (L.letters[j] || '') + (L.row + i), left: p, right_cell: (R.letters[j] || '') + (R.row + i), right: q, ...(typeof p === 'number' && typeof q === 'number' ? { difference: round(q - p) } : {}) });
    }
    return { left: { name: left, ref: L.ref, rows: A.length }, right: { name: right, ref: R.ref, rows: B.length }, cells_different: count, cells: list, note: 'Compared cell by cell, because no keys were given. When a row was added or taken out, every row below it looks different: then give keys.' };
  }

  Object.assign(XL.kit, { reads, describe, formulasOn });
})();
