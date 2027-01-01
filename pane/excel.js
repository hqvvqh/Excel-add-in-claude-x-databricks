/* Everything that touches the workbook, through bridge.js. Used by app.js and by Claude's tools (XL.run). */
const XL = (() => {
  const run = Excel.run;
  const READ_MAX = 5000, COPY_MAX = 50000, UNDO_MAX = 500000, PART = 50000;  // cells
  const quote = n => /^[A-Za-z_][A-Za-z0-9_.]*$/.test(n) && !/^[A-Z]{1,3}\d+$/i.test(n) ? n : `'${n.replace(/'/g, "''")}'`;
  const colName = i => { let s = ''; for (i++; i; i = Math.floor((i - 1) / 26)) s = String.fromCharCode(65 + (i - 1) % 26) + s; return s; };
  const bare = a => a.slice(a.lastIndexOf('!') + 1);
  const isBlank = v => v === '' || v == null;

  function split(ref) {
    const at = ref.lastIndexOf('!');
    return at < 0 ? [null, ref] : [ref.slice(0, at).replace(/^'|'$/g, '').replace(/''/g, "'"), ref.slice(at + 1)];
  }
  const sheet = (ctx, name) => name ? ctx.workbook.worksheets.getItem(name) : ctx.workbook.worksheets.getActiveWorksheet();
  async function sheetOrNew(ctx, name) {
    if (!name) return [ctx.workbook.worksheets.getActiveWorksheet(), false];
    const s = ctx.workbook.worksheets.getItemOrNullObject(name);
    s.load('name');
    await ctx.sync();
    return s.isNullObject ? [ctx.workbook.worksheets.add(name), true] : [s, false];
  }
  const range = (ctx, a) => { const [s, r] = split(a.range || a.cell); return sheet(ctx, s || a.sheet).getRange(r); };

  const isF = x => typeof x === 'string' && x[0] === '=';
  /* Text that Excel would turn into a number, date, formula or error. An apostrophe in front keeps it text; the cell does not show it */
  const RISKY = /^\s*[-+(]*\s*[$€£¥₫]?\s*[.,]?\p{Nd}|^\s*(true|false)\s*$|^(jan|feb|mar|apr|may|jun|jul|aug|sep|oct|nov|dec)[a-z]*[\s\-./,]*\d|^[=+\-@'#]/iu;
  const asText = v => typeof v === 'string' && RISKY.test(v) ? "'" + v : v;
  /* A plain number that came as text: '2026' is one, '007' and a 16-digit account number are not */
  const plain = v => typeof v === 'string' && /^-?(0|[1-9]\d*)(\.\d+)?$/.test(v) && v.replace(/\D/g, '').length < 16;
  /* Text of a query follows the Excel column: where that has numbers, '2026' must be a number too, or formulas like SUMIFS(…, "<"&2023) and FILTER miss it */
  const wantsNumbers = has => { let n = 0; for (const v of has) typeof v === 'number' ? n++ : plain(v) && n--; return n > 0; };
  /* What to write back so a cell returns to what it was */
  const keep = (v, f) => isF(f) && f !== v ? f : asText(f);
  async function snapshot(ctx, r, names = ['numberFormat']) {
    r.load('values,formulas');
    const looks = r.getLooks(names);
    await ctx.sync();
    return { cells: r.formulas.map((row, i) => row.map((f, j) => keep(r.values[i][j], f))), looks: looks.value };
  }
  const putBack = (r, before) => {
    if (before.merged) r.unmerge();
    r.setLooks(before.looks); r.formulas = before.cells;
    before.merged?.forEach(m => r.worksheet.getRangeByIndexes(m.rowIndex, m.columnIndex, m.rowCount, m.columnCount).merge());
  };

  /* Undo. When somebody changed the cells since then, ask first */
  const restore = (name, addr, before, after) => run(async ctx => {
    const r = ctx.workbook.worksheets.getItem(name).getRange(addr);
    r.load('formulas');
    await ctx.sync();
    if (JSON.stringify(r.formulas) !== JSON.stringify(after) && !await UI.approve({ title: 'These cells have changed since then. Undo anyway?', ref: quote(name) + '!' + addr, yes: 'Undo', note: 'The newer content is replaced by what was there before.' })) return false;
    putBack(r, before);
    await ctx.sync();
  });
  const dropSheet = (name, addr, charts = 0) => run(async ctx => {
    const ws = ctx.workbook.worksheets.getItem(name), u = ws.getUsedRangeOrNullObject(true), c = ws.charts;
    u.load('address'); c.load('items/name');
    await ctx.sync();
    if ((!u.isNullObject && bare(u.address) !== addr || c.items.length > charts) && !await UI.approve({ title: `Delete the sheet “${name}”?`, yes: 'Delete', note: 'It now holds more than what this step added.' })) return false;
    ws.delete();
    await ctx.sync();
  });

  /* ---------- context and quotes ---------- */
  async function selected(ctx) {
    const ws = ctx.workbook.worksheets.getActiveWorksheet(), chart = ctx.workbook.getActiveChartOrNullObject();
    ws.load('name'); chart.load('name');
    const used = ws.getUsedRangeOrNullObject(true);
    used.load('address');
    await ctx.sync();
    const out = { refs: [], cells: 0, sheet: ws.name, chart: chart.isNullObject ? undefined : chart.name, sheetEmpty: used.isNullObject, used: used.isNullObject ? null : bare(used.address) };
    try {
      const areas = ctx.workbook.getSelectedRanges();
      areas.load('address,cellCount');
      await ctx.sync();
      out.refs = areas.address.split(/,(?=(?:[^']*'[^']*')*[^']*$)/).map(a => quote(split(a)[0] || ws.name) + '!' + bare(a));
      out.cells = areas.cellCount;
    } catch { /* a chart or a picture is selected, not cells */ }
    return out;
  }
  const selection = () => run(async ctx => { const s = await selected(ctx); return { ...s, label: s.refs.join(', ') || s.chart || 'Nothing selected' }; });

  /* The selected areas with their content, to attach to a message */
  const quoteSelection = () => run(async ctx => content(ctx, (await selected(ctx)).refs));
  const quoteCells = (name, areas) => run(ctx => content(ctx, areas.map(a => quote(name) + '!' + bare(a))));
  async function content(ctx, refs) {
    const out = [];
    for (const ref of refs) {
      const [name, a] = split(ref), ws = ctx.workbook.worksheets.getItem(name);
      let r = ws.getRange(a);
      const used = r.getUsedRangeOrNullObject(true);  // a whole column becomes its filled part
      used.load('address,cellCount');
      await ctx.sync();
      if (used.isNullObject) { out.push({ ref, empty: true, preview: '(empty range)' }); continue; }
      r = used;
      const whole = used.cellCount <= 400;
      if (!whole) r = used.getCell(0, 0).getResizedRange(9, 9).getIntersection(used);
      r.load('text,values,formulas');
      await ctx.sync();
      out.push({
        ref, filled: quote(name) + '!' + bare(used.address), cells: used.cellCount, values: r.values, first_rows_only: whole ? undefined : true,
        formulas: r.formulas.some(x => x.some(f => String(f)[0] === '=')) ? r.formulas : undefined,
        preview: r.text.slice(0, 2).map(x => x.filter(Boolean).slice(0, 4).join(' · ')).filter(Boolean).join('\n'),
      });
    }
    return out;
  }

  const KIND = { months: 'month_table', list: 'list' };
  const context = () => run(async ctx => {
    ctx.workbook.load('name');
    const s = await selected(ctx);
    return { workbook: ctx.workbook.name, active_sheet: s.sheet, sheet_used_range: s.used, selection: s.refs, selected_chart: s.chart, today: iso(new Date()), auto_tables: store().jobs.filter(j => !j.kind).map(j => ({ name: j.name, table: j.table, mode: j.mode })), auto_ranges: store().jobs.filter(j => j.kind).map(j => ({ name: j.name, kind: KIND[j.kind], address: j.ref })) };
  });

  /* ---------- reading ---------- */
  /* Formulas of a range. Cells that hold the same formula (copied down or across) are one block */
  function blocks(r) {
    const done = [], at = (i, j) => colName(r.columnIndex + j) + (r.rowIndex + i + 1);
    let above = new Map();
    r.formulasR1C1.forEach((row, i) => {
      const here = new Map();
      for (let j = 0; j < row.length; j++) {
        if (!isF(r.formulas[i][j]) || r.formulas[i][j] === r.values[i][j]) continue;
        const from = j; while (j + 1 < row.length && row[j + 1] === row[from]) j++;
        const key = `${from}:${j}:${row[from]}`, b = above.get(key) || { from: [i, from], f: r.formulas[i][from] };
        if (!above.has(key)) done.push(b);
        b.to = [i, j]; here.set(key, b);
      }
      above = here;
    });
    return done.map(b => { const a = at(...b.from), z = at(...b.to); return { ...b, cells: a === z ? a : a + ':' + z }; });
  }
  /* How cells look, for Claude: per property the cells that differ from a plain sheet */
  const hex = c => typeof c === 'number' ? '#' + [c & 255, c >> 8 & 255, c >> 16 & 255].map(x => x.toString(16).padStart(2, '0')).join('').toUpperCase() : c === 'none' ? 'none' : undefined;
  const SEEN = { numberFormat: v => v !== 'General' && v, bold: v => v, italic: v => v, underline: v => v, strike: v => v, name: v => v, size: v => v, color: v => v !== 0 && hex(v), fill: v => v !== 'none' && hex(v),
    align: v => ({ '-4131': 'Left', '-4108': 'Center', '-4152': 'Right' })[v], wrap: v => v, columnWidth: v => Math.round(v * 10) / 10, columnHidden: v => v, rowHidden: v => v };
  const seen = (r, looks) => Object.fromEntries(Object.entries(looks).map(([k, all]) => [k, Object.fromEntries(all.map(([i, j, rows, columns, v]) => [`${colName(r.columnIndex + j)}${r.rowIndex + i + 1}` + (rows * columns > 1 ? `:${colName(r.columnIndex + j + columns - 1)}${r.rowIndex + i + rows}` : ''), v == null ? null : SEEN[k](v)]).filter(([, v]) => v))]).filter(([, o]) => Object.keys(o).length));
  const ops = {
    overview: () => run(async ctx => {
      const sheets = ctx.workbook.worksheets, tables = ctx.workbook.tables, names = ctx.workbook.names;
      sheets.load('items/name,items/visibility,items/protected,items/filter'); tables.load('items/name'); names.load('items/name,items/formula,items/visible');
      await ctx.sync();
      const S = sheets.items.map(s => { const u = s.getUsedRangeOrNullObject(true), c = s.charts, x = s.shapes; u.load('address'); c.load('items/name'); x.load('items/name'); return [s, u, c, x]; }), P = ctx.workbook.pivotTables; P.load('items/name,items/cells');
      const T = tables.items.map(t => { const r = t.getRange(); r.load('address'); return [t, r]; });
      await ctx.sync();
      return {
        sheets: S.map(([s, u, c, x]) => ({ name: s.name, used: u.isNullObject ? 'empty' : bare(u.address), visibility: s.visibility, charts: c.items.map(x => x.name), shapes: x.items.length ? x.items.map(y => y.name) : undefined, protected: s.protected || undefined, filter: s.filter || undefined })),
        tables: T.map(([t, r]) => ({ name: t.name, address: r.address })),
        pivot_tables: P.items.length ? P.items.map(p => ({ name: p.name, address: p.cells })) : undefined,
        names: names.items.filter(n => n.visible && !n.name.startsWith('AutoRange_') && /![$A-Z]/i.test(n.formula) && !/#REF!|\[/.test(n.formula)).slice(0, 80).map(n => `${n.name} ${n.formula}`),
      };
    }),
    read: a => run(async ctx => {
      const r = range(ctx, a).getUsedRangeOrNullObject(true);
      r.load('address,rowCount,columnCount,rowIndex,columnIndex');
      await ctx.sync();
      if (r.isNullObject) return { address: a.range, empty: true };
      if (r.rowCount * r.columnCount > READ_MAX) throw new Error(`${bare(r.address)} has ${r.rowCount * r.columnCount} cells; read at most ${READ_MAX} at a time.`);
      r.load('values,formulas,formulasR1C1');
      const looks = a.formats && r.getLooks(Object.keys(SEEN));
      await ctx.sync();
      return { address: r.address, formats: looks ? seen(r, looks.value) : undefined, values: r.values.map(row => row.slice(0, row.findLastIndex(v => !isBlank(v)) + 1)), formulas: Object.fromEntries(blocks(r).map(b => [b.cells, b.f])) };
    }),
    search: a => run(async ctx => {
      const ws = ctx.workbook.worksheets, want = a.text.trim().toUpperCase();
      ws.load('items/name,items/visibility');
      await ctx.sync();
      const sheets = ws.items.filter(x => a.sheet ? x.name.toLowerCase() === a.sheet.toLowerCase() : x.visibility === 'Visible');
      if (!sheets.length) throw new Error(`There is no sheet named ${a.sheet}`);
      const hits = [], count = {}, error = /^#([A-Z/0-9]+[!?]?)?$/.test(want);  // '#REF!', or '#' for every error. Excel finds these at once
      let total = 0;
      for (const s of sheets) {
        const had = total, found = error ? ['Formulas', 'Constants'].map(k => s.findErrorsOrNullObject(k)) : [s.findAllOrNullObject(a.text)];
        await ctx.sync();
        for (const r of found.filter(x => !x.isNullObject)) {
          if (!error) total += r.cellCount;
          if (!error && hits.length >= 100) continue;
          const parts = [];
          let left = error ? 100000 : 100 - hits.length;
          for (const x of r.items) {
            if (left <= 0) break;
            const rows = Math.min(x.rowCount, Math.ceil(left / x.columnCount)), p = s.getRangeByIndexes(x.rowIndex, x.columnIndex, rows, x.columnCount);
            p.load('values,formulas,formulasR1C1,rowIndex,columnIndex'); parts.push(p); left -= rows * x.columnCount;
          }
          await ctx.sync();
          const add = h => { if (hits.length < 100) hits.push(h); }, at = quote(s.name) + '!';
          for (const p of parts) {
            if (error) for (const b of blocks(p)) {
              const got = p.values.slice(b.from[0], b.to[0] + 1).flatMap(row => row.slice(b.from[1], b.to[1] + 1)).filter(v => want === '#' ? String(v)[0] === '#' : v === want);
              total += got.length;
              if (got.length) add({ cells: at + b.cells, count: got.length, value: got[0], formula: b.f });
            }
            p.values.forEach((row, i) => row.forEach((v, j) => {
              const f = p.formulas[i][j];
              if (error && (isF(f) || want !== '#' && v !== want)) return;
              total += error;
              add({ cell: `${at}${colName(p.columnIndex + j)}${p.rowIndex + i + 1}`, value: v, formula: isF(f) ? f : undefined });
            }));
          }
        }
        if (total > had) count[s.name] = total - had;
      }
      const hidden = a.sheet ? [] : ws.items.filter(x => x.visibility !== 'Visible').map(x => x.name);
      return { total, count_by_sheet: count, hits, hidden_sheets_not_searched: hidden.length ? hidden : undefined };
    }),
    /* For another workbook that copies cells from this one. Results instead of formulas, and text stays text */
    to_copy: a => run(async ctx => {
      const all = range(ctx, a), used = all.getUsedRangeOrNullObject(true);
      all.load('rowIndex,columnIndex'); used.load('rowIndex,columnIndex,rowCount,columnCount');
      await ctx.sync();
      if (used.isNullObject) throw new Error(`${a.range} is empty`);
      const rows = used.rowIndex + used.rowCount - all.rowIndex, cols = used.columnIndex + used.columnCount - all.columnIndex;  // from the first cell that was asked for, so that nothing moves up
      if (rows * cols > COPY_MAX) throw new Error(`${a.range} has ${(rows * cols).toLocaleString('en-GB')} cells; copy at most ${COPY_MAX.toLocaleString('en-GB')} at a time.`);
      const r = all.getCell(0, 0).getResizedRange(rows - 1, cols - 1), looks = r.getLooks(['numberFormat']);
      r.load('values,address');
      await ctx.sync();
      return { address: r.address, values: r.values.map(row => row.map(v => /^#[A-Z0-9/]+[!?]?$/.test(v) ? v : asText(v))), looks: looks.value };
    }),
    look: a => run(async ctx => {
      const [s, r] = split(a.range || 'A1:N35'), ws = sheet(ctx, s || a.sheet);
      const png = a.chart ? ws.charts.getItem(a.chart).getImage() : ws.getRange(r).getImage();
      await ctx.sync();
      return { png: png.value };
    }),

    /* ---------- writing ---------- */
    write: a => run(async ctx => {
      const [s, c] = split(a.cell), width = Math.max(...a.values.map(r => r.length));
      const values = a.values.map(r => Array.from({ length: width }, (_, i) => r[i] === undefined ? null : r[i]));
      const [ws, isNew] = await sheetOrNew(ctx, s || a.sheet);
      const r = ws.getRange(c).getCell(0, 0).getResizedRange(values.length - 1, width - 1);
      r.load('address,rowIndex,columnIndex'); ws.load('name');
      const before = await snapshot(ctx, r);
      const ref = quote(ws.name) + '!' + bare(r.address);
      const diff = [];
      values.forEach((row, i) => row.forEach((v, j) => {
        const old = before.cells[i][j];
        if (v !== null && !isBlank(old) && String(old) !== String(v)) diff.push({ cell: colName(r.columnIndex + j) + (r.rowIndex + i + 1), before: old, after: v });
      }));
      if (diff.length && !await UI.approve({ title: `Overwrite ${diff.length} cell${diff.length > 1 ? 's' : ''} with data?`, safe: true, ref, diff: diff.slice(0, 4), more: Math.max(0, diff.length - 4) }))
        return { written: false, reason: 'The user declined to overwrite existing data.' };
      const fill = async () => {
        r.formulas = values;
        if (a.looks && before.looks.numberFormat.every(b => b[4] === 'General')) r.setLooks(a.looks);  // copied from another workbook
        try { await ctx.sync(); } catch (e) { putBack(r, before); await ctx.sync().catch(() => {}); throw e; }  // e.g. one formula is refused, and the cells before it are written
      };
      await (values.length * width > 500 ? quiet(ctx, fill) : fill());
      r.load('values,formulas');
      await ctx.sync();
      const errors = [];
      r.values.forEach((row, i) => row.forEach((v, j) => { if (typeof v === 'string' && /^#[A-Z0-9/]+[!?]?$/.test(v)) errors.push(colName(r.columnIndex + j) + (r.rowIndex + i + 1) + ' ' + v); }));
      const name = ws.name, addr = bare(r.address), after = r.formulas;
      UI.changed({ text: isNew ? 'Created' : 'Updated', ref, size: 2 * values.length * width, undo: () => isNew ? dropSheet(name, addr) : restore(name, addr, before, after) });
      return { written: true, address: ref, errors, first_rows: r.values.slice(0, 5) };
    }),

    format: a => run(async ctx => {
      const r = range(ctx, a), look = { bold: a.bold, italic: a.italic, name: a.font_name, size: a.font_size, color: a.font_color, fill: a.fill, numberFormat: a.number_format, align: a.align, wrap: a.wrap, columnWidth: a.column_width, underline: a.underline, strike: a.strikethrough, valign: a.vertical_align, indent: a.indent, rowHeight: a.row_height };
      for (const k in look) if (look[k] == null || look[k] === '') delete look[k];
      r.load('address,cellCount');
      await ctx.sync();
      const before = r.cellCount <= 5000 ? r.getLooks([...new Set([...Object.keys(look), ...(a.border ? ['borders'] : []), ...(a.autofit ? ['columnWidth'] : [])])]) : null;
      r.look(look);
      const line = a.border_style || 'thin';
      if (a.border) for (const edge of { none: ['all'], all: ['all'], bottom: ['EdgeBottom'], top: ['EdgeTop'], left: ['EdgeLeft'], right: ['EdgeRight'], outline: ['EdgeTop', 'EdgeBottom', 'EdgeLeft', 'EdgeRight'] }[a.border])
        a.border === 'none' ? r.border(edge, 'None') : r.border(edge, { double: 'Double', dotted: 'Dotted' }[line] || 'Continuous', a.border_color || '#BFBFBF', { medium: 'Medium', thick: 'Thick' }[line]);
      if (a.autofit) r.autofitColumns();
      if (a.freeze_rows) r.worksheet.freezeRows(a.freeze_rows);
      await ctx.sync();
      const [name, addr] = split(r.address);
      UI.changed({ text: 'Formatted', ref: refOf(r.address), undo: before && (() => run(async c2 => { c2.workbook.worksheets.getItem(name).getRange(addr).setLooks(before.value); await c2.sync(); })) });
      return { ok: true };
    }),

    chart: a => run(async ctx => {
      const ws = sheet(ctx, a.sheet);
      let c = ws.charts.getItemOrNullObject(a.name);
      c.load('name,chartType'); ws.load('name');
      await ctx.sync();
      const exists = !c.isNullObject, name = ws.name, type = a.type || (exists ? c.chartType : '');
      if (a.delete) {
        if (!exists) throw new Error('There is no chart with this name on the sheet.');
        if (!await UI.approve({ title: `Delete chart “${a.name}”?`, yes: 'Delete', note: 'This cannot be undone.' })) return { deleted: false, reason: 'The user declined.' };
        c.delete(); await ctx.sync();
        UI.changed({ text: `Deleted chart “${a.name}”` });
        return { deleted: true };
      }
      if (!exists) {
        if (!a.source || !a.type) throw new Error('A new chart needs type and source.');
        const [s, r] = split(a.source);
        c = ws.charts.add(a.type, sheet(ctx, s || a.source_sheet || name).getRange(r), a.series_by || 'Auto');
        c.set({ name: a.name });
      } else {
        if (a.type) c.set({ chartType: a.type });
        if (a.source) { const [s, r] = split(a.source); c.setData(sheet(ctx, s || a.source_sheet || name).getRange(r), a.series_by || 'Auto'); }
      }
      if (a.title) c.set({ title: a.title, titleSize: 13, titleBold: true });
      if (a.position) c.setPosition(...bare(a.position).split(':'));
      if (a.legend) c.set(a.legend === 'none' ? { legend: false } : { legendPosition: a.legend });
      const round = /^(Pie|Doughnut)/.test(type);
      if ('gridlines' in a && !round) c.set({ gridlines: a.gridlines });
      if (a.axis_format && !round) c.set({ axisFormat: a.axis_format });
      if (!round) c.set(Object.fromEntries([['axis_min', 'axisMin'], ['axis_max', 'axisMax'], ['value_title', 'valueTitle'], ['category_title', 'categoryTitle']].filter(([k]) => k in a).map(([k, p]) => [p, a[k]])));
      c.series.load('items/name');
      await ctx.sync();
      c.series.items.forEach((s, i) => {
        const o = a.series?.[i] || {};
        if (o.type) s.set({ chartType: o.type });
        if (o.secondary_axis) s.set({ axisGroup: 'Secondary' });
        if (o.name) s.set({ name: o.name });
        if (o.trendline != null) s.set({ trendline: o.trendline });
        if (o.color) s.set({ [/Line|Scatter/.test(o.type || type) ? 'line' : 'fill']: o.color });
        if ('labels' in a) { s.set({ labels: a.labels }); if (a.labels && a.label_format) s.set({ labelFormat: a.label_format }); }
      });
      if (a.gap_width != null) c.set({ gapWidth: a.gap_width });
      await ctx.sync();
      UI.changed({
        text: `${exists ? 'Changed' : 'Added'} chart “${a.title || a.name}”`, ref: a.position ? quote(name) + '!' + bare(a.position) : null,
        undo: exists ? null : () => run(async c2 => { c2.workbook.worksheets.getItem(name).charts.getItem(a.name).delete(); await c2.sync(); }),
      });
      return { ok: true, sheet: name, series: c.series.items.map(s => s.name) };
    }),

    /* ---------- loading query results into tables ---------- */
    params: async a => { await readSetup(); return addParams(a.sql, a.params || []); },
    load_start: a => { loads[a.load] = { ...a, data: [] }; Auto.writing(a.job.key); },
    load_rows: a => { loads[a.load].data.push(...a.rows); },
    load_drop: a => { delete loads[a.load]; },
    load_end: a => { const l = loads[a.load]; delete loads[a.load]; return l.job.kind ? kit.fillRange(l, l.job).catch(e => { Auto.stopped(l.job.key, e.stop); throw e; }) : inTurn(() => l.job.key && !l.job.create ? fillTable(l, l.job) : placeTable(l, l.job)); },

    /* ---------- auto tables, for Claude ---------- */
    auto_list: async () => {
      await readSetup();
      const s = store(), params = [];
      for (const p of s.params) params.push({ ...p, value_today: await resolve(p).then(r => r.value, e => 'Error: ' + e.message), used_by: s.jobs.filter(j => paramNames(j.sql).includes(p.name)).map(j => j.name) });
      const clean = ({ key, tableId, by, seen, heads, ref, labels, ...j }) => ({ ...j, at: j.at ? new Date(j.at).toLocaleString('sv') : 'never run', used: undefined, last_params: j.used }), at = await XL.ranges.places(s.jobs.filter(j => j.kind));
      return { auto_tables: s.jobs.filter(j => !j.kind).map(clean), auto_ranges: s.jobs.filter(j => j.kind).map(j => ({ ...clean(j), kind: KIND[j.kind], address: at[j.key] || 'its cells are gone' })), params };
    },
    auto_find: async a => {
      await readSetup();
      const jobs = store().jobs, pick = a.names?.length ? a.names.map(n => jobs.find(j => j.name === n || j.table === n) || n) : jobs;
      const lost = pick.filter(x => typeof x === 'string');
      if (lost.length || !pick.length) throw new Error(lost.length ? `No auto table or auto range named: ${lost.join(', ')}` : 'This workbook has no auto tables or auto ranges.');
      return pick;
    },
    auto_save: async a => {
      const all = await listTables(), t = all.find(x => x.name === a.table);
      if (!t) throw new Error(`There is no Excel table named ${a.table}. Use databricks_to_excel to create a new one.`);
      const twice = a.columns.find((c, i) => a.columns.indexOf(c) !== i);
      if (twice) throw new Error(`The query returns two columns named ${twice}. Give one of them another name with AS.`);
      const map = { ...autoMap(a.columns, t.headers), ...(a.map || {}) }, keys = a.keys || [];
      const wrong = Object.values(map).filter(h => h && !t.headers.includes(h));
      if (wrong.length) throw new Error(`Not a header of ${t.name}: ${wrong.join(', ')}. Headers: ${t.headers.join(', ')}`);
      if (!Object.values(map).some(Boolean)) throw new Error(`No query column matches a header, so give 'map'. Headers: ${t.headers.join(', ')}`);
      if (a.mode === 'key' && (!keys.length || keys.some(k => !Object.values(map).includes(k)))) throw new Error("Mode 'key' needs 'keys': table headers that are filled by the query.");
      await readSetup();
      const old = store().jobs.find(j => tableOf(all, j) === t);
      const job = await saveJob({ key: old?.key || newKey(), name: a.name, table: t.name, sql: a.sql, map, mode: a.mode, keys });
      UI.changed({ text: `${old ? 'Changed' : 'Set up'} auto table “${job.name}”`, undo: () => old ? saveJob(setupOf(old)) : forget(job.key) });
      return { saved: true, map, not_loaded: a.columns.filter(c => !map[c]), kept_as_is: t.headers.filter(h => !Object.values(map).includes(h)) };
    },
    auto_remove: async a => {
      const [job] = await ops.auto_find({ names: [a.name] }), back = await unlink(job);
      UI.changed({ text: `Unlinked “${job.name}”. The data stays`, undo: back });
      return { removed: true };
    },
  };
  const loads = {};
  const queue = () => { let last = Promise.resolve(); return work => { const p = last.then(work); last = p.catch(() => {}); return p; }; }, inTurn = queue();  // one table at a time
  const refOf = a => { const [s, r] = split(a); return quote(s) + '!' + r; };

  /* ---------- saved with the workbook: auto tables and their shared parameters ---------- */
  const store = () => { const s = Excel.settings.get(); return { jobs: s.jobs || [], params: s.params || [] }; };
  const readSetup = () => Excel.settings.read();
  /* Several people can have the file open, each with a pane of their own. So read again what is in the workbook, and change only what this is about. One change at a time */
  let saving = Promise.resolve();
  const change = edit => { const p = saving.then(async () => { await readSetup(); const s = store(); edit(s); await Excel.settings.set(s); }); saving = p.catch(() => {}); return p; };
  /* An auto table is its setup, which people make, and its last run. An auto range (kind: 'months' or 'list', see ranges.js) also has what that run found: its place, names and headings.
     Both are in jobs: older versions of the add-in keep only what they know, and they find no table for a range, so they write nothing */
  const setupOf = ({ rows, at, used, by, ref, seen, heads, ...setup }) => setup, runOf = ({ rows, at, used, by, kind, ref, seen, heads }) => ({ rows, at, used, by, ...(kind ? { ref, seen, heads } : {}) });
  /* The table of an auto table, by name. When the user has renamed it: by the mark that is left on it below. A copied sheet has the same mark on its table, so the name goes first */
  const tableOf = (tables, job) => tables.find(t => t.name === job.table && (t.mark === job.key || !store().jobs.some(j => j.key === t.mark))) || tables.find(t => t.mark === job.key);
  const mark = jobs => run(async ctx => {
    const all = ctx.workbook.tables;
    all.load('items/name,items/mark');
    await ctx.sync();
    for (const j of jobs) { const t = !j.create && !j.kind && tableOf(all.items, j); if (t && t.mark !== j.key) t.mark = j.key; }
    await ctx.sync();
  }).catch(() => {});  // e.g. a protected sheet: then the table is only found by its name
  /* A new auto table, or the key of one and what changes. The rest stays as it is in the workbook now */
  async function saveJob(job) {
    let saved = null;
    await change(s => {
      const i = s.jobs.findIndex(j => j.key === job.key);
      if (i < 0 && !job.sql) return;  // unlinked by a colleague meanwhile
      saved = { ...s.jobs[i], ...job };
      if (paramNames(saved.sql).some(n => PERIOD[n])) for (const n in PERIOD) if (!s.params.some(p => p.name === n)) s.params.push({ name: n, type: 'date', value: PERIOD[n] });  // both, also when the query uses one of them
      i < 0 ? s.jobs.push(saved) : s.jobs[i] = saved;
    });
    if (saved) await mark([saved]);
    return saved;
  }
  const PERIOD = { from_date: 'prev_month_start', to_date: 'prev_month_end' };  // the shared data period starts as last month
  /* Gives what puts it back */
  const unlink = async job => { if (job.kind) { const was = await kit.dropRange(job); return () => kit.restoreRange(was); } await forget(job.key); return () => saveJob(job); };
  const forget = key => change(s => { s.jobs = s.jobs.filter(j => j.key !== key); });
  const saveParam = (...list) => change(s => { for (const p of list) { const i = s.params.findIndex(x => x.name === p.name); i < 0 ? s.params.push(p) : s.params[i] = p; } });

  const NOISE = /'(?:[^'\\]|\\.|'')*'|"(?:[^"\\]|\\.)*"|`[^`]*`|--[^\n]*|\/\*[\s\S]*?\*\//g;
  const paramNames = sql => [...new Set([...sql.replace(NOISE, ' ').matchAll(/(^|[^:\w\])])\s*:([A-Za-z_]\w*)/g)].map(m => m[2]))];

  const iso = d => `${d.getFullYear()}-${String(d.getMonth() + 1).padStart(2, '0')}-${String(d.getDate()).padStart(2, '0')}`;
  const DATES = {
    today: ['Today', (y, m, d) => [y, m, d]], yesterday: ['Yesterday', (y, m, d) => [y, m, d - 1]],
    week_start: ['Monday this week', (y, m, d, w) => [y, m, d - w]], prev_week_start: ['Monday last week', (y, m, d, w) => [y, m, d - w - 7]],
    prev_week_end: ['Sunday last week', (y, m, d, w) => [y, m, d - w - 1]],
    month_start: ['First day of this month', (y, m) => [y, m, 1]], prev_month_start: ['First day of last month', (y, m) => [y, m - 1, 1]],
    prev_month_end: ['Last day of last month', (y, m) => [y, m, 0]], year_start: ['First day of this year', y => [y, 0, 1]],
    // "to date" periods end yesterday, so on the 1st they still point at the period that just ended
    mtd_start: ['First day of yesterday’s month', (y, m, d) => [y, d === 1 ? m - 1 : m, 1]], ytd_start: ['First day of yesterday’s year', (y, m, d) => [m === 0 && d === 1 ? y - 1 : y, 0, 1]],
  };
  /* value: a DATES key, "cell:Sheet!B1", or a fixed value */
  async function resolve(p) {
    let v = p.value;
    if (typeof v === 'string' && v.startsWith('cell:')) {
      v = await run(async ctx => { const r = range(ctx, { range: v.slice(5) }).getCell(0, 0); r.load('values'); await ctx.sync(); return r.values[0][0]; });
      if (p.type === 'date' && typeof v === 'number') { const d = new Date(Math.round((v - 25569) * 864e5)); v = d.toISOString().slice(0, 10); }
    } else if (p.type === 'date' && DATES[v]) {
      const n = new Date();
      v = iso(new Date(...DATES[v][1](n.getFullYear(), n.getMonth(), n.getDate(), (n.getDay() + 6) % 7)));
    }
    if (isBlank(v)) throw new Error(`Parameter “${p.name}” has no value`);
    if (p.type === 'date' && !/^\d{4}-\d\d-\d\d$/.test(v)) throw new Error(`Parameter “${p.name}” must be a date, but it is “${v}”`);
    if (p.type === 'number' && isNaN(v)) throw new Error(`Parameter “${p.name}” must be a number, but it is “${v}”`);
    return { name: p.name, type: p.type, value: p.type === 'number' ? Number(v) : String(v) };
  }
  const resolveDate = v => resolve({ name: 'date', type: 'date', value: v }).then(r => r.value);
  async function resolveFor(sql, all = store().params) {
    const out = [];
    for (const n of paramNames(sql)) {
      const p = all.find(x => x.name === n);
      if (!p) throw new Error(`Parameter “${n}” has no value`);
      out.push(await resolve(p));
    }
    const day = n => out.find(p => p.name === n)?.value;
    if (day('from_date') > day('to_date')) throw new Error('The start date is after the end date. Change the data period');
    return out;
  }
  async function addParams(sql, given) {
    for (const p of given) {
      const old = store().params.find(x => x.name === p.name), next = { name: p.name, type: p.type || 'text', value: p.value };
      if (old && old.type === next.type && String(old.value) === String(next.value)) continue;
      await resolve(next);
      await saveParam(next);
      if (old) UI.changed({ text: `Changed parameter “${p.name}” from ${sayParam(old)} to ${sayParam(next)}`, undo: () => saveParam(old) });
    }
    return resolveFor(sql);
  }
  const sayParam = p => DATES[p.value]?.[0] || String(p.value).replace(/^cell:/, 'cell ');

  /* ---------- tables ---------- */
  const listTables = () => run(async ctx => {
    const t = ctx.workbook.tables;
    t.load('items/name,items/mark,items/showHeaders');
    await ctx.sync();
    const L = t.items.filter(x => x.showHeaders).map(x => { const h = x.getHeaderRowRange(), s = x.worksheet; h.load('values'); s.load('name'); return [x, h, s]; });
    await ctx.sync();
    let here = [];
    try { const cur = ctx.workbook.getActiveCell().getTables(); cur.load('items/name'); await ctx.sync(); here = cur.items.map(c => c.name); } catch { /* a chart or a picture is selected, not cells */ }
    return L.map(([x, h, s]) => ({ name: x.name, mark: x.mark, sheet: s.name, headers: h.values[0].map(String), selected: here.includes(x.name) }));
  });
  /* What the table holds now, to compare with what a query returns */
  const tableSample = name => run(async ctx => {
    const t = ctx.workbook.tables.getItem(name), h = t.getHeaderRowRange(), b = t.getDataBodyRange();
    h.load('values'); b.load('rowCount'); await ctx.sync();
    const w = h.values[0].length, top = b.getCell(0, 0).getResizedRange(Math.min(b.rowCount, 200) - 1, w - 1); top.load('values,formulas'); await ctx.sync();
    return Object.fromEntries(h.values[0].map((n, j) => [String(n), { formula: String(top.formulas[0][j])[0] === '=', values: top.values.map(r => r[j]).filter(v => !isBlank(v)) }]));
  });
  const addColumns = (table, names, tell = c => UI.changed(c)) => run(ctx => quiet(ctx, async () => {
    const t = ctx.workbook.tables.getItem(table), all = t.getRange(), side = all.getColumnsAfter(names.length).getUsedRangeOrNullObject(true);
    all.load('rowIndex,rowCount,columnIndex,columnCount'); side.load('address');
    await ctx.sync();
    const w = all.columnCount, right = all.columnIndex + w, top = all.rowIndex, end = top + all.rowCount, areas = t.worksheet.getRange(`${top + 1}:${end}`).getMergedAreasOrNullObject();
    await ctx.sync();
    const merged = areas.isNullObject ? [] : areas.items.filter(m => m.columnIndex >= right);
    const free = side.isNullObject && !merged.some(m => m.columnIndex < right + names.length), part = r => r.getCell(0, w).getResizedRange(0, names.length - 1);  // a table cannot grow over merged cells, not even empty ones
    if (!free && merged.some(m => m.rowIndex < top || m.rowIndex + m.rowCount > end)) throw new Error(`There is no room beside table ${table}: merged cells there go on above or below the table. Unmerge or move them, then try again.`);  // only a part of them would move, and Excel may unmerge them without asking, as below a table
    if (free) t.resize(all.getResizedRange(0, names.length));
    else names.forEach(() => t.addColumn());  // moves what stands beside the table
    part(t.getHeaderRowRange()).values = [names.map(asText)];
    names.forEach((_, k) => { t.getDataBodyRange().getColumn(w + k).numberFormat = 'General'; });
    await ctx.sync();
    tell({ text: `Added to table ${table}: ${names.join(', ')}`, undo: () => run(c2 => quiet(c2, async () => {
      const x = c2.workbook.tables.getItem(table), now = x.getRange(); now.load('columnCount'); await c2.sync();
      if (free && now.columnCount === w + names.length) { x.resize(now.getResizedRange(0, -names.length)); now.getColumn(w).getResizedRange(0, names.length - 1).clear(); }  // in this order: inside a table Excel gives an empty header a name again
      else for (const n of names) x.deleteColumn(n);
      await c2.sync();
    })) });
  }));
  const norm = s => String(s).normalize('NFD').replace(/[\u0300-\u036f]/g, '').replace(/đ/gi, 'd').toLowerCase().replace(/[^a-z0-9]/g, '');
  /* query column -> table header, by name; null = not loaded */
  const autoMap = (cols, headers) => Object.fromEntries(cols.map(c => [c, headers.find(h => norm(h) === norm(c)) ?? null]));

  const formatFor = (kind, name, col) => {
    if (kind === 'text') return 'General';  // not '@': a formula typed in a column next to it would then show as text
    if (kind === 'date') return 'dd/mm/yyyy';
    if (kind === 'datetime') return 'dd/mm/yyyy hh:mm';
    if (/(^|_)(id|code|key|year|month|week|yyyymm|ma|nam|thang|sku)(_|$)/i.test(name)) return 'General';
    return col.every(v => v === '' || Number.isInteger(v)) ? '#,##0' : '#,##0.00';
  };
  const newKey = () => Date.now().toString(36) + Math.random().toString(36).slice(2, 6);

  /* "Top SKU 2026" -> Top_SKU_2026: letters, digits and _ only, and not like a cell address */
  const tableName = s => { const n = s.normalize('NFC').replace(/[^\p{L}\p{N}_]+/gu, '_').replace(/^_+|_+$/g, '') || 'Data'; return /^\d/.test(n) || /^[a-z]{1,3}\d+$/i.test(n) || /^[rc]\d*(c\d*)?$/i.test(n) ? `_${n}` : n; };
  /* New table for a query result, saved as an auto table */
  const placeTable = (l, job) => run(async ctx => {
    if (job.create) {
      const take = l.columns.map((c, i) => [c, i]).filter(([c]) => job.map[c]);
      l = { ...l, columns: take.map(([c]) => c), kinds: take.map(([, i]) => l.kinds[i]), data: l.data.map(r => take.map(([, i]) => r[i])) };
      if (!l.data.length) return { rows: 0, written: false, note: 'The query returned no rows, so the table was not created' };
    }
    const seen = new Set(), head = l.columns.map(k => { const c = job.map?.[k] || k; let n = c; for (let i = 2; seen.has(n.toLowerCase()); i++) n = `${c}_${i}`; seen.add(n.toLowerCase()); return n; });
    if (job.mode === 'key' && (!job.keys?.length || job.keys.some(k => !head.includes(k)))) throw new Error(`To replace the same period, choose key columns that the query returns: ${head.join(', ')}`);
    const base = (job.name || 'Data').replace(/[\\/?*[\]:']/g, ' ').trim().slice(0, 28) || 'Data';
    let ws, created = false;
    if (job.sheet) [ws, created] = await sheetOrNew(ctx, job.sheet);
    else {
      ctx.workbook.worksheets.load('items/name');
      await ctx.sync();
      const taken = new Set(ctx.workbook.worksheets.items.map(s => s.name.toLowerCase()));
      let name = base;
      for (let i = 2; taken.has(name.toLowerCase()); i++) name = `${base} ${i}`;
      ws = ctx.workbook.worksheets.add(name); created = true;
    }
    const area = ws.getRange(split(job.cell || 'A1')[1]).getCell(0, 0).getResizedRange(l.data.length, head.length - 1);
    const there = created ? null : area.getUsedRangeOrNullObject(true), tables = area.getTables();
    area.load('address,cellCount'); ws.load('name'); there?.load('address'); tables.load('items/name');
    await ctx.sync();
    if (tables.items.length) throw new Error(`There is no room at ${refOf(area.address)}: it would run into table ${tables.items[0].name}. Choose another cell or sheet`);
    let before = null, t;
    const full = there && !there.isNullObject, name = ws.name, addr = bare(area.address);
    if (full) {
      if (!await UI.approve({ title: 'Overwrite the data in this area?', safe: area.cellCount <= UNDO_MAX, ref: refOf(area.address), note: `“${job.name}” needs ${l.data.length + 1} rows here.` })) return { rows: 0, written: false, reason: 'The user declined to overwrite existing data.' };
      if (area.cellCount <= UNDO_MAX) before = await snapshot(ctx, area);
    }
    const clearArea = async (c, w) => {  // take the table away and put back what was there
      const r = w.getRange(addr), l = r.getTables(); l.load('items/name'); await c.sync();
      l.items.forEach(x => x.delete()); r.clear();
      if (before) putBack(r, before);
      await c.sync();
    };
    await quiet(ctx, async () => {
      try {
        t = ws.tables.add(area, true);
        t.getHeaderRowRange().values = [head.map(asText)];
        t.style = 'TableStyleLight1';
        t.getHeaderRowRange().look({ fill: '#1F4E79', color: '#FFFFFF', bold: true });
        const body = t.getDataBodyRange();
        head.forEach((c, j) => { body.getColumn(j).numberFormat = formatFor(l.kinds[j], c, l.data.map(r => r[j])); });
        await writeCols(ctx, body, 0, head.map((_, j) => j), l.data.map(r => r.map(asText)));
        await fit(ctx, [t.getRange()]);
        if (!job.sheet) ws.freezeRows(1);
        if (job.create && job.table) t.name = job.table;
        t.load('name');
        await ctx.sync();
        if (!job.create) { t.name = tableName(job.name || base); t.load('name'); await ctx.sync().catch(() => { t.load('name'); return ctx.sync(); }); }  // the name can be taken: then it stays Table12
      } catch (e) {
        await ctx.sync().catch(() => {});  // nothing may still be waiting to be written after this
        await run(async c => {
          const w = c.workbook.worksheets.getItem(name);
          if (created) w.delete(); else await clearArea(c, w);
          await c.sync();
        }).catch(() => {});
        throw e;
      }
    });
    if (!job.sheet) try { ws.activate(); await ctx.sync(); } catch { /* the user is in another workbook meanwhile */ }
    const saved = await saveJob({ key: job.key || newKey(), name: job.name || base, table: t.name, sql: job.sql, map: { ...job.map, ...Object.fromEntries(l.columns.map((c, i) => [c, head[i]])) }, mode: job.mode || 'replace', keys: job.keys || [], create: undefined, rows: l.data.length, at: Date.now(), used: l.used, by: l.by });
    UI.changed({
      text: `Loaded ${l.data.length.toLocaleString('en-GB')} rows into`, ref: refOf(area.address),
      size: before ? area.cellCount : 0, table: saved.key,
      undo: full && !before ? null : async () => {
        if (created) { if (await dropSheet(name, addr) === false) return false; }
        else await run(async c2 => {
          await clearArea(c2, c2.workbook.worksheets.getItem(name));
        });
        await (job.create ? saveJob({ ...job, ...runOf(job) }) : forget(saved.key));
      },
    });
    return { rows: l.data.length, written: true, address: refOf(area.address), table: t.name, mode: saved.mode, keys: saved.keys };
  });

  async function findTable(ctx, job) {
    const all = ctx.workbook.tables;
    all.load('items/name,items/mark');
    await ctx.sync();
    return tableOf(all.items, job);
  }
  const cmp = v => typeof v === 'number' ? String(Math.round(v * 1e6) / 1e6) : String(v).trim();
  const rowKey = (row, cols) => cols.map(k => cmp(row[k] ?? '')).join('\u0001');

  /* ---------- many rows at once ---------- */
  /* Excel recalculates after every single write, which takes minutes in a large workbook. So it waits until the data is in */
  const CALC = 'calculation-before-load';
  async function quiet(ctx, work) {
    const book = ctx.workbook;
    book.load('calculationMode');
    await ctx.sync();
    const mode = book.calculationMode;
    if (mode === 'Manual') return work();
    localStorage.setItem(CALC, mode);  // start() puts it back if the pane was closed halfway
    book.calculationMode = 'Manual';
    try { return await work(); } finally { book.calculationMode = mode; await ctx.sync(); localStorage.removeItem(CALC); }
  }

  /* Rows are arrays with one place per table column; cols says which columns to read or write */
  const neighbours = cols => { const out = []; for (const j of [...cols].sort((a, b) => a - b)) { const r = out.at(-1); r && r.at(-1) === j - 1 ? r.push(j) : out.push([j]); } return out; };
  async function readCols(ctx, body, count, cols, what) {
    const rows = Array.from({ length: count }, () => []), groups = neighbours(cols), step = Math.max(1, Math.floor(PART / cols.length));
    for (let i = 0; cols.length && i < count; i += step) {
      const got = groups.map(g => { const r = body.getCell(i, g[0]).getResizedRange(Math.min(step, count - i) - 1, g.length - 1); r.load(what); return r; });
      await ctx.sync();
      got.forEach((r, k) => r[what].forEach((row, y) => row.forEach((v, x) => { rows[i + y][groups[k][x]] = v; })));
    }
    return rows;
  }
  async function writeCols(ctx, body, at, cols, rows) {
    const step = Math.max(1, Math.floor(PART / cols.length));
    for (let i = 0; cols.length && i < rows.length; i += step) {
      const part = rows.slice(i, i + step);
      for (const g of neighbours(cols)) body.getCell(at + i, g[0]).getResizedRange(part.length - 1, g.length - 1).formulasR1C1 = part.map(r => g.map(j => r[j]));
      await ctx.sync();
    }
  }
  /* The columns to move together below a row: a merged title that is wider than the table would silently be unmerged otherwise */
  async function withMerged(ctx, ws, top, from, count) {
    const used = ws.getUsedRange(); used.load('rowIndex,rowCount'); await ctx.sync();
    const m = ws.getRange(`${top + 1}:${Math.max(top + 1, used.rowIndex + used.rowCount)}`).getMergedAreasOrNullObject();
    await ctx.sync();
    let to = from + count;
    for (let more = !m.isNullObject; more;) {
      more = false;
      for (const { columnIndex: a, columnCount: w } of m.items) if (a < to && a + w > from && (a < from || a + w > to)) { from = Math.min(from, a); to = Math.max(to, a + w); more = true; }
    }
    return [from, to - from];
  }
  /* Give a table another number of rows. Cells below move down only when they are in the way and never move up,
     so formulas that point at cells stay valid. (Never delete all rows of a table here: that crashes Excel.) */
  async function setRows(ctx, t, have, need) {
    const n = need - have, all = t.getRange();
    if (!n) return;
    if (t.list) return t.setRows(need);
    t.load('showTotals'); all.load('rowIndex,rowCount,columnIndex,columnCount');
    const space = all.getRowsBelow(Math.max(n, 0) + 1), below = space.getUsedRangeOrNullObject(true), merged = space.getMergedAreasOrNullObject();
    below.load('rowIndex');
    await ctx.sync();
    const first = Math.min(...(below.isNullObject ? [] : [below.rowIndex]), ...(merged.isNullObject ? [] : merged.items.map(m => m.rowIndex)));  // a table cannot grow over merged cells, not even empty ones
    if (n > 0 && first < Infinity) {
      const gap = first - all.rowIndex - all.rowCount;
      const top = all.rowIndex + all.rowCount, [left, width] = await withMerged(ctx, t.worksheet, top, all.columnIndex, all.columnCount);
      t.worksheet.getRangeByIndexes(top, left, n + Math.min(gap, 1) - gap, width).insert();  // an empty row under the table stays one
    }
    const totals = t.showTotals;
    if (totals) t.showTotals = false;  // Excel remembers its formulas
    if (n < 0) t.getDataBodyRange().getLastRow().getOffsetRange(n + 1, 0).getResizedRange(-n - 1, 0).clear('Contents');
    t.resize(t.getRange().getResizedRange(n, 0));
    if (totals) t.showTotals = true;
    await ctx.sync();
  }

  /* Make columns wide enough to read, but no long text takes the whole screen */
  async function fit(ctx, ranges) {
    const wide = [];
    ranges.forEach(r => r.load('columnCount'));
    await ctx.sync();
    for (const r of ranges) for (let j = 0; j < r.columnCount; j++) { const f = r.getColumn(j).getEntireColumn(); f.autofitColumns(); f.load('columnWidth'); wide.push(f); }
    await ctx.sync();
    for (const f of wide) if (f.columnWidth > 40) f.look({ columnWidth: 40 });  // characters
  }

  /* Update an existing table. Columns without a query column (formulas, notes) stay. */
  /* find: gives the table. For an auto range that is a list, something with the shape of one (list: true) */
  const fillTable = (l, job, find = findTable) => run(async ctx => {
    const t = await find(ctx, job);
    if (!t) throw new Error('This table is no longer in the workbook');
    const what = t.list ? 'list' : 'table';
    if (!l.data.length) return { rows: 0, written: false, note: `The query returned no rows, so the ${what} was left as it was` };
    const sameDay = job.at && new Date(job.at).toDateString() === new Date().toDateString();
    if (job.mode === 'append' && job.at && JSON.stringify(job.used) === JSON.stringify(l.used) && (l.used.length || sameDay)
      && !await UI.approve({ title: `Add to “${job.name}” again?`, yes: 'Add anyway', note: `This period was already added on ${new Date(job.at).toLocaleString('en-GB')}${job.by ? ` by ${job.by}` : ''}. Adding it again creates duplicate rows.` }))
      return { rows: 0, written: false, note: 'Cancelled, the table was left as it was' };
    const head = t.getHeaderRowRange(), body = t.getDataBodyRange(), first = body.getRow(0), ws = t.worksheet;
    ws.load('protected'); head.load('values'); body.load('rowCount'); first.load('values,numberFormat'); t.load('criteria,isDataFiltered');
    await ctx.sync();
    if (ws.protected) throw new Error('The sheet is protected. Unprotect it and try again.');
    const headers = head.values[0].map(String), r0 = body.rowCount;
    const pairs = l.columns.map((c, i) => [i, job.map[c]]).filter(([, h]) => h).map(([i, h]) => {
      const j = headers.indexOf(h);
      if (j < 0) throw new Error(`Table ${t.name} no longer has the column “${h}”. The table was not changed. Press Edit to match the columns again.`);
      return [i, j];
    });
    const lost = Object.keys(job.map).filter(c => job.map[c] && !l.columns.includes(c));
    if (lost.length) throw new Error(`The query no longer returns: ${lost.join(', ')}. The ${what} was not changed. Press Edit to match the columns again.`);
    const twice = l.columns.find((c, i) => job.map[c] && l.columns.indexOf(c) !== i);
    if (twice) throw new Error(`The query returns two columns named “${twice}”. Rename one of them with AS.`);
    const fresh = l.columns.filter(c => !(c in job.map));

    // the other columns: formulas are copied down, what people typed stays with its row
    const mapped = pairs.map(p => p[1]), others = headers.map((_, j) => j).filter(j => !mapped.includes(j));
    const top = await readCols(ctx, body, Math.min(r0, 500), others, 'formulasR1C1');
    const calc = new Map(others.map(j => [j, top.map(r => r[j]).filter(v => !isBlank(v))]).filter(([, v]) => v.filter(isF).length * 2 > v.length).map(([j, v]) => [j, v.find(isF)]));
    const filled = others.filter(j => !calc.has(j)).map(j => { const u = body.getColumn(j).getUsedRangeOrNullObject(true); u.load('address'); return [j, u]; });
    await ctx.sync();
    const typed = filled.filter(([, u]) => !u.isNullObject).map(([j]) => j);
    const wasEmpty = r0 === 1 && first.values[0].every((v, j) => isBlank(v) || calc.has(j)) || t.list && top.length <= t.least && (await readCols(ctx, body, r0, headers.map((_, j) => j).filter(j => !calc.has(j)), 'values')).every(r => r.every(isBlank));

    if (job.mode === 'replace' && !job.at && !wasEmpty && !t.list && !await UI.approve({ title: `Replace the ${r0.toLocaleString('en-GB')} rows now in table ${t.name}?`, safe: r0 * headers.length <= UNDO_MAX, yes: 'Replace', note: 'Only asked on the first run. Formulas stay, and so does what you typed in other columns.' }))
      return { rows: 0, written: false, note: 'Cancelled, the table was left as it was' };

    // what the table holds now, for undo and to know which rows leave
    const undoable = r0 * headers.length <= UNDO_MAX, byKey = job.mode === 'key' && !wasEmpty, W = [...mapped, ...typed];
    const old = job.mode === 'append' && !wasEmpty ? null : await readCols(ctx, body, r0, byKey || undoable ? [...W, ...calc.keys()] : typed, 'formulasR1C1');
    const texts = wasEmpty ? [] : pairs.filter(([i]) => l.kinds[i] === 'text'), has = old && (byKey || undoable) ? old : await readCols(ctx, body, Math.min(r0, 5000), texts.map(p => p[1]), 'values');
    for (const [i, j] of texts) if (wantsNumbers(has.map(r => r[j]))) l.data.forEach(r => { if (plain(r[i])) r[i] = Number(r[i]); });
    const mixed = old ? W.filter(j => old.some(r => isF(r[j]))) : [], real = await readCols(ctx, body, r0, mixed, 'values');  // a text such as "=5 boxes" reads like a formula
    old?.forEach((r, i) => r.forEach((v, j) => { r[j] = keep(mixed.includes(j) ? real[i][j] : '', v); }));
    const keys = byKey ? job.keys.map(k => pairs.find(([, j]) => headers[j] === k)) : [];
    if (byKey && (!keys.length || keys.some(k => !k))) throw new Error('“Replace the same period” needs a key column that the query fills');
    const names = typed.length ? pairs.filter(([i]) => l.kinds[i] !== 'number') : [];  // text and dates tell which row is which
    const now = byKey || names.length ? await readCols(ctx, body, r0, [...new Set([...keys, ...names].map(p => p[1]))], 'values') : [];

    let stay = [], leave = [];
    if (byKey) {
      const incoming = new Set(l.data.map(r => rowKey(r, keys.map(p => p[0]))));
      now.forEach((r, i) => (incoming.has(rowKey(r, keys.map(p => p[1]))) ? leave : stay).push(i));
    } else if (job.mode === 'append' && !wasEmpty) stay.length = r0; else if (!wasEmpty) leave = old.map((_, i) => i);
    // rows of the period that is loaded, but with another date: 31/10 in the table and 01/10 in the query are two keys, so October would be there twice
    const dated = keys.filter(([i]) => l.kinds[i].startsWith('date')).map(p => p[1]);
    const [day1, day2] = dated.length && l.used.some(p => PERIOD[p.name]) ? await Promise.all(Object.keys(PERIOD).map(n => l.used.find(p => p.name === n) || resolve(store().params.find(p => p.name === n))))
      .then(d => d.map(p => Date.parse(p.value) / 864e5 + 25569), () => []) : [];
    const twins = stay.filter(i => dated.some(j => now[i][j] >= day1 && now[i][j] < day2 + 1)).length;
    const from = Math.min(leave[0] ?? stay.length, stay.length), moved = stay.slice(from), count = stay.length;  // rows above "from" are not touched
    const notes = new Map();
    if (typed.length) for (const i of leave) { const k = rowKey(now[i] || [], names.map(p => p[1])); notes.has(k) ? notes.get(k).push(i) : notes.set(k, [i]); }
    const rows = [...moved.map(i => old[i]), ...l.data.map(r => {
      const row = []; for (const [i, j] of pairs) row[j] = asText(r[i]);
      if (typed.length) { const i = notes.get(rowKey(r, names.map(p => p[0])))?.shift(); for (const j of typed) row[j] = i === undefined ? '' : old[i][j]; }
      return row;
    })];
    const gone = [...notes.values()].flat().filter(i => typed.some(j => !isBlank(old[i][j]))).length;  // typed text whose row is not in the query any more
    const spare = t.list ? Math.max(0, t.least - from - rows.length) : 0, need = from + rows.length + spare, format = first.numberFormat[0];  // spare: an empty row, so that the list can grow again
    for (let i = 0; i < spare; i++) { const row = []; for (const j of W) row[j] = ''; rows.push(row); }
    const odd = [...calc].filter(([j, f]) => !old || spare || t.list && need !== r0 || old.some((r, i) => i >= from && r[j] !== f)).map(([j]) => j);  // e.g. a number typed over a formula. New rows of a list come in between the old ones
    const dates = pairs.filter(([i, j]) => format[j] === 'General' && l.kinds[i].startsWith('date'));

    const saved = { key: job.key, ...(t.list ? {} : { table: t.name }), rows: need - spare, at: Date.now(), used: l.used, by: l.by };
    const rewind = c => quiet(c, async () => {
      const x = await find(c, t.list ? job : saved), b = x.getDataBodyRange(); b.load('rowCount'); x.clearFilters(); await c.sync();
      await setRows(c, x, b.rowCount, r0);
      const b2 = x.getDataBodyRange();
      if (old) await writeCols(c, b2, from, [...W, ...odd], old.slice(from));
      for (const [j, f] of calc) if (need < r0 && !odd.includes(j)) b2.getCell(need, j).getResizedRange(r0 - need - 1, 0).formulasR1C1 = f;
      for (const [, j] of dates) b2.getColumn(j).numberFormat = 'General';
      await c.sync();
    });

    let unfiltered = false;
    await quiet(ctx, async () => {
      try {
        if (t.isDataFiltered) t.clearFilters();
        await setRows(ctx, t, r0, need);
        const b = t.getDataBodyRange(), part = (i, j, n) => b.getCell(i, j).getResizedRange(n - 1, 0);
        if (need > r0) format.forEach((f, j) => { if (f !== 'General' && !(f === '@' && calc.has(j))) part(r0, j, need - r0).numberFormat = f; });
        for (const [i, j] of dates) part(0, j, need).numberFormat = formatFor(l.kinds[i], '', []);
        await writeCols(ctx, b, from, W, rows);
        for (const [j, f] of calc) {
          if (odd.includes(j) && moved.length) part(from, j, moved.length).formulasR1C1 = moved.map(i => [old[i][j]]);
          const at = odd.includes(j) ? count : r0;
          if (at < need) part(at, j, need - at).formulasR1C1 = f;
          if (spare) part(need - spare, j, spare).clear('Contents');
        }
        if (wasEmpty) await fit(ctx, mapped.map(j => b.getColumn(j)));
        await ctx.sync();
      } catch (e) {
        const back = await rewind(ctx).then(() => `The ${what} was put back as it was.`, () => `The ${what} may be incomplete: close the workbook without saving, or run it again.`);
        throw Object.assign(new Error(`${friendly(e)} ${back}`), { stop: e.stop && { ...e.stop, text: `${e.stop.text} ${back}` } });
      }
    });
    if (t.isDataFiltered) for (const [i, c] of t.criteria.entries()) if (c) {  // the user's filters, on the new rows
      t.filter(i, c);
      await ctx.sync().catch(() => { unfiltered = true; });  // some kinds cannot be put back, e.g. colours
    }
    const ref = t.getRange();  // as it is now
    ref.load('address');
    await ctx.sync();
    await saveJob({ ...saved, ...t.run?.() });
    const out = t.list && old ? leave.filter(i => old[i].some(v => !isBlank(v))).length : leave.length;
    const say = (n, kind = '') => `${n.toLocaleString('en-GB')} ${kind}row${n === 1 ? '' : 's'}`;
    UI.changed({
      text: `${job.name}: ` + (out ? `${say(out, 'old ')} replaced by ${say(l.data.length, 'new ')}` : `${say(l.data.length)} added`)
        + (fresh.length ? `. New in the query and not loaded: ${fresh.join(', ')}` : '') + (unfiltered || t.list && t.isDataFiltered ? `. The filters on the ${what} were cleared` : '')
        + (twins ? `. ${say(twins, 'old ')} of this period stayed: the new data has no row with the same ${job.keys.join(' and ')}. Check that nothing is counted twice` : '')
        + (gone ? `. What you typed in ${typed.map(j => headers[j]).join(', ')} was removed for ${say(gone)} that the query no longer returns` : ''),
      ref: refOf(ref.address), size: old ? r0 * headers.length : 0, table: job.key,
      undo: undoable || byKey || !old ? () => run(async c => {
        const x = await find(c, t.list ? job : saved), b = x?.getDataBodyRange(); b?.load('rowCount'); await c.sync();
        if (!x) throw new Error('This table is no longer in the workbook');
        if (b.rowCount !== need && !await UI.approve({ title: `${t.list ? 'The list' : `Table ${t.name}`} now has ${b.rowCount.toLocaleString('en-GB')} rows instead of ${need.toLocaleString('en-GB')}. Undo anyway?`, yes: 'Undo', note: 'Rows that were added since then are removed.' })) return false;
        await rewind(c); await saveJob({ key: job.key, ...(t.list ? {} : { table: t.name }), ...runOf(job), ...(t.list ? { ref: (await find(c, job)).name } : {}) });
      }) : null,
    });
    return { rows: l.data.length, total: need - spare, removed: out, same_period_rows_kept: twins || undefined, written: true, table: t.list ? undefined : t.name, address: refOf(ref.address) };
  });

  /* ---------- moving around, start ---------- */
  async function show(ctx, ws, range) {
    ws.load('name,visibility');
    await ctx.sync();
    if (ws.visibility !== 'Visible') throw new Error(`The sheet “${ws.name}” is hidden. Unhide it to see this`);
    ws.activate(); range.select();
    await ctx.sync();
  }
  const go = async ref => { const { range } = await realNames({ range: ref }); return run(ctx => { const [s, r] = split(range), ws = sheet(ctx, s); return show(ctx, ws, ws.getRange(r)); }); };
  const goTable = job => run(async ctx => { const t = await findTable(ctx, job); if (!t) throw new Error('This table is no longer in the workbook'); return show(ctx, t.worksheet, t.getRange()); });

  const file = () => run(async ctx => { ctx.workbook.load('name'); await ctx.sync(); return ctx.workbook.name; });
  async function start({ onSelection, onQuote, onGo, onWorkbook, onBusy }) {
    let timer;
    const tell = () => { clearTimeout(timer); timer = setTimeout(() => selection().then(onSelection).catch(() => {}), 150); };
    // Right-click menu and Ctrl+Alt+Q both come in as 'quote'. 'tables' and 'settings' are in the menu of the ribbon button
    if (!await Excel.start({ selection: tell, workbook: () => { tell(); onWorkbook(); }, quote: onQuote, tables: () => onGo('data'), settings: () => onGo('settings'), busy: onBusy })) return false;
    const calc = localStorage.getItem(CALC);
    if (calc) await run(async ctx => { ctx.workbook.calculationMode = calc; await ctx.sync(); }).then(() => localStorage.removeItem(CALC), () => {});
    addEventListener('focus', tell);  // Excel does not tell when the user selects a chart
    tell();
    return true;
  }

  /* A sheet named "BS Overview " is also found without the space at the end, which nobody can see */
  const flat = s => s.trim().replace(/\s+/g, ' ').toLowerCase();
  async function realNames(a, mayBeNew) {
    const names = ['sheet', 'source_sheet'], refs = ['range', 'cell', 'source', 'to', 'place', 'refers_to'].filter(k => typeof a[k] === 'string' && a[k][0] !== '='), asked = [...names.map(k => a[k]), ...refs.map(k => split(a[k])[0])].filter(Boolean);
    for (const k of ['left', 'right']) if (a[k] && !a[k].values) a = { ...a, [k]: await realNames(a[k]) };  // the two sides of a comparison
    if (!asked.length) return a;
    const all = await run(async ctx => { const w = ctx.workbook.worksheets; w.load('items/name'); await ctx.sync(); return w.items.map(s => s.name); }), real = {};
    for (const n of asked) {
      const like = all.filter(x => flat(x) === flat(n));
      real[n] = all.find(x => x.toLowerCase() === n.toLowerCase()) ?? (like.length === 1 ? like[0] : null);
      if (real[n] == null && !mayBeNew) throw new Error(`There is no sheet named ${n}`);
    }
    const b = { ...a };
    for (const k of names) if (b[k]) b[k] = real[b[k]] ?? b[k];
    for (const k of refs) { const [s, r] = split(b[k]); if (s && real[s]) b[k] = quote(real[s]) + '!' + r; }
    return b;
  }
  const exec = async (op, a = {}) => ops[op](a.job ? { ...a, job: await realNames(a.job, true) } : await realNames(a, op === 'write'));

  const kit = { ops, run, quiet, split, quote, bare, colName, sheet, range, snapshot, putBack, restore, dropSheet, sheetOrNew, refOf, asText, plain, isBlank, hex, UNDO_MAX,
    isF, keep, cmp, rowKey, wantsNumbers, withMerged, autoMap, newKey, inTurn, queue, loads, show, PERIOD, store, readSetup, saveJob, forget, setupOf, runOf, fillTable, readCols };  // for edit.js, check.js and ranges.js
  return { kit, run: exec, start, file, unlink, context, selection, quoteSelection, quoteCells, go, goTable, store, readSetup, setupOf, saveJob, forget, saveParam, resolveFor, resolveDate, paramNames, listTables, tableOf, tableSample, plain, wantsNumbers, addColumns, autoMap, norm, newKey, DATES, colName };
})();
