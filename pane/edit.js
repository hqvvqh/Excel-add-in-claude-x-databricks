/* What Claude can change besides cells, charts and auto tables: sheets, rows and columns, sorting and filters, rules, notes, pivot tables, shapes and printing.
   Adds to XL.run. As in excel.js: ask before something with content goes, and offer Undo wherever Excel can go back. */
(() => {
  const { ops, run, quiet, split, quote, bare, colName, sheet, range, snapshot, putBack, restore, dropSheet, sheetOrNew, refOf, asText, plain, isBlank, isF, hex, readCols, UNDO_MAX } = XL.kit;
  const LOOKS = ['numberFormat', 'bold', 'italic', 'underline', 'strike', 'color', 'name', 'size', 'fill', 'align', 'valign', 'indent', 'wrap', 'borders'], LOOKS_MAX = 5000;
  const NO = { done: false, reason: 'The user declined. Ask what they want instead.' }, FINAL = 'This cannot be undone.';
  const n = (x, one) => `${x.toLocaleString('en-GB')} ${one}${x === 1 ? '' : 's'}`;
  const isAddress = a => /^\$?[A-Z]{1,3}\$?\d+(:\$?[A-Z]{1,3}\$?\d+)?$|^\$?[A-Z]{1,3}:\$?[A-Z]{1,3}$|^\$?\d+:\$?\d+$/i.test(bare(a));
  const absolute = a => { const [s, r] = split(a); return (s ? quote(s) + '!' : '') + r.replace(/\$/g, '').replace(/[A-Z]+|\d+/gi, m => '$' + m.toUpperCase()); };
  const isDate = v => typeof v === 'string' && /^\d{4}-\d\d-\d\d$/.test(v), serial = v => isDate(v) ? Date.parse(v) / 864e5 + 25569 : v;
  const given = (a, names) => Object.fromEntries(names.filter(k => a[k] !== undefined && a[k] !== null).map(k => [k, a[k]]));
  const one = (a, names) => { if (!names.includes(a.action)) throw new Error(`action must be one of: ${names.join(', ')}`); };

  /* cells with their looks, to put them back. Larger ranges keep only their content and number formats, the largest nothing */
  async function keepAll(ctx, r, looks = LOOKS) {
    r.load('cellCount'); await ctx.sync();
    if (r.cellCount > UNDO_MAX) return null;
    const m = r.getMergedAreasOrNullObject(), before = await snapshot(ctx, r, r.cellCount <= LOOKS_MAX ? looks : undefined);
    return { ...before, merged: m.isNullObject ? [] : m.items };
  }
  /* Excel crashes when a table loses all its rows but not its headers */
  async function notAllRows(ctx, ws, r) {
    ws.tables.load('items/name'); r.load('rowIndex,rowCount,columnIndex,columnCount'); await ctx.sync();
    const T = ws.tables.items.map(t => { const b = t.getDataBodyRange(); b.load('rowIndex,rowCount,columnIndex,columnCount'); return [t, b]; }); await ctx.sync();
    const all = T.find(([, b]) => r.rowIndex === b.rowIndex && r.rowCount >= b.rowCount && r.columnIndex <= b.columnIndex && r.columnIndex + r.columnCount >= b.columnIndex + b.columnCount);
    if (all) throw new Error(`These are all the rows of table ${all[0].name}. Leave one row, or clear the contents instead.`);
  }
  const errorsIn = r => r.values.flatMap((row, i) => row.map((v, j) => typeof v === 'string' && /^#[A-Z0-9/]+[!?]?$/.test(v) ? colName(r.columnIndex + j) + (r.rowIndex + i + 1) + ' ' + v : null)).filter(Boolean).slice(0, 50);
  /* Formulas that lost what they point at because of this */
  async function watch(work) {
    const was = (await ops.search({ text: '#REF!' })).total, out = await work(), now = await ops.search({ text: '#REF!' });
    return now.total > was ? { ...out, formulas_now_broken: now.total - was, examples: now.hits.slice(0, 5) } : out;
  }
  const filled = r => { const u = r.getUsedRangeOrNullObject(true); u.load('address,cellCount'); return u; };

  /* ---------- sheets ---------- */
  const SHEET = { new_name: 'name', position: 'position', tab_color: 'tabColor', gridlines: 'gridlines', visible: 'visibility' };
  ops.sheet = a => run(async ctx => {
    one(a, ['add', 'copy', 'change', 'delete', 'protect', 'unprotect']);
    const list = ctx.workbook.worksheets; list.load('items/name,items/visibility'); ctx.workbook.load('protected');
    await ctx.sync();
    if (ctx.workbook.protected && !/protect/.test(a.action)) throw new Error('The structure of this workbook is locked. Only the user can unlock it, on the Review tab.');
    const set = given(a, Object.keys(SHEET)); if ('visible' in set) set.visible = set.visible ? 'Visible' : 'Hidden';
    const apply = (s, o) => { for (const k of ['visible', 'new_name', 'tab_color', 'gridlines', 'position']) if (k in o) s[SHEET[k]] = o[k]; };
    if (a.action === 'add') {
      if (!a.new_name) throw new Error('A new sheet needs new_name.');
      const s = list.add(a.new_name); await ctx.sync();
      apply(s, { ...set, new_name: a.new_name }); await ctx.sync();
      UI.changed({ text: 'Added sheet', ref: quote(a.new_name) + '!A1', undo: () => dropSheet(a.new_name) });
      return { done: true, sheet: a.new_name };
    }
    const s = sheet(ctx, a.sheet), used = filled(s); s.load('name,visibility,position,tabColor,gridlines,protected'); s.charts.load('items/name'); s.tables.load('items/name'); s.pivotTables.load('items/name'); s.shapes.load('items/name');
    await ctx.sync();
    const name = s.name;
    if (a.action === 'copy') {
      const c = s.copy(a.new_name || null); await ctx.sync();
      apply(c, given(a, ['position', 'tab_color', 'gridlines'])); c.load('name'); await ctx.sync();
      UI.changed({ text: `Copied “${name}” to`, ref: quote(c.name) + '!A1', undo: () => dropSheet(c.name, used.isNullObject ? undefined : bare(used.address), s.charts.items.length) });
      return { done: true, sheet: c.name };
    }
    if (a.action === 'change') {
      if (!Object.keys(set).length) throw new Error('Nothing to change: give new_name, position, tab_color, gridlines or visible.');
      if (set.visible === 'Hidden' && s.visibility === 'Visible' && list.items.filter(x => x.visibility === 'Visible').length < 2) throw new Error('This is the only visible sheet, so it cannot be hidden.');
      const before = Object.fromEntries(Object.keys(set).map(k => [k, s[SHEET[k]]]));
      apply(s, set); await ctx.sync();
      const now = a.new_name || name, what = { new_name: `renamed to “${now}”`, position: 'moved', tab_color: 'tab colour changed', gridlines: a.gridlines ? 'gridlines shown' : 'gridlines hidden', visible: a.visible ? 'shown' : 'hidden' };
      UI.changed({ text: `Sheet “${name}” ${Object.keys(set).map(k => what[k]).join(', ')}`, undo: () => run(async c => { apply(c.workbook.worksheets.getItem(now), before); await c.sync(); }) });
      return { done: true, sheet: now };
    }
    if (a.action === 'protect') {
      s.protect(); await ctx.sync();
      UI.changed({ text: `Protected “${name}” without a password`, undo: () => run(async c => { c.workbook.worksheets.getItem(name).unprotect(); await c.sync(); }) });
      return { done: true };
    }
    if (a.action === 'unprotect') {
      if (!s.protected) return { done: true, note: 'It was not protected.' };
      if (!await UI.approve({ title: `Unprotect the sheet “${name}”?`, yes: 'Unprotect', note: 'After this, everyone can change its cells.' })) return NO;
      s.unprotect(); await ctx.sync().catch(() => {}); s.load('protected'); await ctx.sync();
      if (s.protected) throw new Error('This sheet has a password. Only the user can unlock it, on the Review tab.');
      UI.changed({ text: `Unprotected “${name}”`, undo: () => run(async c => { c.workbook.worksheets.getItem(name).protect(); await c.sync(); }) });
      return { done: true };
    }
    if (s.visibility === 'Visible' && list.items.filter(x => x.visibility === 'Visible').length < 2) throw new Error('This is the only visible sheet. A workbook needs one, so add another first.');
    const uses = list.items.filter(x => x.name !== name).map(x => [x, x.findAllOrNullObject(quote(name) + '!')]);
    await ctx.sync();
    const users = uses.filter(([, f]) => !f.isNullObject), jobs = XL.store().jobs, auto = jobs.filter(j => s.tables.items.some(t => t.name === j.table)), at = await XL.ranges.places(jobs.filter(j => j.kind)), ranges = jobs.filter(j => at[j.key] && split(at[j.key])[0] === name);
    const parts = [used.isNullObject ? '' : `data in ${bare(used.address)}`, ...[[s.tables, 'table'], [s.charts, 'chart'], [s.pivotTables, 'pivot table'], [s.shapes, 'shape']].map(([l, w]) => l.items.length ? n(l.items.length, w) : '')].filter(Boolean);
    const holds = [parts.length ? `It holds ${parts.join(', ')}.` : 'It is empty.',
      auto.length ? `Auto tables on it: ${auto.map(j => j.name).join(', ')}.` : '', ranges.length ? `Auto ranges on it: ${ranges.map(j => j.name).join(', ')}.` : '', users.length ? `${n(users.reduce((t, [, f]) => t + f.cellCount, 0), 'formula')} on ${users.map(([x]) => x.name).join(', ')} will show #REF!.` : '', FINAL];
    if (!await UI.approve({ title: `Delete the sheet “${name}”?`, yes: 'Delete', safe: !parts.length && !users.length, note: holds.filter(Boolean).join(' ') })) return NO;
    return watch(async () => { s.delete(); await ctx.sync(); UI.changed({ text: `Deleted sheet “${name}”` }); return { done: true }; });
  });

  /* Whole sheets of another workbook: an open one, by its name, or a file, by its path. Excel copies them, with everything on them */
  ops.copy_sheets = a => run(async ctx => {
    const get = async sheets => { const got = ctx.workbook.getSheetsFrom(a.workbook, sheets); await ctx.sync(); return got.value; };
    if (!a.sheets?.length) return get(null);
    ctx.workbook.load('protected'); await ctx.sync();
    if (ctx.workbook.protected) throw new Error('The structure of this workbook is locked. Only the user can unlock it, on the Review tab.');
    const got = await quiet(ctx, () => get(a.sheets)), all = got.sheets.map(x => { const s = sheet(ctx, x.name); s.load('visibility'); s.charts.load('items/name'); return { ...x, s, used: filled(s) }; });
    await ctx.sync();
    UI.changed({ text: all.length > 1 ? `Copied ${all.length} sheets from ${got.file} to` : `Copied “${all[0].from}” from ${got.file} to`, ref: quote(all[0].name) + '!A1', undo: async () => {
      for (const x of all) if (await dropSheet(x.name, x.used.isNullObject ? undefined : bare(x.used.address), x.s.charts.items.length) === false) return false;
      if (got.names.length) await run(async c => { const names = c.workbook.names; names.load('items/name'); await c.sync(); for (const x of names.items) if (got.names.includes(x.name)) c.workbook.deleteName(x.name); await c.sync(); });
    } });
    const broken = []; for (const x of all) broken.push(await ops.search({ text: '#REF!', sheet: x.name }));
    return { done: true, file: got.file, sheets: all.map(x => ({ from: x.from, name: x.name, ...(x.s.visibility === 'Visible' ? {} : { hidden: true }) })),
      ...(got.renamed.length ? { renamed_because_that_name_was_here_already: got.renamed.map(([was, now]) => `${was} is ${now}`) } : {}),
      ...(got.still ? { still_reads_the_other_file: got.still } : {}),
      ...(got.rules > 0 || got.checks > 0 ? { excel_left_out: { colour_rules: Math.max(0, got.rules), cells_with_a_dropdown_or_check: Math.max(0, got.checks), why: 'They read a sheet that did not come along' } } : {}),
      ...(got.macros ? { macros: 'The sheets brought macros along. To keep those, the workbook has to be saved as .xlsm.' } : {}),
      ...(broken.some(b => b.total) ? { cells_with_REF_error: broken.reduce((t, b) => t + b.total, 0), examples: broken.flatMap(b => b.hits).slice(0, 5) } : {}) };
  });

  /* ---------- rows and columns ---------- */
  ops.lines = a => run(async ctx => {
    one(a, ['insert', 'delete', 'hide', 'show', 'group', 'ungroup', 'resize', 'autofit', 'freeze', 'unfreeze']);
    const [on, asked] = split(a.range || 'A1'), ws = sheet(ctx, on || a.sheet); ws.load('name');
    if (/freeze/.test(a.action)) {
      const cell = ws.getRange(asked); cell.load('rowIndex,columnIndex'); await ctx.sync();
      const [rows, columns] = a.action === 'freeze' ? /^\$?\d+(:|$)/.test(asked) ? [cell.rowIndex, 0] : /^\$?[A-Z]+(:|$)/i.test(asked) ? [0, cell.columnIndex] : [cell.rowIndex, cell.columnIndex] : [0, 0];
      if (a.action === 'freeze' && !rows && !columns) throw new Error('Give the first cell that scrolls, e.g. B2 to freeze row 1 and column A.');
      ws.freeze(rows, columns); await ctx.sync();
      UI.changed({ text: rows || columns ? `Froze ${[rows && n(rows, 'row'), columns && n(columns, 'column')].filter(Boolean).join(' and ')} on “${ws.name}”` : `Nothing is frozen any more on “${ws.name}”` });
      return { done: true };
    }
    const m = /^\$?(\d+|[A-Z]{1,3})(?::\$?(\d+|[A-Z]{1,3}))?$/i.exec(asked || '');
    if (!m || m[2] && isNaN(m[1]) !== isNaN(m[2])) throw new Error('range must be whole rows such as 5:8, or whole columns such as C:D.');
    const rows = !isNaN(m[1]), addr = `${m[1]}:${m[2] || m[1]}`.toUpperCase(), r = ws.getRange(addr), used = filled(r); r.load('rowIndex,columnIndex,rowCount,columnCount');
    await ctx.sync();
    const count = rows ? r.rowCount : r.columnCount, kind = rows ? 'row' : 'column', ref = quote(ws.name) + '!' + addr, name = ws.name, what = `${kind}${count > 1 ? 's' : ''} ${count > 1 ? addr.replace(':', '–') : addr.split(':')[0]}`;
    const again = f => run(async c => { await f(c.workbook.worksheets.getItem(name).getRange(addr), c); await c.sync(); });
    if (a.action === 'insert') {
      r.insert(!rows); await ctx.sync();
      UI.changed({ text: `Inserted ${n(count, kind)} at`, ref, undo: () => run(async c => {
        const x = c.workbook.worksheets.getItem(name).getRange(addr), u = filled(x); await c.sync();
        if (!u.isNullObject && !await UI.approve({ title: `Delete the ${what} again?`, yes: 'Delete', note: 'They hold something now.' })) return false;
        x.remove(!rows); await c.sync();
      }) });
      return { done: true, inserted: addr };
    }
    if (a.action === 'delete') {
      if (rows) await notAllRows(ctx, ws, r);
      if (!used.isNullObject && !await UI.approve({ title: `Delete ${what} of “${name}”?`, ref: refOf(used.address), yes: 'Delete', note: `They hold data. ${FINAL}` })) return NO;
      return watch(async () => { r.remove(!rows); await ctx.sync(); UI.changed({ text: `Deleted ${what} of “${name}”` }); return { done: true }; });
    }
    if (/group/.test(a.action)) {
      r.group(a.action === 'group', rows); await ctx.sync();
      UI.changed({ text: `${a.action === 'group' ? 'Grouped' : 'Ungrouped'}`, ref, undo: () => again(x => x.group(a.action !== 'group', rows)) });
      return { done: true };
    }
    if (a.action === 'resize' && !(a.size >= 0)) throw new Error('resize needs size: points for rows, characters for columns.');
    const look = /hide|show/.test(a.action) ? kind + 'Hidden' : rows ? 'rowHeight' : 'columnWidth', before = r.getLooks([look]);
    if (look.endsWith('Hidden')) r.look({ [look]: a.action === 'hide' }); else if (a.action === 'resize') r.look({ [look]: a.size }); else rows ? r.autofitRows() : r.autofitColumns();
    await ctx.sync();
    UI.changed({ text: { hide: 'Hid', show: 'Showed', resize: 'Resized', autofit: 'Fitted' }[a.action], ref, undo: () => again(x => x.setLooks(before.value)) });
    return { done: true };
  });

  /* ---------- cells ---------- */
  const WHAT = { all: 'All', values: 'Values', formulas: 'Formulas', formats: 'Formats', column_widths: 'ColumnWidths', values_and_number_formats: 'ValuesAndNumberFormats' };
  ops.cells = a => run(async ctx => {
    one(a, ['clear', 'copy', 'move', 'merge', 'unmerge', 'insert', 'delete', 'replace', 'remove_duplicates', 'link', 'unlink']);
    if (!a.range && a.action !== 'replace') throw new Error(`${a.action} needs a range.`);
    if (a.action === 'replace') return replace(ctx, a);
    const r = range(ctx, a), used = filled(r); r.load('address,rowIndex,columnIndex,rowCount,columnCount,cellCount'); r.worksheet.load('name'); await ctx.sync();
    const [name, addr] = split(r.address), ref = refOf(r.address), at = (c, x = addr, s = name) => c.workbook.worksheets.getItem(s).getRange(x);
    const back = f => () => run(async c => { const x = await f(c); await c.sync(); return x; });

    if (a.action === 'clear') {
      const what = a.what || 'contents'; if (!['contents', 'formats', 'all'].includes(what)) throw new Error('what must be contents, formats or all.');
      if (used.isNullObject && what === 'contents') return { done: true, note: 'These cells were empty already.' };
      const area = what === 'contents' ? used : r, spot = bare(area.address || r.address), before = await keepAll(ctx, area);
      if (what !== 'formats' && !used.isNullObject && !await UI.approve({ title: `Clear ${n(used.cellCount, 'cell')}?`, ref: refOf(used.address), yes: 'Clear', safe: !!before && (what === 'contents' || area.cellCount <= LOOKS_MAX), note: before ? undefined : FINAL })) return NO;
      what === 'formats' ? area.clearFormats() : what === 'all' ? area.clear() : area.clear('Contents');
      area.load('formulas'); await ctx.sync();
      const after = before && area.formulas;
      UI.changed({ text: what === 'formats' ? 'Cleared the formats of' : 'Cleared', ref: refOf(area.address), size: before ? area.cellCount : 0, undo: before && (what === 'contents' || area.cellCount <= LOOKS_MAX) ? () => restore(name, spot, before, after) : null });
      return { done: true };
    }

    if (a.action === 'copy' || a.action === 'move') {
      if (!a.to) throw new Error(`${a.action} needs to: the top-left cell of the destination.`);
      const what = WHAT[a.what || 'all'], [s, t] = split(a.to), start = sheet(ctx, s || name).getRange(t), turn = !!a.transpose; start.load('cellCount'); await ctx.sync();
      if (!what) throw new Error(`what must be one of: ${Object.keys(WHAT).join(', ')}`);
      const to = start.cellCount > 1 && a.action === 'copy' ? start : start.getCell(0, 0).getResizedRange((turn ? r.columnCount : r.rowCount) - 1, (turn ? r.rowCount : r.columnCount) - 1), there = filled(to); to.load('address,cellCount');
      await ctx.sync();
      const before = await keepAll(ctx, to, what === 'ColumnWidths' ? ['columnWidth'] : LOOKS), [toName, toAddr] = split(to.address), touches = !/Formats|ColumnWidths/.test(what) || what === 'ValuesAndNumberFormats';
      if (touches && !there.isNullObject && there.address !== r.address && !await UI.approve({ title: `Overwrite ${n(there.cellCount, 'cell')}?`, ref: refOf(there.address), safe: !!before, note: before ? undefined : FINAL })) return NO;
      await quiet(ctx, async () => { a.action === 'move' ? r.moveTo(to) : r.copyTo(to, what, turn); await ctx.sync(); });
      const now = at(ctx, toAddr, toName); now.load(to.cellCount <= UNDO_MAX ? 'formulas,values,rowIndex,columnIndex' : 'address'); await ctx.sync();  // Excel forgets a range that others are moved to
      const after = before && now.formulas;
      UI.changed({ text: a.action === 'move' ? 'Moved to' : 'Copied to', ref: refOf(to.address), size: before ? to.cellCount : 0,
        undo: !before ? null : a.action === 'copy' ? () => restore(toName, toAddr, before, after) : back(async c => { at(c, toAddr, toName).moveTo(at(c)); await c.sync(); putBack(at(c, toAddr, toName), before); }) });
      return { done: true, address: refOf(to.address), errors: after ? errorsIn(now) : undefined };
    }

    if (a.action === 'merge') {
      const before = await keepAll(ctx, r), full = before ? before.cells.flat().filter(v => !isBlank(v)).length : 2;
      if (full > 1 && !await UI.approve({ title: 'Merge these cells?', ref, yes: 'Merge', safe: !!before, note: `Only the first value stays, the other ${before ? full - 1 : ''} are lost.` })) return NO;
      r.merge(); await ctx.sync();
      UI.changed({ text: 'Merged', ref, undo: before && back(c => putBack(at(c), before)) });
      return { done: true };
    }
    if (a.action === 'unmerge') {
      const m = r.getMergedAreasOrNullObject(); await ctx.sync();
      if (m.isNullObject) return { done: true, note: 'Nothing was merged here.' };
      const had = m.items; r.unmerge(); await ctx.sync();
      UI.changed({ text: 'Unmerged', ref, undo: back(c => { for (const x of had) c.workbook.worksheets.getItem(name).getRangeByIndexes(x.rowIndex, x.columnIndex, x.rowCount, x.columnCount).merge(); }) });
      return { done: true, was_merged: had.map(x => `${colName(x.columnIndex)}${x.rowIndex + 1}:${colName(x.columnIndex + x.columnCount - 1)}${x.rowIndex + x.rowCount}`) };
    }

    if (a.action === 'insert') {
      const right = a.shift === 'right'; r.insert(right); await ctx.sync();
      UI.changed({ text: `Inserted ${n(r.cellCount, 'cell')} at`, ref, undo: back(async c => {
        const u = filled(at(c)); await c.sync();
        if (!u.isNullObject && !await UI.approve({ title: 'Delete these cells again?', ref, yes: 'Delete', note: 'They hold something now.' })) return false;
        at(c).remove(right);
      }) });
      return { done: true };
    }
    if (a.action === 'delete') {
      if (a.shift !== 'left') await notAllRows(ctx, r.worksheet, r);
      if (!used.isNullObject && !await UI.approve({ title: `Delete ${n(r.cellCount, 'cell')}?`, ref, yes: 'Delete', note: `The cells ${a.shift === 'left' ? 'on the right move left' : 'below move up'}. ${FINAL}` })) return NO;
      return watch(async () => { r.remove(a.shift === 'left'); await ctx.sync(); UI.changed({ text: `Deleted ${n(r.cellCount, 'cell')} at`, ref }); return { done: true }; });
    }

    if (a.action === 'remove_duplicates') {
      const heads = a.has_headers !== false, before = await keepAll(ctx, r), top = r.getRow(0), tables = r.getTables(); top.load('values'); tables.load('items/name'); await ctx.sync();
      const whole = tables.items[0]?.getRange(); whole?.load('rowCount'); await ctx.sync();
      const columns = a.columns?.length ? a.columns.map(c => place(c, top.values[0], r, heads)) : top.values[0].map((_, i) => i);
      if (!await UI.approve({ title: 'Remove the duplicate rows?', ref, yes: 'Remove', safe: !!before, note: `Rows count as duplicates when ${a.columns?.length ? a.columns.join(', ') + ' are' : 'all columns are'} the same. The first one stays.${before ? '' : ' ' + FINAL}` })) return NO;
      const rowsNow = async c => { const u = filled(at(c)); u.load('rowIndex,rowCount'); await c.sync(); return u.isNullObject ? 0 : u.rowIndex + u.rowCount; };
      const was = await rowsNow(ctx); await quiet(ctx, async () => { r.removeDuplicates(columns, heads); await ctx.sync(); });
      const left = await rowsNow(ctx), table = tables.items[0]?.name;
      UI.changed({ text: `Removed ${n(was - left, 'duplicate row')} from`, ref, size: before ? r.cellCount : 0, undo: before && was > left ? back(async c => {
        if (table) { const t = c.workbook.tables.getItem(table), g = t.getRange(); g.load('rowCount'); await c.sync(); if (g.rowCount < whole.rowCount) t.resize(g.getResizedRange(whole.rowCount - g.rowCount, 0)); }
        putBack(at(c), before);
      }) : null });
      return { done: true, removed: was - left };
    }

    if (a.action === 'link') {
      if (!a.address && !a.place) throw new Error('link needs address (a web page, file or mailto:) or place (e.g. Sheet2!A1).');
      const before = await keepAll(ctx, r);
      r.setLink({ address: a.address, place: a.place, text: a.text, tip: a.tip }); await ctx.sync();
      UI.changed({ text: 'Added a link to', ref, undo: before && back(c => { at(c).clearLinks(); putBack(at(c), before); }) });
      return { done: true };
    }
    const links = r.worksheet.getLinks(), before = await keepAll(ctx, r); r.clearLinks(); await ctx.sync();
    UI.changed({ text: 'Removed the links from', ref, undo: before && back(async c => {
      const w = c.workbook.worksheets.getItem(name), hit = links.value.map(l => { const x = w.getRange(l.cell); x.load('rowIndex,columnIndex'); return [l, x]; }); await c.sync();
      for (const [l, x] of hit) if (x.rowIndex >= r.rowIndex && x.rowIndex < r.rowIndex + r.rowCount && x.columnIndex >= r.columnIndex && x.columnIndex < r.columnIndex + r.columnCount) x.setLink({ address: l.address, place: l.place });
      putBack(at(c), before);
    }) });
    return { done: true };
  });

  /* Find and replace: finds the cells here and writes them with ops.write, which shows old and new and can undo. Numbers only when the whole cell matches, or a date would change with it */
  async function replace(ctx, a) {
    if (!a.find) throw new Error('replace needs find.');
    const r = (a.range ? range(ctx, a) : sheet(ctx, a.sheet).getRange()).getUsedRangeOrNullObject(true); r.load('address,cellCount'); await ctx.sync();
    if (r.isNullObject) return { done: true, replaced: 0 };
    if (r.cellCount > UNDO_MAX) throw new Error(`${bare(r.address)} has ${n(r.cellCount, 'cell')}. Replace in a smaller range.`);
    r.load('formulas,values'); await ctx.sync();
    const want = new RegExp((a.whole_cell ? '^' : '') + a.find.replace(/[.*+?^${}()|[\]\\]/g, '\\$&') + (a.whole_cell ? '$' : ''), a.match_case ? 'gu' : 'giu'), into = a.replace_with ?? '';
    let count = 0, top = Infinity, end = -1, left = Infinity, right = -1;
    const next = r.formulas.map((row, i) => row.map((f, j) => {
      const formula = f !== r.values[i][j]; let v;
      if (typeof f === 'number') { if (String(f) !== a.find) return null; v = plain(into) ? Number(into) : asText(into); }
      else { if (typeof f !== 'string' || !f) return null; const t = f.replace(want, () => into); if (t === f) return null; v = formula ? t : plain(t) && !plain(f) ? Number(t) : asText(t); }
      count++; top = Math.min(top, i); end = Math.max(end, i); left = Math.min(left, j); right = Math.max(right, j);
      return v;
    }));
    if (!count) return { done: true, replaced: 0 };
    const cell = r.getCell(top, left); cell.load('address'); await ctx.sync();
    const out = await ops.write({ cell: cell.address, values: next.slice(top, end + 1).map(row => row.slice(left, right + 1)) });
    return out.written ? { done: true, replaced: count, errors: out.errors } : NO;
  }

  /* A column by its header, or by its letter on the sheet. From 0 inside the range */
  function place(c, heads, r, named = true) {
    const same = named ? heads.findIndex(h => XL.norm(h) === XL.norm(c)) : -1;
    if (same >= 0) return same;
    if (/^[A-Z]{1,3}$/i.test(c)) { const i = [...c.toUpperCase()].reduce((t, ch) => t * 26 + ch.charCodeAt(0) - 64, 0) - 1 - r.columnIndex; if (i >= 0 && i < r.columnCount) return i; }
    throw new Error(`There is no column ${c} here. Columns: ${heads.map((h, i) => `${colName(r.columnIndex + i)} ${h}`).join(', ')}`);
  }

  /* ---------- sorting and filters ---------- */
  const OPERATORS = ['=', '<>', '>', '<', '>=', '<='];
  async function target(ctx, a) {
    const t = a.table ? ctx.workbook.tables.getItem(a.table) : null, r = t ? t.getRange() : a.range ? range(ctx, a) : null;
    if (!r) throw new Error('Give a table, or the range with its header row.');
    const top = r.getRow(0), inside = r.getTables(); r.load('address,rowIndex,columnIndex,rowCount,columnCount,cellCount'); top.load('values'); inside.load('items/name'); await ctx.sync();
    if (!t && inside.items.length) return target(ctx, { table: inside.items[0].name });  // a table sorts and filters as a whole
    return { t, r, heads: top.values[0].map(String), name: split(r.address)[0], addr: bare(r.address), table: a.table };
  }
  ops.sort = a => run(async ctx => {
    const { t, r, heads, name, addr } = await target(ctx, a), named = a.has_headers !== false, ws = ctx.workbook.worksheets.getItem(name);
    if (!a.by?.length) throw new Error('sort needs by: the columns to sort on.');
    const keys = a.by.map(k => [place(k.column, heads, r, named), !!k.descending]);
    if (!t && !a.only_these_columns) {
      const sides = [r.columnIndex > 0 && r.columnIndex - 1, r.columnIndex + r.columnCount].filter(c => c !== false).map(c => [c, filled(ws.getRangeByIndexes(r.rowIndex, c, r.rowCount, 1))]); await ctx.sync();
      const beside = sides.filter(([, u]) => !u.isNullObject).map(([c]) => colName(c));
      if (beside.length) throw new Error(`Column ${beside.join(' and ')} next to ${addr} is filled too. Sorting without it would tear the rows apart. Include it, or set only_these_columns when it does not belong to these rows.`);
    }
    const before = await keepAll(ctx, r);
    if (!await UI.approve({ title: `Sort ${n(r.rowCount - (named ? 1 : 0), 'row')} by ${a.by.map(k => k.column + (k.descending ? ' (high to low)' : '')).join(', then ')}?`, ref: refOf(r.address), yes: 'Sort', safe: !!before, note: before ? undefined : FINAL })) return NO;
    await quiet(ctx, async () => { t ? t.sort(keys) : r.sort(keys, named); await ctx.sync(); });
    r.load(before ? 'formulas' : 'address'); await ctx.sync();
    const after = before && r.formulas;
    UI.changed({ text: 'Sorted', ref: refOf(r.address), size: before ? r.cellCount : 0, undo: before && (() => restore(name, addr, before, after)) });
    return { done: true };
  });
  ops.filter = a => run(async ctx => {
    if (a.clear && !a.table && !a.range) {
      const ws = sheet(ctx, a.sheet); ws.load('name'); ws.tables.load('items/name'); ws.showAll(); await ctx.sync();
      ws.tables.items.forEach(x => x.clearFilters()); await ctx.sync();
      UI.changed({ text: `All rows of “${ws.name}” are shown again` }); return { done: true };
    }
    const { t, r, heads, name } = await target(ctx, a), ws = ctx.workbook.worksheets.getItem(name); ws.load('filter'); t?.load('criteria'); await ctx.sync();
    const had = t ? t.criteria : null, own = ws.filter, column = a.column == null ? null : place(a.column, heads, r);
    const back = () => run(async c => {
      const w = c.workbook.worksheets.getItem(name);
      if (!t) own === bare(r.address) ? w.showAll() : w.removeFilter(); else { const x = c.workbook.tables.getItem(t.name ?? a.table); x.clearFilters(); await c.sync(); for (const [i, k] of had.entries()) if (k) { x.filter(i, k); await c.sync().catch(() => {}); } }
      await c.sync();
    });
    if (t) { t.load('name'); await ctx.sync(); }
    if (a.clear) {
      if (column != null) t ? t.filter(column, null) : r.filter(column, null); else t ? t.clearFilters() : ws.showAll();
      await ctx.sync(); UI.changed({ text: 'Cleared the filter of', ref: refOf(r.address), undo: t ? back : null }); return { done: true };
    }
    if (column == null) throw new Error('filter needs column.');
    let c;
    if (a.values?.length) c = { values: a.values.map(String) };
    else {
      const o = a.operator, v = serial(a.value), w = serial(a.value2);
      if (o !== 'blank' && o !== 'not_blank' && isBlank(v)) throw new Error('filter needs values, or operator and value.');
      c = OPERATORS.includes(o) ? { criterion1: o + v } : o === 'between' ? { operator: 1, criterion1: '>=' + v, criterion2: '<=' + w } : o === 'contains' ? { criterion1: `=*${v}*` } : o === 'not_contains' ? { criterion1: `<>*${v}*` }
        : o === 'begins_with' ? { criterion1: `=${v}*` } : o === 'top' ? { operator: 3, criterion1: String(v) } : o === 'bottom' ? { operator: 4, criterion1: String(v) } : o === 'blank' ? { criterion1: '=' } : o === 'not_blank' ? { criterion1: '<>' } : null;
      if (!c) throw new Error('operator must be one of: = <> > < >= <= between contains not_contains begins_with top bottom blank not_blank');
    }
    if (!t && own && own !== bare(r.address)) ws.removeFilter();  // a sheet can have one filter, apart from its tables
    t ? t.filter(column, c) : r.filter(column, c);
    const seen = r.getShownRows(); await ctx.sync();
    const shown = seen.value - 1;
    UI.changed({ text: `Filtered on ${heads[column]}: ${n(shown, 'row')} shown in`, ref: refOf(r.address), undo: back });
    return { done: true, rows_shown: shown, rows: r.rowCount - 1 };
  });

  /* ---------- conditional formatting ---------- */
  const RULE = ['kind', 'operator', 'value', 'value2', 'formula', 'text', 'rank', 'percent', 'colors', 'icons', 'fill', 'color', 'bold'];
  const readable = (r, i) => ({ index: i + 1, ...r, fill: hex(r.fill), color: hex(r.color), bold: r.bold || undefined });
  ops.rules = a => run(async ctx => {
    one(a, ['list', 'add', 'delete', 'clear']);
    const r = a.range ? range(ctx, a) : sheet(ctx, a.sheet).getRange(), was = r.getRules(); r.load('address'); r.worksheet.load('name'); await ctx.sync();
    const [name, addr] = split(r.address), ref = refOf(r.address), again = f => run(async c => { const x = await f(c.workbook.worksheets.getItem(name).getRange(addr), c); await c.sync(); return x; });
    if (a.action === 'list') return { rules: was.value.map(readable) };
    if (a.action === 'add') {
      if (!a.range) throw new Error('A rule needs a range.');
      const o = given(a, RULE); for (const k of ['value', 'value2']) if (k in o) o[k] = serial(o[k]);
      if (o.kind === 'color_scale' && !(o.colors?.length >= 2 && o.colors.length <= 3)) throw new Error('color_scale needs 2 or 3 colors.');
      r.addRule(o); const now = r.getRules(); await ctx.sync();
      const mine = JSON.stringify(now.value.at(-1));
      UI.changed({ text: 'Added a rule for the colours of', ref, undo: () => again(async (x, c) => { const l = x.getRules(); await c.sync(); const i = l.value.findLastIndex(y => JSON.stringify(y) === mine); if (i < 0) throw new Error('The rule has been changed since then'); x.deleteRule(i); }) });
      return { done: true, rules: now.value.map(readable) };
    }
    if (!was.value.length) return { done: true, note: 'There are no rules here.' };
    if (a.action === 'delete' && !was.value[a.index - 1]) throw new Error('delete needs index, from list.');
    const all = a.action === 'clear';
    if (!await UI.approve({ title: all ? `Remove ${n(was.value.length, 'colour rule')}?` : 'Remove this colour rule?', ref: all ? ref : quote(name) + '!' + was.value[a.index - 1].cells, yes: 'Remove', note: FINAL })) return NO;
    all ? r.clearRules() : r.deleteRule(a.index - 1); await ctx.sync();
    UI.changed({ text: all ? 'Removed the colour rules of' : 'Removed a colour rule of', ref });
    return { done: true };
  });

  /* ---------- what may be typed: dropdowns and limits ---------- */
  ops.validation = a => run(async ctx => {
    one(a, ['get', 'set', 'clear']);
    const r = range(ctx, a), was = r.getValidation(); r.load('address'); await ctx.sync();
    if (a.action === 'get') return { validation: was.value, note: was.value ? undefined : 'No check, or not the same one in all of these cells.' };
    const [name, addr] = split(r.address), ref = refOf(r.address), before = was.value;
    let o = null;
    if (a.action === 'set') {
      o = given(a, ['kind', 'operator', 'alert', 'input_title', 'input_message', 'error_title', 'error_message']);
      if (a.kind === 'list') {
        if (a.items?.some(x => String(x).includes(','))) throw new Error('An item with a comma cannot be typed in a list. Put the items in cells and give source.');
        if (!a.items?.length && !a.source) throw new Error('A list needs items, or source: the cells that hold them.');
        o.value = a.items?.length ? a.items : /^=/.test(a.source) ? a.source : isAddress(a.source) ? '=' + absolute(a.source) : '=' + a.source;
      } else { o.value = a.kind === 'formula' ? a.formula : serial(a.value); if (a.value2 != null) o.value2 = serial(a.value2); if (isBlank(o.value)) throw new Error('This check needs a value or a formula.'); }
    }
    r.setValidation(o); await ctx.sync();
    UI.changed({ text: o ? o.kind === 'list' ? 'Added a dropdown to' : 'Set what may be typed in' : 'Anything may be typed again in', ref, undo: () => run(async c => { c.workbook.worksheets.getItem(name).getRange(addr).setValidation(before); await c.sync(); }) });
    return { done: true };
  });

  /* ---------- names ---------- */
  ops.name = a => run(async ctx => {
    one(a, ['set', 'delete']);
    const names = ctx.workbook.names; names.load('items/name,items/formula'); await ctx.sync();
    const old = names.items.find(x => x.name.toLowerCase() === String(a.name).toLowerCase()), was = old?.formula;
    if (a.action === 'delete' && !old) throw new Error(`There is no name ${a.name}`);
    if (a.action === 'set' && !a.refers_to) throw new Error('set needs refers_to.');
    let to = a.refers_to;
    if (to && !/^=/.test(to) && !isAddress(to)) to = '=' + to;
    if (to && !/^=/.test(to)) { if (!split(to)[0]) { const s = sheet(ctx, a.sheet); s.load('name'); await ctx.sync(); to = quote(s.name) + '!' + to; } to = '=' + absolute(to); }
    if (old && !await UI.approve({ title: a.action === 'delete' ? `Delete the name ${old.name}?` : `Change the name ${old.name}?`, yes: a.action === 'delete' ? 'Delete' : 'Change', safe: true, note: `It is ${was} now${to ? ` and will be ${to}` : ''}. Formulas that use it change with it.` })) return NO;
    a.action === 'delete' ? ctx.workbook.deleteName(old.name) : ctx.workbook.setName(a.name, to); await ctx.sync();
    UI.changed({ text: `${a.action === 'delete' ? 'Deleted' : old ? 'Changed' : 'Added'} the name ${a.name}`, undo: () => run(async c => { old ? c.workbook.setName(old.name, was) : c.workbook.deleteName(a.name); await c.sync(); }) });
    return { done: true, refers_to: to };
  });

  /* ---------- Excel tables ---------- */
  ops.table = a => run(async ctx => {
    one(a, ['create', 'change', 'to_range']);
    if (a.action === 'create') {
      if (!a.range) throw new Error('create needs range.');
      const r = range(ctx, a), ws = r.worksheet; ws.load('name'); r.load('address'); await ctx.sync();
      const looks = await keepAll(ctx, r), t = ws.tables.add(r, a.has_headers !== false); if (a.style) t.style = a.style; await ctx.sync();
      if (a.new_name) { t.name = a.new_name; await ctx.sync(); }
      const all = t.getRange(); t.load('name'); all.load('address'); await ctx.sync();
      UI.changed({ text: `Made table ${t.name} of`, ref: refOf(all.address), undo: () => run(async c => { const x = c.workbook.tables.getItem(t.name); x.style = ''; x.toRange(); if (a.has_headers === false) c.workbook.worksheets.getItem(ws.name).getRange(bare(all.address)).getRow(0).remove(); else if (looks) c.workbook.worksheets.getItem(ws.name).getRange(bare(r.address)).setLooks(looks.looks); await c.sync(); }) });
      return { done: true, table: t.name, address: refOf(all.address) };
    }
    const t = ctx.workbook.tables.getItem(a.table), g = t.getRange(); t.load('name,style,showTotals,mark'); g.load('address'); await ctx.sync();
    const job = XL.store().jobs.find(j => j.key === t.mark || j.table === t.name), old = t.name, [name, addr] = split(g.address), style = t.style;
    if (a.action === 'to_range') {
      if (!await UI.approve({ title: `Turn table ${old} into normal cells?`, ref: refOf(g.address), yes: 'Convert', safe: !job, note: job ? `The auto table “${job.name}” loads its data here and will stop working.` : 'The data stays. Formulas that use the name of the table get cell addresses.' })) return NO;
      t.toRange(); await ctx.sync();
      UI.changed({ text: `Table ${old} is now normal cells`, ref: refOf(g.address), undo: () => run(async c => { const x = c.workbook.worksheets.getItem(name).tables.add(addr, true); x.style = style; x.name = old; if (job) x.mark = job.key; await c.sync(); }) });
      return { done: true };
    }
    const done = [], back = [];
    if (a.new_name) { t.name = a.new_name; done.push(`renamed to ${a.new_name}`); back.push(x => { x.name = old; }); }
    if (a.style) { t.style = a.style; done.push('style changed'); back.push(x => { x.style = style; }); }
    if (a.range) { t.resize(range(ctx, { ...a, sheet: a.sheet || name })); done.push('size changed'); back.push((x, c) => x.resize(c.workbook.worksheets.getItem(name).getRange(addr))); }
    if (a.show_totals != null || a.totals) {
      const on = a.show_totals ?? true, was = t.showTotals; t.showTotals = on; await ctx.sync();
      if (on) for (const [c, how] of Object.entries(a.totals || {})) t.setTotal(c, how);
      done.push(on ? 'totals row shown' : 'totals row hidden'); back.push(x => { x.showTotals = was; });
    }
    if (!done.length) throw new Error('Nothing to change: give new_name, style, range, show_totals or totals.');
    await ctx.sync();
    const now = a.new_name || old;
    if (a.new_name && job) await XL.saveJob({ key: job.key, table: now });
    UI.changed({ text: `Table ${old}: ${done.join(', ')}`, undo: () => run(async c => { const x = c.workbook.tables.getItem(now); for (const f of back.reverse()) { f(x, c); await c.sync(); } if (a.new_name && job) await XL.saveJob({ key: job.key, table: old }); }) });
    return { done: true, table: now };
  });

  /* ---------- pivot tables ---------- */
  const PLACES = ['filters', 'columns', 'rows', 'values'], fields = l => l.map(f => typeof f === 'string' ? { field: f } : f), PIVOT = 'name,cells,source,fields,rows,columns,filters,values,calculated,groups,sort';
  const seen = p => ({ name: p.name, cells: refOf(p.cells), source: p.source, all_fields: p.fields, rows: p.rows, columns: p.columns, filters: p.filters, values: p.values.map(v => Object.fromEntries(Object.entries(v).filter(([, x]) => x != null))),
    ...(p.groups.length ? { groups: p.groups } : {}), ...(p.calculated.length ? { calculated: p.calculated } : {}), ...(p.sort.some(x => x.order === 'descending' || x.order !== 'manual' && x.by !== x.field) ? { sort: p.sort.filter(x => x.order !== 'manual') } : {}) });
  const UNITS = ['days', 'months', 'quarters', 'years'], PERCENT = /^percent_(?!difference)|^percent_difference/, NEEDS_FIELD = ['percent_of', 'difference_from', 'percent_difference_from', 'running_total', 'percent_running_total', 'rank_up', 'rank_down'];
  ops.pivot = a => run(async ctx => {
    one(a, ['read', 'create', 'change', 'refresh', 'delete']);
    const set = o => Object.fromEntries(Object.entries({ layout: o.layout, style: o.style, grandRows: o.total_row, grandColumns: o.total_column, subtotals: o.subtotals, repeatLabels: o.repeat_labels }).filter(([, v]) => v != null));
    const from = async o => { const [s, r] = split(o.source), t = ctx.workbook.tables.getItemOrNullObject(o.source); t.load('name'); await ctx.sync(); return t.isNullObject ? sheet(ctx, s || o.source_sheet || o.sheet).getRange(r) : t.name; };
    for (const g of a.group || []) if (!g.field || !g.by?.length || g.by.some(u => !UNITS.includes(u))) throw new Error(`group needs field, and by: ${UNITS.join(', ')}.`);
    for (const v of fields(a.values || [])) if (NEEDS_FIELD.includes(v.show_as) && !v.base_field) throw new Error(`show_as ${v.show_as} needs base_field: the field in rows or columns to go along, e.g. the months.`);
    const lay = async p => {
      const parts = [];  // what the months, quarters and years of a date are called, which depends on the version of Excel
      for (const g of a.group || []) { const got = p.group(g.field, g.by); await ctx.sync(); parts.push(...got.value.map(([unit, name]) => ({ of: g.field, unit, name }))); }
      for (const c of a.calculated || []) { p.setCalculated(c.name, c.formula ? '=' + c.formula.replace(/^=/, '') : null); await ctx.sync(); }
      const same = (x, y) => XL.norm(x) === XL.norm(y), part = f => parts.find(x => same(x.name, f) || same(`${x.unit} (${x.of})`, f) || same(x.unit, f))?.name, named = new Set(PLACES.slice(0, 3).flatMap(k => fields(a[k] || []).map(f => part(f.field))));
      const real = f => parts.some(x => same(x.of, f)) ? parts.filter(x => same(x.of, f)).map(x => x.name) : [part(f) || f];
      const spread = k => k === 'values' ? fields(a[k]).map(v => ({ ...v, ...(v.base_field ? { base_field: real(v.base_field).at(-1) } : {}), ...(PERCENT.test(v.show_as) && !v.format ? { format: '0.0%' } : {}) }))
        : fields(a[k]).flatMap(f => part(f.field) || !parts.some(x => same(x.of, f.field)) ? [{ ...f, field: part(f.field) || f.field }] : real(f.field).filter(x => !named.has(x)).map(field => ({ ...f, field })));
      for (const k of PLACES) if (a[k]) { p.setFields(k, spread(k)); await ctx.sync(); }
      p.set(set(a)); for (const x of a.sort || []) p.sortBy(real(x.field).at(-1), x.descending ? 'descending' : 'ascending', x.by || null);
      await ctx.sync();
    };
    const result = async p => { p.load(PIVOT); await ctx.sync(); const r = p.getRange().getUsedRangeOrNullObject(); r.load('address,values'); await ctx.sync(); return { done: true, ...seen(p), first_rows: r.isNullObject ? [] : r.values.slice(0, 12) }; };
    /* A pivot table grows over what is beside and below it without asking */
    const room = async (ws, row, column, own) => {
      const near = ws.getRangeByIndexes(row, column, 1048576 - row, Math.min(40, 16384 - column)), u = filled(near), o = own && filled(own); await ctx.sync();
      return u.isNullObject || own && u.address === o.address || await UI.approve({ title: 'The pivot table may grow over other cells. Go on?', ref: refOf(u.address), yes: 'Go on', note: FINAL });
    };
    if (a.action === 'create') {
      if (!a.source || !a.name || !a.values && !a.rows) throw new Error('create needs name, source, and rows or values.');
      const taken = ctx.workbook.pivotTables.getItemOrNullObject(a.name), source = await from(a); taken.load('name'); await ctx.sync();
      if (!taken.isNullObject) throw new Error(`There is a pivot table named ${a.name} already.`);
      let ws, made = false, cell = 'A3';
      if (a.to) { const [s, c] = split(a.to); ws = sheet(ctx, s || a.sheet); cell = c; const x = ws.getRange(c); x.load('rowIndex,columnIndex'); await ctx.sync(); if (!await room(ws, x.rowIndex, x.columnIndex)) return NO; }
      else { [ws, made] = await sheetOrNew(ctx, a.name.replace(/[\\/?*[\]:']/g, ' ').slice(0, 31).trim()); if (!made) throw new Error(`There is a sheet named ${a.name} already. Give to: the cell where the pivot table starts.`); }
      ws.load('name'); await ctx.sync();
      const p = ws.pivotTables.add(cell, source, a.name);
      try { await ctx.sync(); await lay(p); } catch (e) { await run(async c => { const x = c.workbook.pivotTables.getItemOrNullObject(a.name); x.load('name'); await c.sync(); if (!x.isNullObject) x.delete(); if (made) c.workbook.worksheets.getItem(ws.name).delete(); await c.sync(); }).catch(() => {}); throw e; }
      const out = await result(p);
      UI.changed({ text: `Made pivot table ${a.name}`, ref: out.cells, undo: () => made ? dropSheet(ws.name, bare(out.cells)) : run(async c => { c.workbook.pivotTables.getItem(a.name).delete(); await c.sync(); }) });
      return out;
    }
    const p = ctx.workbook.pivotTables.getItem(a.name); p.load(PIVOT); await ctx.sync();
    const before = seen(p), order = p.sort;
    if (a.action === 'read') return result(p);
    const own = p.getRange(), corner = own.getCell(0, 0); corner.load('rowIndex,columnIndex'); await ctx.sync();
    if (a.action === 'delete') {
      if (!await UI.approve({ title: `Delete the pivot table ${a.name}?`, ref: before.cells, yes: 'Delete', note: `The data that it adds up stays. ${FINAL}` })) return NO;
      p.delete(); await ctx.sync(); UI.changed({ text: `Deleted pivot table ${a.name}`, ref: before.cells }); return { done: true };
    }
    if (!await room(own.worksheet, corner.rowIndex, corner.columnIndex, own)) return NO;
    if (a.action === 'refresh') { p.refresh(); const out = await result(p); UI.changed({ text: `Refreshed pivot table ${a.name}`, ref: out.cells }); return out; }
    if (a.source) { p.set({ source: await from(a) }); await ctx.sync(); }
    await lay(p); const out = await result(p);
    UI.changed({ text: `Changed pivot table ${a.name}`, ref: out.cells, undo: a.source ? null : () => run(async c => {
      const x = c.workbook.pivotTables.getItem(a.name);
      for (const g of a.group || []) { x.group(g.field, before.groups?.find(b => XL.norm(b.field) === XL.norm(g.field))?.by || null); await c.sync(); }
      for (const k of PLACES) if (a[k] || a.group && k !== 'values') { x.setFields(k, fields(before[k])); await c.sync(); }
      for (const f of a.calculated || []) { x.setCalculated(f.name, before.calculated?.find(b => XL.norm(b.name) === XL.norm(f.name))?.formula || null); await c.sync(); }
      for (const f of a.sort || []) { const o = order.find(b => XL.norm(b.field) === XL.norm(f.field)); if (o) x.sortBy(o.field, o.order, o.by); } await c.sync();
    }) });
    return out;
  });

  /* ---------- notes ---------- */
  ops.note = a => run(async ctx => {
    one(a, ['list', 'set', 'delete']);
    if (a.action === 'list') { const ws = sheet(ctx, a.sheet), l = ws.getNotes(); await ctx.sync(); return { notes: l.value }; }
    const r = range(ctx, { ...a, range: a.cell }).getCell(0, 0), l = r.worksheet.getNotes(); r.load('address'); await ctx.sync();
    const [name, addr] = split(r.address), old = l.value.find(x => x.cell === addr), was = old && (old.note ?? old.comment), ref = refOf(r.address);
    if (a.action === 'delete' && !old) return { done: true, note: 'There is no note here.' };
    if (a.action === 'set' && !a.text) throw new Error('set needs text.');
    if (old && !await UI.approve({ title: a.action === 'delete' ? `Delete this ${old.comment ? 'comment' : 'note'}?` : `Replace this ${old.comment ? 'comment' : 'note'}?`, ref, yes: a.action === 'delete' ? 'Delete' : 'Replace', safe: !old.comment, note: `“${was.slice(0, 200)}”${old.answers?.length ? ` and ${n(old.answers.length, 'answer')}` : ''}, by ${old.author}` })) return NO;
    r.setNote(a.action === 'delete' ? null : a.text); await ctx.sync();
    UI.changed({ text: a.action === 'delete' ? 'Deleted the note in' : 'Added a note to', ref, undo: old?.comment ? null : () => run(async c => { c.workbook.worksheets.getItem(name).getRange(addr).setNote(was ?? null); await c.sync(); }) });
    return { done: true };
  });

  /* ---------- printing ---------- */
  const PAGE = ['orientation', 'paper', 'print_area', 'title_rows', 'title_columns', 'fit_wide', 'fit_tall', 'scale', 'center'], CORNERS = { header_left: 'LeftHeader', header_center: 'CenterHeader', header_right: 'RightHeader', footer_left: 'LeftFooter', footer_center: 'CenterFooter', footer_right: 'RightFooter' };
  const paged = p => ({ ...Object.fromEntries(PAGE.filter(k => !isBlank(p[k])).map(k => [k, p[k]])), ...Object.fromEntries(Object.entries(CORNERS).filter(([, k]) => p[k]).map(([k, c]) => [k, p[c]])) });
  ops.page = a => run(async ctx => {
    const ws = sheet(ctx, a.sheet), was = ws.getPage(); ws.load('name'); await ctx.sync();
    const o = given(a, PAGE), name = ws.name; for (const k in CORNERS) if (a[k] != null) o[CORNERS[k]] = a[k];
    if (!Object.keys(o).length) return paged(was.value);
    for (const k of ['print_area', 'title_rows', 'title_columns']) if (o[k]) o[k] = absolute(bare(o[k]));
    ws.setPage(o); const now = ws.getPage(); await ctx.sync();
    UI.changed({ text: `Changed how “${name}” prints`, undo: () => run(async c => { c.workbook.worksheets.getItem(name).setPage(was.value); await c.sync(); }) });
    return { done: true, page: paged(now.value) };
  });

  /* ---------- text boxes, pictures, slicers ---------- */
  ops.shape = a => run(async ctx => {
    one(a, ['list', 'add_text', 'add_picture', 'add_slicer', 'change', 'delete']);
    const ws = sheet(ctx, a.sheet); ws.shapes.load('items/name,items/kind,items/cells,items/text'); ws.load('name'); await ctx.sync();
    const list = ws.shapes.items, name = ws.name, look = given(a, ['text', 'fill', 'border', 'color', 'size', 'bold']), of = (c, s) => c.workbook.worksheets.getItem(name).shapes.getItem(s);
    if (a.action === 'list') return { shapes: list.map(s => ({ name: s.name, kind: s.kind, cells: s.cells, text: s.text || undefined })) };
    if (a.action.startsWith('add_')) {
      const kind = a.action.slice(4); if (!a.cells) throw new Error('Give cells: where it goes, e.g. H2:K8.');
      if (kind === 'text' && !a.text || kind === 'picture' && !a.data || kind === 'slicer' && !(a.of && a.field)) throw new Error({ text: 'add_text needs text.', picture: 'add_picture needs file.', slicer: 'add_slicer needs of (a table or a pivot table) and field.' }[kind]);
      let s;
      if (kind === 'slicer') { const t = ctx.workbook.tables.getItemOrNullObject(a.of); t.load('name'); await ctx.sync(); s = ws.shapes.addSlicer(t.isNullObject ? ctx.workbook.pivotTables.getItem(a.of) : t, a.field, bare(a.cells)); }
      else s = ws.shapes.add(kind, kind === 'text' ? a.text : a.data, bare(a.cells));
      await ctx.sync(); if (kind === 'text') { delete look.text; s.set(look); } if (a.name) s.set({ name: a.name });
      s.load('name,cells'); await ctx.sync();
      const made = s.name;
      UI.changed({ text: { text: 'Added a text box at', picture: 'Added a picture at', slicer: `Added a slicer for ${a.field} at` }[kind], ref: quote(name) + '!' + s.cells, undo: () => run(async c => { of(c, made).delete(); await c.sync(); }) });
      return { done: true, name: made, cells: s.cells };
    }
    const s = ws.shapes.getItem(a.name); s.load('name,kind,cells,text'); await ctx.sync();
    if (a.action === 'delete') {
      if (!await UI.approve({ title: `Delete “${s.name}”?`, ref: quote(name) + '!' + s.cells, yes: 'Delete', note: (s.text ? `It says: “${s.text.slice(0, 200)}”. ` : '') + FINAL })) return NO;
      const said = s.name; s.delete(); await ctx.sync(); UI.changed({ text: `Deleted “${said}”` }); return { done: true };
    }
    const now = a.new_name || s.name, old = s.name, before = { ...(a.cells ? { place: s.cells } : {}), ...(a.text != null ? { text: s.text } : {}), ...(a.new_name ? { name: old } : {}) };
    s.set({ ...look, ...(a.cells ? { place: bare(a.cells) } : {}), ...(a.new_name ? { name: a.new_name } : {}) }); s.load('cells'); await ctx.sync();
    UI.changed({ text: `Changed “${old}”`, ref: quote(name) + '!' + s.cells, undo: Object.keys(look).some(k => k !== 'text') ? null : () => run(async c => { of(c, now).set(before); await c.sync(); }) });
    return { done: true, name: now, cells: s.cells };
  });

  /* ---------- what a cell must be for a result ---------- */
  ops.goal = a => run(async ctx => {
    const cell = where => { const [s, c] = split(where); return sheet(ctx, s || a.sheet).getRange(c); };
    const formula = cell(a.cell), input = cell(a.by_changing);
    for (const r of [formula, input]) r.load('address,cellCount,formulas,values'); await ctx.sync();
    if (formula.cellCount > 1 || input.cellCount > 1) throw new Error('cell and by_changing are one cell each.');
    const isFormula = r => String(r.formulas[0][0]).startsWith('='), was = input.values[0][0];
    if (!isFormula(formula)) throw new Error(`${a.cell} holds no formula, so it does not follow ${a.by_changing}.`);
    if (isFormula(input) || !isBlank(was) && typeof was !== 'number') throw new Error(`${a.by_changing} must hold a number that somebody typed. Now it holds ${isFormula(input) ? 'a formula' : 'text'}.`);
    const seek = formula.seekGoal(a.target, input); await ctx.sync();
    const [value, result] = seek.value, near = x => typeof x === 'number' && Math.abs(x - a.target) <= Math.max(Math.abs(a.target), 1) * 1e-6;
    if (!near(result)) return { found: false, was, closest: { value, result }, note: 'Nothing was changed. Excel searches from the number that is there now, so a start closer to the answer can help. There may also be no answer.' };
    const r = await ops.write({ cell: input.address, values: [[+value.toPrecision(10)]] });
    formula.load('values,text'); await ctx.sync();
    return { found: true, ...(r.written ? {} : { written: false, reason: r.reason }), cell: input.address, was, value: +value.toPrecision(10), result: r.written ? formula.values[0][0] : result, shown_as: r.written ? formula.text[0][0] : undefined };
  });

  /* ---------- what if ---------- */
  ops.what_if = a => run(async ctx => {
    one(a, ['table', 'compare', 'list', 'save', 'show', 'delete']);
    const cell = where => { const [s, c] = split(where); return sheet(ctx, s || a.sheet).getRange(c); }, isFormula = r => String(r.formulas[0][0]).startsWith('=');
    const inputs = async list => {
      const all = list.map(cell); for (const r of all) r.load('address,cellCount,rowIndex,columnIndex,formulas,values,numberFormat'); await ctx.sync();
      all.forEach((r, i) => { if (r.cellCount > 1) throw new Error(`${list[i]} must be one cell.`); });
      return all;
    };
    const typed = (r, where) => { if (isFormula(r)) throw new Error(`${where} holds a formula. What changes must be a cell with a value that somebody typed.`); };
    if (a.action === 'compare') {
      const S = a.scenarios || [], out = a.results || []; if (!S.length || S.length > 50 || !out.length) throw new Error('compare needs scenarios (at most 50) and results: the cells with the outcome.');
      const saved = S.some(x => !x.cells) ? sheet(ctx, a.sheet).getScenarios() : null; if (saved) await ctx.sync();
      const cases = S.map(x => { if (x.cells) return Object.entries(x.cells); const old = saved.value.find(y => y.name.toLowerCase() === String(x.name).toLowerCase()); if (!old) throw new Error(`There is no saved scenario named ${x.name} on this sheet. Give its cells.`); return each(old.cells).map((c, i) => [c, old.values[i]]); });
      const names = [...new Set(cases.flat().map(([c]) => c))], I = await inputs(names), R = await inputs(out); I.forEach((r, i) => typed(r, names[i]));
      R.forEach((r, i) => { if (!isFormula(r)) throw new Error(`${out[i]} holds no formula, so nothing changes it.`); });
      const places = [...new Set(I.map(r => r.address))], first = places.map(p => I.find(r => r.address === p)), at = c => places.indexOf(I[names.indexOf(c)].address);
      const got = ctx.workbook.tryOut(first, [places.map(() => null), ...cases.map(x => { const row = places.map(() => null); for (const [c, v] of x) row[at(c)] = serial(v); return row; })], R); await ctx.sync();
      return { scenarios: ['Now', ...S.map((x, i) => x.name || `Scenario ${i + 1}`)], inputs: first.map((r, i) => ({ cell: r.address, values: [r.values[0][0], ...cases.map(x => x.filter(([c]) => at(c) === i).map(([, v]) => v).at(-1) ?? r.values[0][0])] })), outcomes: R.map((r, i) => ({ cell: r.address, values: got.value.map(x => x[i]) })), note: 'Nothing was changed in the workbook.' };
    }
    if (a.action === 'table') {
      const list = [a.formulas].flat().filter(Boolean), { down, across } = a;
      if (!list.length || !a.to || !down?.cell || !down.values?.length) throw new Error('table needs formulas (the cells with the outcome), down (the cell to change, and its values) and to (the top left cell of the table).');
      if (across && (list.length > 1 || !across.cell || !across.values?.length)) throw new Error('With across, give one formula, and the cell and values of across.');
      const rows = down.values.length + 1, cols = 1 + (across ? across.values.length : list.length); if (rows * cols > 2500) throw new Error('This table is too large. Excel calculates the whole workbook for each of its cells: at most 2,500.');
      const F = await inputs(list), I = await inputs([down.cell, ...(across ? [across.cell] : [])]), to = cell(a.to).getCell(0, 0).getResizedRange(rows - 1, cols - 1), ws = to.worksheet; to.load('address,rowIndex,columnIndex'); ctx.workbook.load('calculationMode'); await ctx.sync();
      typed(I[0], down.cell); if (across) typed(I[1], across.cell); F.forEach((r, i) => { if (!isFormula(r)) throw new Error(`${list[i]} holds no formula, so nothing changes it.`); });
      const on = split(to.address)[0], other = I.find(r => split(r.address)[0] !== on); if (other) throw new Error(`Excel only makes this table on the sheet of the cells that it changes: give to on ${split(other.address)[0]}.`);
      if (I.some(r => r.rowIndex >= to.rowIndex && r.rowIndex < to.rowIndex + rows && r.columnIndex >= to.columnIndex && r.columnIndex < to.columnIndex + cols)) throw new Error('The table would cover the cell that it changes. Give another place.');
      const before = await keepAll(ctx, to), busy = before.cells.flat().filter(v => !isBlank(v)).length; if (busy) throw new Error(`${n(busy, 'cell')} in ${bare(to.address)} ${busy > 1 ? 'are' : 'is'} filled already. Give an empty place.`);
      const point = r => '=' + (split(r.address)[0] === on ? bare(r.address) : quote(split(r.address)[0]) + '!' + bare(r.address)), clear = async c => { const x = c.workbook.worksheets.getItem(on).getRange(bare(to.address)); x.clear('Contents'); await c.sync(); putBack(x, before); await c.sync(); };
      try {
        const top = to.getRow(0), left = to.getColumn(0), body = to.getCell(1, 1).getResizedRange(rows - 2, cols - 2);
        top.formulas = [[across ? point(F[0]) : '', ...(across ? across.values.map(serial) : F.map(point))]]; to.getCell(1, 0).getResizedRange(rows - 2, 0).formulas = down.values.map(v => [serial(v)]);
        to.makeDataTable(across ? I[1] : null, I[0]); top.look({ bold: true, fill: '#F2F2F2' }); left.look({ bold: true, fill: '#F2F2F2' });
        left.look({ numberFormat: I[0].numberFormat[0][0] }); (across ? top : body).look({ numberFormat: across ? I[1].numberFormat[0][0] : F[0].numberFormat[0][0] });
        if (across) body.look({ numberFormat: F[0].numberFormat[0][0] }); else F.forEach((r, i) => to.getColumn(1 + i).look({ numberFormat: r.numberFormat[0][0] }));
        to.getCell(0, 0).look({ numberFormat: F[0].numberFormat[0][0] }); to.load('values'); await ctx.sync();
      } catch (e) { await run(clear).catch(() => {}); throw e; }
      const ref = refOf(to.address), values = to.values, results = values.slice(1).flatMap(r => r.slice(1));
      UI.changed({ text: 'Made a what-if table', ref, undo: () => run(clear) });
      return { done: true, address: ref, values: values.slice(0, 30), ...(new Set(results).size === 1 && results.length > 1 ? { warning: 'All results are the same. The formula may not depend on the cells that change.' } : {}), ...(ctx.workbook.calculationMode !== 'Automatic' ? { note: 'Calculation is not automatic in this Excel, so the table follows the model only after F9.' } : { note: 'The table follows the model by itself. Excel does not allow changing one cell of its results.' }) };
    }
    /* Scenarios that Excel keeps with the sheet: Data, What-If Analysis, Scenario Manager */
    const ws = sheet(ctx, split(Object.keys(a.cells || {})[0] || '')[0] || a.sheet), l = ws.getScenarios(); ws.load('name'); await ctx.sync();
    if (a.action === 'list') return { sheet: ws.name, scenarios: l.value };
    if (!a.name) throw new Error(`${a.action} needs name.`);
    const old = l.value.find(x => x.name.toLowerCase() === a.name.toLowerCase()), name = ws.name, again = f => run(async c => { const s = c.workbook.worksheets.getItem(name); f(s); await c.sync(); }), put = (s, x) => s.addScenario(x.name, x.cells, x.values, x.comment ?? null);
    if (a.action === 'save') {
      const names = Object.keys(a.cells || {}); if (!names.length || names.length > 32) throw new Error('save needs cells: 1 to 32 cells with their value in this scenario.');
      if (names.some(c => split(c)[0] && split(c)[0] !== name)) throw new Error('The cells of one scenario must be on one sheet.');
      const I = await inputs(names.map(c => quote(name) + '!' + bare(c))); I.forEach((r, i) => typed(r, names[i]));
      const now = { name: a.name, cells: I.map(r => bare(r.address)).join(','), values: names.map(c => serial(a.cells[c])), comment: a.comment };
      if (old) ws.deleteScenario(old.name); put(ws, now);
      try { await ctx.sync(); } catch (e) { if (old) await again(s => put(s, old)).catch(() => {}); throw e; }
      UI.changed({ text: `${old ? 'Changed' : 'Saved'} the scenario “${a.name}” on “${name}”`, undo: () => again(s => { s.deleteScenario(a.name); if (old) put(s, old); }) });
      return { done: true, note: 'The user finds it under Data, What-If Analysis, Scenario Manager. The cells were not changed.' };
    }
    if (!old) throw new Error(`There is no scenario named ${a.name} on ${name}. There are: ${l.value.map(x => x.name).join(', ') || 'none'}.`);
    if (a.action === 'delete') { ws.deleteScenario(old.name); await ctx.sync(); UI.changed({ text: `Deleted the scenario “${old.name}”`, undo: () => again(s => put(s, old)) }); return { done: true }; }
    const areas = old.cells.split(','), before = []; for (const x of areas) before.push(await snapshot(ctx, ws.getRange(x)));
    const was = before.flatMap(b => b.cells.flat()), diff = each(old.cells).map((c, i) => ({ cell: c, before: was[i], after: old.values[i] })).filter(d => String(d.before) !== String(d.after));
    if (!diff.length) return { done: true, note: 'The cells hold these values already.' };
    if (!await UI.approve({ title: `Use the scenario “${old.name}”?`, yes: 'Use it', safe: true, ref: quote(name) + '!' + areas[0], diff: diff.slice(0, 4), more: Math.max(0, diff.length - 4) })) return NO;
    ws.showScenario(old.name); await ctx.sync();
    UI.changed({ text: `Filled in the scenario “${old.name}” on`, ref: quote(name) + '!' + areas[0], undo: () => run(async c => { const s = c.workbook.worksheets.getItem(name); areas.forEach((x, i) => putBack(s.getRange(x), before[i])); await c.sync(); }) });
    return { done: true, changed: diff };
  });
  /* 'B1:B2,D4' → B1, B2, D4: in the order in which Excel gives the values */
  const each = list => list.split(',').flatMap(x => { const [p, q = p] = bare(x).split(':').map(y => /^([A-Z]+)(\d+)$/i.exec(y)), no = t => [...t.toUpperCase()].reduce((m, ch) => m * 26 + ch.charCodeAt(0) - 64, 0) - 1, out = []; for (let i = +p[2]; i <= +q[2]; i++) for (let j = no(p[1]); j <= no(q[1]); j++) out.push(colName(j) + i); return out; });

  /* ---------- cleaning columns ---------- */
  const SPACES = /[\s\u00a0\u2000-\u200b\u202f\u3000\ufeff]+/g, tidy = s => s.normalize('NFC').replace(/[\u0000-\u0008\u000e-\u001f\u007f]/g, '').replace(SPACES, ' ').trim(), MONTHS = ['jan', 'feb', 'mar', 'apr', 'may', 'jun', 'jul', 'aug', 'sep', 'oct', 'nov', 'dec'];
  const NUMBER = /^[-+(]?\d[\d.,\s']*\)?-?$/, DATE = /^(\d{1,4})[/.\-\s](\d{1,2}|[a-z]{3,9})[/.\-\s,]+(\d{1,4})(?:[\sT]+(\d{1,2}):(\d\d)(?::(\d\d)(?:\.\d+)?)?)?$/i;
  /* '1.234,5' and '(1,234.5)' → a number. sign: what stands before the decimals. null: this is no number */
  function toNumber(s, sign) {
    const percent = /%$/.test(s), x = s.replace(/%$|^[$€£¥₫]|[$€£¥₫]$|^-(?=[$€£¥₫])/g, '').replace(/^[$€£¥₫]/, '').replace(/\s*(VND|USD|EUR|đ)$/i, '').trim(), minus = /^\(.*\)$|^-|-$/.test(x) || /^-[$€£¥₫]/.test(s);
    if (!NUMBER.test(x)) return null;
    const bare = x.replace(/[()\s'+-]/g, ''), other = sign === '.' ? ',' : '.', [whole, part = '', ...more] = bare.split(sign);
    if (more.length || part.includes(other) || whole.includes(other) && !/^\d{1,3}([.,]\d{3})+$/.test(whole) || /^0\d/.test(whole) || bare.replace(/\D/g, '').length > 15) return null;
    return Number((minus ? '-' : '') + whole.split(other).join('') + '.' + (part || '0')) / (percent ? 100 : 1);
  }
  /* Which sign stands before the decimals: '1.234,5', '1,5' and '1,234,567' tell it, '1,234' does not */
  function decimal(texts) {
    const says = { '.': 0, ',': 0 }; let open = 0;
    for (const s of texts) {
      const d = s.replace(/[^\d.,]/g, '').replace(/^[.,]+|[.,]+$/g, ''), dots = d.split('.').length - 1, commas = d.split(',').length - 1; if (!dots && !commas) continue;
      if (dots && commas) says[d.lastIndexOf('.') > d.lastIndexOf(',') ? '.' : ',']++;
      else if (dots + commas > 1) says[dots ? ',' : '.']++;
      else if (/[.,]\d{3}$/.test(d) && !/^0[.,]/.test(d)) open++;
      else says[dots ? '.' : ',']++;
    }
    return says['.'] && says[','] ? 'both' : says['.'] ? '.' : says[','] ? ',' : open ? null : '.';
  }
  /* A date as Excel counts it, or null. order: DMY, MDY or YMD */
  function toDate(s, order) {
    const packed = /^(19|20)\d{6}$/.test(s), m = packed ? [s, s.slice(0, 4), s.slice(4, 6), s.slice(6)] : DATE.exec(s); if (!m) return null;
    const word = isNaN(m[2]) && MONTHS.indexOf(m[2].slice(0, 3).toLowerCase()) + 1; if (word === 0) return null;
    let [y, mo, d] = m[1].length === 4 ? [m[1], m[2], m[3]] : word || order === 'DMY' ? [m[3], m[2], m[1]] : order === 'MDY' ? [m[3], m[1], m[2]] : [m[1], m[2], m[3]];
    y = +y; if (y < 100) y += y < 30 ? 2000 : 1900; mo = word || +mo; d = +d;
    const t = new Date(Date.UTC(y, mo - 1, d)); if (y < 1901 || y > 9999 || t.getUTCMonth() !== mo - 1 || t.getUTCDate() !== d) return null;
    return t / 864e5 + 25569 + (m[4] ? (+m[4] * 3600 + +m[5] * 60 + +(m[6] || 0)) / 86400 : 0);
  }
  function dayFirst(texts) {
    let dmy = 0, mdy = 0, open = 0;
    for (const s of texts) { const m = DATE.exec(s); if (!m || m[1].length === 4 || isNaN(m[2])) continue; if (+m[1] > 12) dmy++; else if (+m[2] > 12) mdy++; else open++; }
    return dmy && mdy ? 'both' : dmy ? 'DMY' : mdy ? 'MDY' : open ? null : 'YMD';
  }
  const CLEAN = {
    trim: (c, s) => c.each(v => typeof v === 'string' ? tidy(v) : v),
    to_number: (c, s) => {
      const texts = c.texts(v => NUMBER.test(v.replace(/[%$€£¥₫]|\s*(VND|USD|EUR|đ)$/gi, '').trim())), sign = s.decimal || decimal(texts);
      if (sign === 'both') throw new Error(`Column ${c.name} writes decimals in two ways, with a dot and with a comma. Give decimal for the rows that belong together, and clean them apart.`);
      if (!sign) throw new Error(`In column ${c.name}, ${texts.find(t => /[.,]/.test(t))} can be a number with decimals or a number of thousands. Ask the user, then give decimal: "." or ",".`);
      let percent = 0, all = 0; c.each(v => { if (typeof v !== 'string') return v; const t = tidy(v), x = toNumber(t, sign); if (x === null) return v; all++; if (/%$/.test(t)) percent++; return x; }, 'no number');
      if (c.format === '@' || percent && percent === all) c.format = percent && percent === all ? '0.0%' : 'General';
    },
    to_date: (c, s) => {
      const texts = c.texts(v => DATE.test(v)), order = s.order || dayFirst(texts);
      if (order === 'both') throw new Error(`Column ${c.name} holds dates with the day first and dates with the month first. Give order for the rows that belong together, and clean them apart.`);
      if (!order) throw new Error(`In column ${c.name}, ${texts[0]} can have the day or the month first. Ask the user, then give order: DMY or MDY.`);
      const real = c.values.filter(v => typeof v === 'number' && v > 20000 && v < 80000), day = v => new Date((Math.floor(v) - 25569) * 864e5).getUTCDate();
      let n = 0; c.each(v => { if (typeof v !== 'string') return v; const x = toDate(tidy(v), order); if (x === null) return v; n++; return x; }, 'no date');
      if (n && (s.format || c.format === '@' || c.format === 'General' || c.format == null)) c.format = s.format || (real.length && c.dates) || 'm/d/yyyy';
      if (n && real.length && order !== 'YMD' && real.every(v => day(v) <= 12)) c.notes.push(`${real.length} cells were dates already, and all of them have a day of 12 or lower. Excel may have read those with day and month the wrong way round when the file was opened: check them.`);
    },
    fill_blanks: (c, s) => { let last = ''; const first = c.values.findIndex(v => !isBlank(v)); c.each((v, i) => { if (!isBlank(v)) { last = v; return v; } return s.value !== undefined && s.value !== null ? serial(s.value) : i > first && first >= 0 ? last : v; }, null, true); },
  };
  const STEPS = ['trim', 'to_number', 'to_date', 'fill_blanks', 'split'], WORDS = { trim: 'spaces removed', to_number: 'text to numbers', to_date: 'text to dates', fill_blanks: 'blanks filled', split: 'split' };
  ops.clean = a => run(async ctx => {
    if (!a.steps?.length) throw new Error('clean needs steps.');
    for (const s of a.steps) { if (!STEPS.includes(s.do)) throw new Error(`do must be one of: ${STEPS.join(', ')}`); if (s.do === 'split' && (!s.by || !(s.into?.length > 1) || s.columns?.length !== 1)) throw new Error('split needs one column, by (what stands between the parts) and into (the names of the new columns, 2 or more).'); }
    const { t, r, heads, name, table } = await target(ctx, a), used = filled(r); used.load('rowIndex,rowCount'); if (t) t.load('showTotals'); await ctx.sync();
    const count = used.isNullObject ? 0 : used.rowIndex + used.rowCount - r.rowIndex - 1 - (t?.showTotals ? 1 : 0); if (count < 1) throw new Error('There are no rows below the headings.');
    const wanted = s => s.columns?.length ? s.columns : heads.filter(h => h), made = a.steps.filter(s => s.do === 'split').flatMap(s => s.into), isNew = c => made.some(m => XL.norm(m) === XL.norm(c));
    const cols = [...new Set(a.steps.flatMap(s => wanted(s).filter(c => !isNew(c)).map(c => place(c, heads, r))))].sort((x, y) => x - y);
    if (count * cols.length > UNDO_MAX) throw new Error(`${(count * cols.length).toLocaleString('en-GB')} cells is too much to bring back with Undo. Clean fewer columns at a time.`);
    const body = r.getCell(1, 0).getResizedRange(count - 1, r.columnCount - 1), merged = body.getMergedAreasOrNullObject(), V = await readCols(ctx, body, count, cols, 'values'), FX = await readCols(ctx, body, count, cols, 'formulas');
    const L = cols.map(j => body.getColumn(j).getLooks(['numberFormat'])); await ctx.sync();
    if (!merged.isNullObject && a.steps.some(s => s.do === 'fill_blanks')) { const m = merged.items.find(m => cols.some(j => r.columnIndex + j >= m.columnIndex && r.columnIndex + j < m.columnIndex + m.columnCount)); if (m) throw new Error(`There are merged cells in this column, e.g. at ${colName(m.columnIndex)}${m.rowIndex + 1}. Unmerge them first, then fill the blanks.`); }
    const examples = [], left = {}, notes = [], done = {};
    const column = (title, j, values, formulas, formats) => ({
      name: title, j, values, formulas, notes, touched: false, format: formats.length === 1 ? formats[0] : formats.includes('@') ? '@' : undefined, was: formats, dates: formats.find(f => f !== 'General' && /[dy]/i.test(String(f).replace(/\[[^\]]*\]|"[^"]*"/g, ''))),
      texts(test) { return this.values.filter((v, i) => typeof v === 'string' && v && !isF(this.formulas[i])).map(tidy).filter(test).slice(0, 20000); },
      /* change: the new value of a cell. why: what to say of a text that stays. blanks: also the empty cells */
      each(change, why, blanks) {
        this.values.forEach((v, i) => {
          if (isF(this.formulas[i]) && this.formulas[i] !== v || this.formulas[i] === '' && !isBlank(v) || isBlank(v) && !blanks) return;  // a formula, or a result of one beside it
          const x = change(v, i), at = colName(r.columnIndex + this.j) + (r.rowIndex + 2 + i);
          if (x === v) { if (why && typeof v === 'string') { const l = left[`${this.name}: ${why}`] ||= { count: 0, examples: [] }; l.count++; if (l.examples.length < 8) l.examples.push(`${at} ${v.slice(0, 40)}`); } return; }
          this.values[i] = x; this.formulas[i] = x; this.touched = true; changed.add(this.j + ':' + i); done[this.now] = (done[this.now] || 0) + 1; if (examples.filter(e => e.step === this.now).length < 3) examples.push({ step: this.now, cell: at, before: isBlank(v) ? '(blank)' : v, after: x });
        });
      },
    });
    const changed = new Set(), all = new Map(cols.map((j, k) => [j, column(heads[j], j, V.map(x => x[j]), FX.map(x => x[j]), [...new Set(L[k].value.numberFormat.map(b => b[4]))])])), before = new Map([...all].map(([j, c]) => [j, c.formulas.map((f, i) => isF(f) && f !== c.values[i] ? f : asText(f))])), fresh = [];
    const find = c => fresh.find(x => XL.norm(x.name) === XL.norm(c)) || all.get(place(c, heads, r));
    for (const s of a.steps) for (const c of wanted(s).map(find)) {
      c.now = s.do;
      if (s.do !== 'split') { CLEAN[s.do](c, s); continue; }
      const parts = c.values.map(v => { const p = String(v).split(s.by).map(x => x.trim()); return p.length > s.into.length ? [...p.slice(0, s.into.length - 1), p.slice(s.into.length - 1).join(s.by)] : p; }), odd = parts.filter((p, i) => !isBlank(c.values[i]) && p.length < s.into.length).length;
      if (!parts.some(p => p.length > 1)) throw new Error(`No cell of column ${c.name} holds “${s.by}”.`);
      if (odd) notes.push(`${n(odd, 'row')} of ${c.name} had fewer parts than ${s.into.length}.`);
      s.into.forEach((title, k) => { const x = column(title, r.columnCount + fresh.length, parts.map(p => p[k] ?? ''), parts.map(p => p[k] ?? ''), ['General']); x.touched = true; fresh.push(x); });
      done.split = count; examples.push({ step: 'split', cell: colName(r.columnIndex + c.j) + (r.rowIndex + 2), before: c.values[0], after: parts[0].join(' | ') });
    }
    const touched = [...all.values()].filter(c => c.touched), total = [...changed].filter(k => +k.split(':')[0] < r.columnCount).length, ref = quote(name) + '!' + (touched.length ? colName(r.columnIndex + touched[0].j) : colName(r.columnIndex + r.columnCount)) + (r.rowIndex + 2) + ':' + colName(r.columnIndex + (fresh.length ? r.columnCount + fresh.length - 1 : touched.at(-1)?.j ?? 0)) + (r.rowIndex + 1 + count);
    const report = { steps: Object.fromEntries(Object.entries(done).map(([k, v]) => [WORDS[k], v])), ...(Object.keys(left).length ? { left_as_it_was: left } : {}), ...(notes.length ? { notes } : {}) };
    if (!touched.length && !fresh.length) return { done: false, reason: 'There was nothing to clean in these columns.', ...report };
    if (fresh.length && !t) { const room = filled(r.getColumnsAfter(fresh.length)); await ctx.sync(); if (!room.isNullObject) throw new Error(`The new columns go to the right of the range, but ${bare(room.address)} is filled. Insert ${n(fresh.length, 'column')} before ${colName(r.columnIndex + r.columnCount)} first.`); }
    if (fresh.length && heads.some(h => fresh.some(f => XL.norm(f.name) === XL.norm(h)))) throw new Error('One of the new columns has the name of a column that is there already.');
    if (!await UI.approve({ title: total ? `Clean ${n(total, 'cell')}?` : `Add ${n(fresh.length, 'column')}?`, yes: total ? 'Clean' : 'Add', safe: true, ref, note: Object.entries(report.steps).map(([k, v]) => `${k[0].toUpperCase() + k.slice(1)}: ${k === 'split' ? n(v, 'row') : n(v, 'cell')}.`).join(' '), diff: examples.slice(0, 6).map(({ cell, before, after }) => ({ cell, before, after })), more: 0 })) return NO;
    let wider = null; if (fresh.length && t) await XL.addColumns(table, fresh.map(f => f.name), c => { wider = c; });
    const write = (b, c, values) => { for (let i = 0; i < count; i += 50000) { const part = values.slice(i, i + 50000); b.getCell(i, c.j).getResizedRange(part.length - 1, 0).formulas = part.map(v => [v]); } };
    const bodyOf = c => c.workbook.worksheets.getItem(name).getRangeByIndexes(r.rowIndex + 1, r.columnIndex, count, r.columnCount + fresh.length), cellsOf = c => c.formulas.map((f, i) => isF(f) && f !== c.values[i] ? f : asText(f));
    const back = c => { const b = bodyOf(c); for (const x of touched) { b.getColumn(x.j).setLooks(L[cols.indexOf(x.j)].value); write(b, x, before.get(x.j)); } if (fresh.length && !t) c.workbook.worksheets.getItem(name).getRangeByIndexes(r.rowIndex, r.columnIndex + r.columnCount, count + 1, fresh.length).clear(); };
    try {
      await quiet(ctx, async () => {
        const b = bodyOf(ctx); if (fresh.length && !t) { const h = ctx.workbook.worksheets.getItem(name).getRangeByIndexes(r.rowIndex, r.columnIndex + r.columnCount, 1, fresh.length); h.formulas = [fresh.map(f => asText(f.name))]; }
        for (const c of [...touched, ...fresh]) { if (c.format && !(c.was.length === 1 && c.was[0] === c.format)) b.getColumn(c.j).look({ numberFormat: c.format }); write(b, c, cellsOf(c)); await ctx.sync(); }
      });
    } catch (e) { await run(async c => { back(c); await c.sync(); }).catch(() => {}); await wider?.undo().catch(() => {}); throw e; }
    UI.changed({ text: total ? `Cleaned ${n(total, 'cell')} in` : 'Added columns in', ref, size: 2 * count * (touched.length + fresh.length), undo: async () => await run(c => quiet(c, async () => {
      const b = bodyOf(c), now = touched.map(x => { const y = b.getColumn(x.j); y.load('formulas'); return y; }); await c.sync();
      const other = touched.some((x, k) => now[k].formulas.some((f, i) => String(f[0]) !== String(x.formulas[i])));
      if (other && !await UI.approve({ title: 'These cells have changed since then. Undo anyway?', ref, yes: 'Undo', note: 'The newer content is replaced by what was there before.' })) return false;
      back(c); await c.sync();
    })) === false ? false : wider?.undo() });
    return { done: true, address: ref, ...report, examples };
  });

  /* ---------- PowerPoint ---------- */
  const SLIDE_CELLS = 2000, slidesMade = new Map();  // id of a slide → where it is, for those of this chat
  ops.slides = a => run(async ctx => {
    one(a, ['look', 'add', 'remove']);
    const wb = ctx.workbook;
    if (a.action === 'look') {
      if (a.slide) { const png = wb.getSlideImage(a.file || null, a.slide); await ctx.sync(); return { png: png.value }; }
      const open = wb.getPresentations(); await ctx.sync();
      return { presentations: open.value, note: open.value.length ? 'The first one is in front.' : 'No presentation is open. add starts a new one.' };
    }
    if (a.action === 'remove') {
      const s = slidesMade.get(a.id); if (!s) throw new Error('Only slides that you added in this chat can be removed, with the id that add gave.');
      wb.removeSlide(s.file, a.id, s.shapes); await ctx.sync(); slidesMade.delete(a.id);
      UI.changed({ text: s.shapes ? `Took it off slide ${s.slide} of “${s.file}” again` : `Removed slide ${s.slide} from “${s.file}” again` });
      return { done: true };
    }
    if (a.chart && a.range) throw new Error('Give chart or range, not both: one thing on a slide.');
    if (!a.title && !a.slide) throw new Error('A new slide needs a title.');
    let item = null;
    if (a.chart) { item = sheet(ctx, a.sheet).charts.getItemOrNullObject(a.chart); await ctx.sync(); if (item.isNullObject) throw new Error(`There is no chart named ${a.chart} on this sheet.`); }
    if (a.range) { item = range(ctx, a); item.load('cellCount'); await ctx.sync(); if (item.cellCount > SLIDE_CELLS) throw new Error(`${a.range} has ${n(item.cellCount, 'cell')}. Nobody can read that on a slide: choose the lines that matter.`); }
    const add = wb.addSlide({ title: a.title || null, text: a.text || [], as: a.as || null, file: a.file || null, fresh: !!a.new_presentation, slide: a.slide || null }, item); await ctx.sync();
    const { file, slide, id, shapes, as, too_high } = add.value;
    const mine = slidesMade.get(id); if (!mine) slidesMade.set(id, { file, slide, shapes });  // more on a slide that Claude made: the whole slide stays its own
    UI.changed({ text: a.slide ? `Put ${a.chart ? `chart “${a.chart}”` : a.range || 'text'} on slide ${slide} of “${file}”` : `Added slide ${slide} “${a.title}” to “${file}”`,
      undo: () => run(async c => { c.workbook.removeSlide(file, id, shapes); await c.sync(); if (!mine) slidesMade.delete(id); }) });
    const png = wb.getSlideImage(file, slide), notes = [];
    if (as === 'chart') notes.push('The chart is linked to this workbook: Edit Data in PowerPoint opens it, and it can be updated there.');
    if (a.chart && as === 'picture' && a.as !== 'picture') notes.push('PowerPoint could not link this chart, so it is a picture. It does not change with the workbook.');
    if (too_high) notes.push('The table is higher than the slide. Use as: picture, or fewer rows.');
    await ctx.sync().catch(() => { notes.push('No picture of the slide this time.'); });
    return { done: true, file, slide, id, as, notes: [...notes, 'Nothing is saved: the user does that.'].join(' '), png: png.value };
  });

  Object.assign(XL.kit, { target, place, n });  // for check.js
})();
