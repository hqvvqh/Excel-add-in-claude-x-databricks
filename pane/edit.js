/* What Claude can change besides cells, charts and auto tables: sheets, rows and columns, sorting and filters, rules, notes, pivot tables, shapes and printing.
   Adds to XL.run. As in excel.js: ask before something with content goes, and offer Undo wherever Excel can go back. */
(() => {
  const { ops, run, quiet, split, quote, bare, colName, sheet, range, snapshot, putBack, restore, dropSheet, sheetOrNew, refOf, asText, plain, isBlank, hex, UNDO_MAX } = XL.kit;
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
  const PLACES = ['filters', 'columns', 'rows', 'values'], fields = l => l.map(f => typeof f === 'string' ? { field: f } : f), PIVOT = 'name,cells,source,fields,rows,columns,filters,values';
  const seen = p => ({ name: p.name, cells: refOf(p.cells), source: p.source, all_fields: p.fields, rows: p.rows, columns: p.columns, filters: p.filters, values: p.values });
  ops.pivot = a => run(async ctx => {
    one(a, ['read', 'create', 'change', 'refresh', 'delete']);
    const set = o => Object.fromEntries(Object.entries({ layout: o.layout, style: o.style, grandRows: o.total_row, grandColumns: o.total_column, subtotals: o.subtotals, repeatLabels: o.repeat_labels }).filter(([, v]) => v != null));
    const from = async o => { const [s, r] = split(o.source), t = ctx.workbook.tables.getItemOrNullObject(o.source); t.load('name'); await ctx.sync(); return t.isNullObject ? sheet(ctx, s || o.source_sheet || o.sheet).getRange(r) : t.name; };
    const lay = async p => { for (const k of PLACES) if (a[k]) { p.setFields(k, fields(a[k])); await ctx.sync(); } p.set(set(a)); await ctx.sync(); };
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
    const before = seen(p);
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
    UI.changed({ text: `Changed pivot table ${a.name}`, ref: out.cells, undo: a.source ? null : () => run(async c => { const x = c.workbook.pivotTables.getItem(a.name); for (const k of PLACES) if (a[k]) { x.setFields(k, fields(before[k])); await c.sync(); } }) });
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
})();
