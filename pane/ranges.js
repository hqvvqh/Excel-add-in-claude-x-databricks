/* Auto ranges: cells in the user's own layout that a query fills, without an Excel table. Adds to XL.run, like edit.js.
   months: a column for each month and a name on each row. list: rows below a heading, filled by fillTable in excel.js.
   Everything gets its place before anything is written: one month, name or heading that has none stops the whole range. */
(() => {
  const { ops, run, quiet, split, quote, colName, snapshot, putBack, refOf, asText, plain, wantsNumbers, isBlank, isF, keep, cmp, rowKey, PERIOD, store, readSetup, saveJob, forget, setupOf, runOf, fillTable, withMerged, autoMap, newKey, inTurn, queue, loads, show, saveParam } = XL.kit;
  const LOOKS = ['numberFormat', 'bold', 'italic', 'underline', 'strike', 'color', 'name', 'size', 'fill', 'align', 'valign', 'indent', 'wrap', 'borders'], SEP = '\u0001';
  const n = (x, one, many = one + 's') => `${x.toLocaleString('en-GB')} ${x === 1 ? one : many}`, say = v => typeof v === 'number' ? v.toLocaleString('en-GB', { maximumFractionDigits: 2 }) : String(v);
  const colNo = t => [...t.toUpperCase()].reduce((a, ch) => a * 26 + ch.charCodeAt(0) - 64, 0) - 1, some = (list, most = 5) => list.slice(0, most).join(', ') + (list.length > most ? ` and ${list.length - most} more` : '');
  /* Why nothing was written: a title, what it means, and what the user can do about it (fix: read by auto.js) */
  const stop = (title, text, fix) => Object.assign(new Error(`${title}. ${text}`), { stop: { title, text, fix } });

  /* ---------- months ---------- */
  const MONTHS = ['january', 'february', 'march', 'april', 'may', 'june', 'july', 'august', 'september', 'october', 'november', 'december'], WORD = '(?<w>jan(?:uary)?|feb(?:ruary)?|mar(?:ch)?|apr(?:il)?|may|june?|july?|aug(?:ust)?|sept?(?:ember)?|oct(?:ober)?|nov(?:ember)?|dec(?:ember)?)';
  const WAYS = [/^(?<y>\d{4})-(?<m>\d\d)-(?<d>\d\d)$/, /^(?<y>\d{4})(?<m>\d\d)$/, /^(?<y>\d{4})[-/. ](?<m>\d{1,2})$/, /^(?<m>\d{1,2})[-/. ](?<y>\d{4})$/, /^(?<t>t|th|tháng|month|m)[ .]*(?<m>\d{1,2})(?:[-/. ']+(?<y>\d{4}|\d\d))?$/, new RegExp(`^${WORD}\\.?(?:[-/. ']*(?<y>\\d{4}|\\d\\d))?$`), new RegExp(`^(?<y>\\d{4})[-/. ]+${WORD}$`)].map(r => new RegExp(r.source, 'id'));
  const two = x => String(x).padStart(2, '0'), day = (y, m, d) => { const end = new Date(Date.UTC(y, m, 0)).getUTCDate(); return d === 1 ? 1 : d === 'last' ? end : Math.min(d, end); }, ymd = serial => { const t = new Date(Math.round((serial - 25569) * 864e5)), y = t.getUTCFullYear(), m = t.getUTCMonth() + 1, d = t.getUTCDate(); return [y, m, d === day(y, m, 'last') ? 'last' : d]; };
  const isDate = format => /[ymd]/i.test(String(format).replace(/\[[^\]]*\]|"[^"]*"|\\./g, ''));
  /* A month as people write it: 2026-11, 11/2026, 202611, Nov-26, November 2026, T11/2026, Tháng 11, or a date. Gives the month, and write() for another month in the same way.
     year: for headings without one. Without it they are not months, because November of which year? */
  function month(v, format, year) {
    if (typeof v === 'number' && isDate(format) && v > 20000 && v < 80000) {
      const [y, m, d] = ymd(v);
      return { ym: `${y}-${two(m)}`, write: ym => { const [a, b] = ym.split('-').map(Number); return Date.UTC(a, b - 1, day(a, b, d)) / 864e5 + 25569; } };
    }
    if (typeof v === 'number' && !/^\d{6}$/.test(v)) return null;
    const text = String(v ?? '').normalize('NFC').trim(), hit = text && WAYS.map(w => w.exec(text)).find(Boolean); if (!hit) return null;
    const g = hit.groups, m = g.w ? MONTHS.findIndex(x => x.startsWith(g.w.slice(0, 3).toLowerCase())) + 1 : +g.m, y = g.y ? +g.y + (g.y.length === 2 ? 2000 : 0) : year;
    if (!y || m < 1 || m > 12 || y < 1990 || y > 2100) return null;
    return {
      ym: `${y}-${two(m)}`, write: ym => {
        const [a, b] = ym.split('-').map(Number); if (!g.y && a !== y) return null;
        const word = g.w && (w => g.w === g.w.toUpperCase() ? w.toUpperCase() : g.w[0] === g.w[0].toUpperCase() ? w[0].toUpperCase() + w.slice(1) : w)(g.w.length > 4 || g.w.length === 4 && /^ju/i.test(g.w) ? MONTHS[b - 1] : MONTHS[b - 1].slice(0, 3));
        const put = { y: g.y && String(a).slice(-g.y.length), m: g.m && (g.m[0] === '0' || g.m.length === 2 && !g.t ? two(b) : String(b)), w: word, d: g.d && two(day(a, b, +g.d === day(y, m, 'last') ? 'last' : +g.d)) };
        let out = text; for (const [k, [from, to]] of Object.entries(hit.indices.groups).filter(([k, at]) => at && put[k]).sort((p, q) => q[1][0] - p[1][0])) out = out.slice(0, from) + put[k] + out.slice(to);
        return typeof v === 'number' ? Number(out) : out;
      },
    };
  }

  /* ---------- names on the rows ---------- */
  const flat = v => String(v ?? '').normalize('NFC').replace(/\s+/g, ' ').trim().replace(/^[-–—•*+] /, '').toLowerCase(), pathKey = path => path.map(flat).join(SEP), sayPath = path => `“${path.filter(x => !isBlank(x)).join(', ') || '(empty)'}”`;
  /* The rows of each name, by group and name. labels: per row the cells with names.
     A group in a column of its own counts until the next one. In the same column as the names, it is the last group above them. There, a text that is neither a known name nor a known group can be a group
     without data. Then the names below it are not found, instead of written in the wrong place. learn (when the range is set up): such texts become known */
  function findRows(labels, paths, seen = {}, learn) {
    const L = labels.map(r => r.map(flat)), at = new Map(), add = (key, i) => at.has(key) ? at.get(key).push(i) : at.set(key, [i]), deep = paths[0]?.length ?? (seen.keys?.[0] ?? '').split(SEP).length;
    if (deep === 1 || L[0].length > 1) {
      let g = ''; L.forEach((r, i) => { if (!i) return; const name = r.at(-1); if (r.length > 1 && r[0]) g = r[0]; if (name) add(deep > 1 ? g + SEP + name : name, i); });
      return { at, groups: [], other: [], strange: null };
    }
    const keys = [...paths.map(pathKey), ...(seen.keys || [])].map(k => k.split(SEP)), names = new Set(keys.map(k => k[1]).filter(Boolean)), known = new Set([...keys.map(k => k[0]), ...(seen.groups || [])]), more = [], L1 = L.map(r => r[0]);
    const other = new Set(learn ? L1.slice(1).filter(x => x && !names.has(x) && !known.has(x)) : seen.other || []);
    const walk = () => {
      let g = null; at.clear();
      L1.forEach((x, i) => { if (!i || !x) return; if (g !== null && names.has(x)) add(g + SEP + x, i); if (known.has(x)) { g = x; add(g + SEP, i); } else if (!names.has(x) && !other.has(x)) g = null; });
    };
    walk();
    const wanted = new Set(paths.map(pathKey));
    for (let twice; learn && (twice = [...at].find(([k, r]) => wanted.has(k) && r.length > 1));) {  // Stores twice below Furniture, with the text Textile in between: then Textile is a group too
      const u = L1.slice(twice[1][0] + 1, twice[1][1]).findLast(x => other.has(x)); if (!u) break;
      other.delete(u); known.add(u); more.push(u); walk();
    }
    const strange = learn ? null : L1.findIndex((x, i) => i && x && !names.has(x) && !known.has(x) && !other.has(x));
    return { at: new Map(at), groups: [...new Set([...(seen.groups || []), ...more])], other: [...other], strange: strange > 0 ? strange : null };
  }

  /* ---------- formulas ---------- */
  /* Changes the cells that a formula points at. edit gets {sheet, a, b} with a and b as {c, r, lockC, lockR}; b only for A1:B9, r is null for whole columns */
  const REF = /("(?:[^"]|"")*")|(?<![\w.$['\]!])((?:'(?:[^']|'')+'|[\p{L}_][\p{L}\p{N}_.]*)!)?(\$?)([A-Z]{1,3})(?:(\$?)(\d{1,7})(?::(\$?)([A-Z]{1,3})(\$?)(\d{1,7}))?|:(\$?)([A-Z]{1,3}))(?![\p{L}\p{N}_(.!])/gu;
  const mapRefs = (f, edit) => !isF(f) ? f : f.replace(REF, (all, text, sheet = '', l1, c1, m1, r1, l2, c2, m2, r2, l3, c3) => {
    if (text) return all;
    const a = { c: colNo(c1), r: r1 ? r1 - 1 : null, lockC: !!l1, lockR: !!m1 }, b = c2 ? { c: colNo(c2), r: r2 - 1, lockC: !!l2, lockR: !!m2 } : c3 ? { c: colNo(c3), r: null, lockC: !!l3 } : null;
    const x = edit({ sheet: sheet ? split(sheet + 'A1')[0] : null, a, b }) || { a, b }, put = p => (p.lockC ? '$' : '') + colName(p.c) + (p.r == null ? '' : (p.lockR ? '$' : '') + (p.r + 1));
    return sheet + put(x.a) + (x.b ? ':' + put(x.b) : '');
  });
  const refs = f => { const out = []; mapRefs(f, x => { out.push(x); }); return out; }, frame = f => String(f).replace(REF, (all, text) => text ? all : '?');
  /* The formula for a new month, so many columns further. earlier: the same row one month before, which shows what moves along with the months and what stays (such as a share of the total) */
  function forNext(f, earlier, by) {
    const E = isF(earlier) && frame(earlier) === frame(f) ? refs(earlier) : null; let i = -1;
    return mapRefs(f, ({ a, b }) => { const e = E?.[++i], go = (p, q) => p.lockC || q && q.c === p.c ? p : { ...p, c: p.c + by }; return { a: go(a, e?.a), b: b && go(b, e?.b) }; });
  }

  /* ---------- where a range is: a defined name keeps up with rows and columns that people insert, and with a new name of the sheet ---------- */
  const nameOf = job => 'AutoRange_' + job.key, absolute = (sheet, r, c, rows, cols) => `=${quote(sheet)}!$${colName(c)}$${r + 1}:$${colName(c + cols - 1)}$${r + rows}`;
  const loadNames = async ctx => { const l = ctx.workbook.names; l.load('items/name,items/formula'); await ctx.sync(); return l.items; };
  const refFrom = (names, job) => { const x = names.find(x => x.name.toLowerCase() === nameOf(job).toLowerCase()); return x ? x.formula.slice(1).replace(/\$/g, '') : job.ref; };
  async function place(ctx, job, names) {
    const ref = refFrom(names || await loadNames(ctx), job), [name, addr] = split(ref);
    if (/#REF!/.test(ref)) throw stop('The cells of this range are gone', 'They were deleted. Press Edit to choose the cells again.');
    const ws = ctx.workbook.worksheets.getItemOrNullObject(name); ws.load('name,protected,isFiltered'); await ctx.sync();
    if (ws.isNullObject) throw stop(`The sheet “${name}” is gone`, 'Press Edit to choose the cells again.');
    const r = ws.getRange(addr); r.load('rowIndex,columnIndex,rowCount,columnCount'); await ctx.sync();
    return { ws, sheet: ws.name, top: r.rowIndex, left: r.columnIndex, rows: r.rowCount, cols: r.columnCount };
  }
  const refAt = (at, r = 0, c = 0, rows = at.rows, cols = at.cols) => `${quote(at.sheet)}!${colName(at.left + c)}${at.top + r + 1}` + (rows * cols > 1 ? `:${colName(at.left + c + cols - 1)}${at.top + r + rows}` : ''), cellAt = (at, r, c) => colName(at.left + c) + (at.top + r + 1);
  const pin = (ctx, job, at) => ctx.workbook.setName(nameOf(job), absolute(at.sheet, at.top, at.left, at.rows, at.cols));
  /* The address of each auto range now, for the list. null: its cells are gone */
  const places = async jobs => jobs.length ? run(async ctx => { const names = await loadNames(ctx); return Object.fromEntries(jobs.map(j => { const ref = refFrom(names, j); return [j.key, /#REF!/.test(ref) ? null : ref]; })); }) : {};

  /* ---------- a month table ---------- */
  /* What stands in a month table: its months, names and formulas. A month that someone added right beside it belongs to it too */
  async function readTable(ctx, job, at) {
    const { ws, top, left, rows } = at, width = Math.min(at.cols + 24, 16384 - left), r = ws.getRangeByIndexes(top, left, rows, width), head = r.getRow(0);
    r.load('values,formulas'); head.load('numberFormat'); const hidden = head.getLooks(['columnHidden']); await ctx.sync();
    const all = r.values[0].map((v, c) => { const m = c >= job.labels.length && month(v, head.numberFormat[0][c], job.year); return m ? { ...m, c } : null; }); let cols = at.cols; while (all[cols]) cols++;
    const months = all.slice(0, cols).filter(Boolean), twice = months.find((m, i) => months.findIndex(x => x.ym === m.ym) !== i), hide = new Set(hidden.value.columnHidden.flatMap(([, j, , many, v]) => v ? Array.from({ length: many }, (_, k) => j + k) : []));
    if (twice) throw stop(`${twice.ym} comes twice`, `It is above ${months.filter(m => m.ym === twice.ym).map(m => cellAt(at, 0, m.c)).join(' and ')}, so it is not clear which column to fill. Nothing was written.`);
    return { ...at, cols, months, values: r.values, formulas: r.formulas, labels: r.values.map(x => job.labels.map(j => x[j])), hidden: hide };
  }
  /* The rows of the query by month and name */
  function readData(l, job) {
    const { cols } = job, I = {}; for (const k of ['month', 'group', 'name', 'value']) if (cols[k]) { I[k] = l.columns.indexOf(cols[k]); if (I[k] < 0) throw stop(`The query no longer returns “${cols[k]}”`, 'Nothing was written. Press Edit to choose the columns again.'); }
    const months = new Map(), paths = new Map();
    for (const r of l.data) {
      const m = month(r[I.month], l.kinds[I.month].startsWith('date') ? 'yyyy' : '', null); if (!m) throw stop(`“${say(r[I.month])}” is not a month`, `The query column “${cols.month}” must hold months, such as 2026-11 or the first day of the month. Nothing was written.`);
      const path = [I.group, I.name].filter(i => i != null).map(i => r[i]), key = pathKey(path), of = months.get(m.ym) || new Map(); months.set(m.ym, of); paths.set(key, path);
      if (of.has(key)) throw stop(`The query returns ${sayPath(path)} twice for ${m.ym}`, `Each name needs one row for each month${cols.group ? '' : ', or a group that tells them apart'}. Nothing was written.`);
      of.set(key, r[I.value]);
    }
    return { months: new Map([...months].sort(([a], [b]) => a < b ? -1 : 1)), paths };
  }
  const isCalc = f => isF(f) && /[A-Za-z]/.test(f.replace(/"[^"]*"/g, ''));  // =1200+30 is typed, not calculated

  /* Which cell gets which number. Stops when something has no place */
  function match(job, t, data, used, learn) {
    const paths = [...data.paths.values()], found = findRows(t.labels, paths, learn ? undefined : job.seen, learn), rowOf = new Map(), period = used.length ? Object.keys(PERIOD).map(k => used.find(p => p.name === k)?.value.slice(0, 7)) : [];
    if (!t.months.length) throw stop('There are no months in the headings', `Row ${t.top + 1} of ${t.sheet} must hold months, such as 2026-11 or Nov-26. Nothing was written.`);
    let months = t.months, wanted = [...data.months.keys()], add = [], skipped = [], heads = null;
    if (job.roll) {  // the last 12 months, for example: the headings move on, and every month is filled again
      if (wanted.length > months.length) throw stop(`The query returns ${wanted.length} months, and there are ${n(months.length, 'column')}`, 'Nothing was written. Let the query return as many months as there are columns.');
      const [y, m] = wanted.at(-1).split('-').map(Number), last = months.map((_, i) => { const d = new Date(Date.UTC(y, m - 1 - i, 1)); return `${d.getUTCFullYear()}-${two(d.getUTCMonth() + 1)}`; }).reverse(), lost = wanted.find(x => !last.includes(x));
      if (lost) throw stop(`${lost} is more than ${n(months.length, 'month')} before ${wanted.at(-1)}`, 'So it has no column. Nothing was written.');
      if (months.length > 1 && months[0].ym > months[1].ym) last.reverse();
      heads = months.map((x, i) => ({ c: x.c, ym: last[i], v: x.write(last[i]) })).filter((h, i) => h.ym !== months[i].ym);
      const fixed = heads.find(h => isF(t.formulas[0][h.c]) || h.v === null);
      if (fixed) throw stop(`${cellAt(t, 0, fixed.c)} says ${months.find(x => x.c === fixed.c).ym}, and it must be ${fixed.ym}`, isF(t.formulas[0][fixed.c]) ? 'That heading is a formula, so change what it points at first. Nothing was written.' : 'The headings have no year, so write the new year in the sheet first. Nothing was written.');
      months = months.map((x, i) => ({ ...x, ym: last[i] })); wanted = last;
    } else {
      const lost = wanted.filter(x => !months.some(m => m.ym === x)), first = months.map(m => m.ym).sort()[0];
      add = lost.filter(x => x > first && (!period[0] || x >= period[0]) && (!period[1] || x <= period[1])); skipped = lost.filter(x => !add.includes(x)); wanted = wanted.filter(x => !lost.includes(x));
      if (!learn && !add.length && !wanted.length) throw stop(`${some(skipped)} has no column`, `The months in ${refAt(t)} start at ${first}. Nothing was written. Add the column yourself, or choose another period.`);
    }
    const fill = [...wanted, ...add], has = k => fill.some(ym => { const v = data.months.get(ym)?.get(k); return !isBlank(v) && v !== 0; });
    const lost = [], twice = [];
    for (const [k, path] of data.paths) { const r = found.at.get(k); if (r?.length === 1) rowOf.set(k, r[0]); else if (r) twice.push([k, path, r]); else if (has(k)) lost.push([k, path]); }
    if (twice.length) { const [, path, r] = twice[0]; throw stop(`${sayPath(path)} has ${r.length} rows`, `${r.map(i => cellAt(t, i, t.labels[0].length - 1)).join(' and ')} have the same name, so the number could go into the wrong one. Nothing was written.${job.cols.group ? '' : ' Let the query return the group above them too.'}`, { twice: true }); }
    if (lost.length) {
      const ym = k => [...fill].reverse().find(m => !isBlank(data.months.get(m)?.get(k))), one = ([k, path]) => `${sayPath(path)}: ${say(data.months.get(ym(k)).get(k))} in ${ym(k)}`, loose = !learn && found.strange && findRows(t.labels, paths, undefined, true).at;
      if (loose && lost.every(([k]) => loose.get(k)?.length === 1)) { const c = cellAt(t, found.strange, 0); throw stop(`“${t.labels[found.strange][0]}” in ${c} is new`, 'It can be a group or a name, so it is not certain to which group the rows below it belong. Nothing was written.', { row: c }); }
      throw stop(lost.length > 1 ? `${lost.length} names have no row` : `${sayPath(lost[0][1])} has no row`, (lost.length > 1 ? `Databricks has ${some(lost.map(one))}.` : `Databricks has ${say(data.months.get(ym(lost[0][0])).get(lost[0][0]))} for it in ${ym(lost[0][0])}.`) + ' Without a row the total would be too low, so nothing was written.', { add: lost.map(x => sayPath(x[1])) });
    }
    const stale = new Map(); for (const k of job.seen?.keys || []) { const r = found.at.get(k); if (!data.paths.has(k) && r?.length === 1) stale.set(k, r[0]); }  // filled by an earlier run, and without data now
    const write = wanted.map(ym => {
      const { c } = months.find(m => m.ym === ym), cells = [...rowOf].map(([k, i]) => [i, data.months.get(ym)?.get(k) ?? '']).concat([...stale.values()].map(i => [i, '']));
      const calc = cells.find(([i, v]) => isF(t.formulas[i][c]) && !isBlank(v)); if (calc) throw stop(`${cellAt(t, calc[0], c)} holds a formula`, `It is ${t.formulas[calc[0]][c]}, and the query has a number for this cell. Nothing was written. Clear the cell if the number may replace it.`);
      return { ym, c, cells: cells.filter(([i]) => !isF(t.formulas[i][c])) };
    });
    return { add, skipped, heads, write, rowOf, stale, found };
  }

  const spread = blocks => { const out = []; for (const [, j, , many, v] of blocks) out.fill(v, out.length = Math.max(out.length, j + many) && j, j + many); return out; };
  /* Where new columns go, and what changes with them. Everything is known before the user is asked */
  async function planColumns(ctx, t, add, rows) {
    const { ws } = t, back = t.months.length > 1 && t.months[0].ym > t.months[1].ym, older = t.months.filter(m => m.ym < add[0]).sort((a, b) => a.ym < b.ym ? 1 : -1), src = older[0], prev = older[1], many = add.length, no = 'Nothing was written. Ask Claude to add it, or add it yourself.';
    if (t.months.some(m => m.ym > add[0] && m.ym < add.at(-1))) throw stop(`${some(add)} have no column`, 'There are months between them that do have one. Nothing was written. Run one month at a time.');
    if (t.months.length > 1 && !t.months.some((m, i) => i && m.c - t.months[i - 1].c === 1)) throw stop(`${add[0]} has no column`, `There are other columns between the months, so one new column is not enough. ${no}`, { column: add[0] });
    const c = back ? src.c : src.c + 1, C = t.left + c, used = ws.getUsedRange(), wide = ws.getRange(`${t.top + 1}:${t.top + t.rows}`), side = wide.getUsedRangeOrNullObject(true), areas = wide.getMergedAreasOrNullObject();
    used.load('rowIndex,rowCount'); side.load('columnIndex,columnCount'); ws.tables.load('items/name'); ws.pivotTables.load('items/name,items/cells'); await ctx.sync();
    const edge = Math.max(t.left + t.cols, side.columnIndex + side.columnCount), all = ws.getRangeByIndexes(t.top, 0, t.rows, edge), line = ws.getRangeByIndexes(0, C - 1, used.rowIndex + used.rowCount, 2), T = ws.tables.items.map(x => { const r = x.getRange(); r.load('rowIndex,rowCount,columnIndex,columnCount'); return r; });
    const P = ws.pivotTables.items.map(p => { const r = ws.getRange(split(p.cells)[1]); r.load('rowIndex,rowCount,columnIndex,columnCount'); return r; }), size = ws.getRangeByIndexes(0, 0, 1, edge + many).getLooks(['columnWidth']);
    all.load('formulas'); line.load('values'); await ctx.sync();
    const F = all.formulas, own = (r, i = 0) => r >= t.top + i && r < t.top + t.rows, blankAt = x => F.every(r => isBlank(r[x] ?? '')), crosses = r => r.columnIndex < C && r.columnIndex + r.columnCount > C;
    const free = !back && Array.from({ length: many }, (_, i) => blankAt(C + i)).every(Boolean) && (c + many <= t.cols || F.every(r => r.slice(C + many).every(isBlank)));
    /* People insert a whole column. But that would leave a gap in what stands above or below this table: then only the cells of this table move */
    const how = free ? 'free' : [...T, ...P].some(crosses) || line.values.some((r, i) => !own(i) && !isBlank(r[0]) && !isBlank(r[1])) ? 'cells' : 'column';
    const room = r => !(r.rowIndex + r.rowCount <= t.top || r.rowIndex >= t.top + t.rows) && r.columnIndex + r.columnCount > C && (r.rowIndex < t.top || r.rowIndex + r.rowCount > t.top + t.rows || crosses(r));
    if (how === 'cells' && [...T, ...P, ...(areas.isNullObject ? [] : areas.items)].some(room)) throw stop(`There is no room for ${add[0]}`, `A table or merged cells beside ${refAt(t)} are in the way. Nothing was written. Move them, or insert the column yourself, then run again.`, { column: add[0] });

    // formulas as they are after the insert, then as they have to be. This is for the card: what is written starts from the formulas that Excel has then
    const isOwn = x => !x.sheet || x.sheet.toLowerCase() === t.sheet.toLowerCase();
    const push = f => how === 'free' ? f : mapRefs(f, x => { const { a, b } = x, go = p => p.c >= C ? { ...p, c: p.c + many } : p; return !isOwn(x) || how === 'cells' && !(own(a.r ?? -1) && (!b || own(b.r ?? -1))) ? null : { a: go(a), b: b && go(b) }; });
    const move = how === 'free' ? 0 : many, S = t.left + src.c + (back ? move : 0), E = prev && t.left + prev.c + (back ? move : 0), spots = add.map((ym, i) => ({ ym, col: back ? C + many - 1 - i : C + i })), monthCols = new Set(t.months.map(m => t.left + m.c + (t.left + m.c >= C ? move : 0)));
    const copied = [], typed = []; F.forEach((r, i) => { const f = r[t.left + src.c]; if (!isF(f)) return; if (i && rows.has(i) && isCalc(f)) typed.push(i); else if (i && isCalc(f)) copied.push([i, push(f), prev && push(r[t.left + prev.c])]); });
    if (typed.length) throw stop(`${colName(t.left + src.c)}${t.top + typed[0] + 1} holds a formula`, `It is ${F[typed[0]][t.left + src.c]}, and the query fills this row. So it is not clear what the new month must have. ${no}`, { column: add[0] });
    const totals = [], left = [], mine = p => own(p.r ?? -1) && monthCols.has(p.c), last = spots.at(-1).col;
    /* A formula that adds up the months until the last one now takes the new ones too: =SUM(B5:D5), or =B5+C5+D5 */
    const widen = g => {
      const R = refs(g), h = mapRefs(g, ref => { const { a, b } = ref; if (!isOwn(ref) || !b || !own(a.r ?? -1) || !own(b.r ?? -1) || a.c === b.c) return null; return back ? a.c === S ? { a: { ...a, c: last }, b } : null : b.c === S ? { a, b: { ...b, c: last } } : null; });
      return h === g && R.length > 1 && /^=\+?[$A-Z\d+]+$/.test(g) && R.every(x => !x.b && mine(x.a) && x.a.r === R[0].a.r) && R.some(x => x.a.c === S) ? g + spots.map(s => '+' + mapRefs('=A1', () => ({ a: { ...R[0].a, c: s.col } })).slice(1)).join('') : h;
    };
    F.forEach((r, i) => r.forEach((f, x) => {
      const now = x + (x >= C ? move : 0); if (!i || !isF(f) || monthCols.has(now)) return;
      const g = push(f), h = widen(g);
      if (h !== g) totals.push({ i, x: now, f, h, was: colName(x) + (t.top + i + 1), cell: colName(now) + (t.top + i + 1) });
      else if (refs(g).some(x => isOwn(x) && !x.b && mine(x.a) && x.a.c === S)) left.push(colName(now) + (t.top + i + 1));
    }));
    const head = F[0][t.left + src.c], columns = spots.map((s, k) => {
      const by = s.col - S, title = isF(head) ? forNext(push(head), prev && push(F[0][t.left + prev.c]), by) : src.write(s.ym); if (title === null) throw stop(`${s.ym} is in another year`, `The headings of ${refAt(t)} have no year, so they stand for ${src.ym.slice(0, 4)}. ${no}`, { column: s.ym });
      return { ...s, title, value: src.write(s.ym), formulas: copied.map(([i, f, e]) => ({ i, f: forNext(f, e, by), cell: colName(s.col) + (t.top + i + 1), before: F[i][t.left + src.c] })) };
    });
    const ref = `${quote(t.sheet)}!${colName(C)}${t.top + 1}:${colName(C + many - 1)}${t.top + t.rows}`;
    return { how, C, many, S, E, src, widen, copied: copied.map(x => x[0]), columns, totals, left, ref, edge, widths: spread(size.value.columnWidth), cols: how === 'free' ? Math.max(t.cols, c + many) : t.cols + many };
  }
  const WAITS = 'Waiting for your answer above';
  const askColumns = async (t, p, job) => {
    const names = p.columns.map(c => c.ym), one = p.columns[0], first = (list, row) => ({ rows: list.slice(0, 3).map(row), more: Math.max(0, list.length - 3) });
    Auto.writing(job.key, WAITS);
    const yes = await UI.approve({
      title: names.length > 1 ? `Add ${names.length} columns: ${names.join(', ')}?` : `Add a column for ${names[0]}?`, yes: 'Add and fill',
      say: [names.length > 1 ? 'They go' : 'It goes', ` after ${p.src.ym}, at `, { ref: p.ref }, `, with the same look.${p.how === 'cells' ? ' Only the cells of this table move to the right.' : ''}`],
      warn: names.some(x => x.slice(0, 4) !== p.src.ym.slice(0, 4)) ? 'This is a new year. Check that the totals below may include it.' : undefined,
      tables: [one.formulas.length && { title: `Formulas copied from ${p.src.ym}`, head: ['Cell', p.src.ym, one.ym], ...first(one.formulas, f => [f.cell, f.before, f.f]) }, p.totals.length && { title: `Totals that will include ${names.join(' and ')}`, head: ['Cell', 'Now', 'Will be'], ...first(p.totals, x => [x.cell, x.f, x.h]) }].filter(Boolean),
    });
    if (yes) Auto.writing(job.key); return yes;
  };
  /* Formulas elsewhere that add up the months and still end at the old one, and the charts beside the table. The add-in cannot see where a chart ends */
  async function stillOld(ctx, t, p) {
    const L = ctx.workbook.worksheets; L.load('items/name,items/visibility'); t.ws.charts.load('items/name'); await ctx.sync();
    const letter = colName(p.S), finds = L.items.filter(s => s.visibility === 'Visible').flatMap(s => (s.name === t.sheet ? [`:${letter}`, `:$${letter}`] : [quote(t.sheet) + '!']).map(x => [s, s.findAllOrNullObject(x)])); await ctx.sync();
    const parts = finds.filter(([, f]) => !f.isNullObject).flatMap(([s, f]) => f.items.map(a => { const r = s.getRangeByIndexes(a.rowIndex, a.columnIndex, a.rowCount, a.columnCount); r.load('formulas,rowIndex,columnIndex'); return [s, r]; })); await ctx.sync();
    const own = r => r != null && r >= t.top && r < t.top + t.rows, months = new Set(t.months.map(m => t.left + m.c + (p.how !== 'free' && t.left + m.c >= p.C ? p.many : 0))), hits = new Set(p.left.map(c => `${quote(t.sheet)}!${c}`));
    for (const [s, r] of parts) r.formulas.forEach((row, i) => row.forEach((f, j) => {
      if (s.name === t.sheet && own(r.rowIndex + i) || !isF(f)) return;
      if (refs(f).some(x => (x.sheet || s.name).toLowerCase() === t.sheet.toLowerCase() && x.b && own(x.a.r) && months.has(x.a.c) && months.has(x.b.c) && x.a.c !== x.b.c && (x.a.c === p.S || x.b.c === p.S))) hits.add(`${quote(s.name)}!${colName(r.columnIndex + j)}${r.rowIndex + i + 1}`);
    }));
    return { charts: t.ws.charts.items.map(c => c.name), formulas: [...hits] };
  }

  const fillMonths = (l, job) => run(async ctx => {
    if (!l.data.length) return { rows: 0, written: false, note: 'The query returned no rows, so the cells were left as they were' };
    const at = await place(ctx, job); if (at.ws.protected) throw stop('The sheet is protected', 'Unprotect it and try again. Nothing was written.');
    const t = await readTable(ctx, job, at), data = readData(l, job), M = match(job, t, data, l.used), { ws } = t;
    const p = M.add.length ? await planColumns(ctx, t, M.add, new Set([...M.rowOf.values(), ...M.stale.values()])) : null;
    const plan = p && JSON.stringify([p.ref, p.how, p.columns, p.totals]);
    if (p && l.yes !== plan) return { ask: async () => { const yes = await askColumns(t, p, job); if (yes) l.yes = plan; return yes; }, no: { rows: 0, written: false, note: `You said no, so no column was added for ${M.add.join(', ')}` } };
    const now = p ? { ...t, cols: p.cols } : t, column = (c, rows = t.rows) => ws.getRangeByIndexes(t.top, c, rows, 1), was = c => t.formulas.map((r, i) => keep(t.values[i][c], r[c])), moved = c => t.left + c + (p && p.how !== 'free' && t.left + c >= p.C ? p.many : 0);
    const cells = c => { const col = Array.from({ length: t.rows }, () => [null]); return { put: (i, v) => { col[i][0] = asText(v); }, col, c }; };
    const jobs = M.write.map(w => { const x = cells(moved(w.c)); for (const [i, v] of w.cells) x.put(i, v); return x; }); for (const h of M.heads || []) jobs.find(x => x.c === moved(h.c)).put(0, h.v);
    let count = M.write.reduce((s, w) => s + w.cells.filter(([, v]) => !isBlank(v)).length, 0); const emptied = M.write.reduce((s, w) => s + w.cells.filter(([i, v]) => isBlank(v) && !isBlank(t.values[i][w.c])).length, 0);
    const free = p?.how === 'free' ? await snapshot(ctx, ws.getRangeByIndexes(t.top, p.C, t.rows, p.many), LOOKS) : null, shown = M.write.filter(w => t.hidden.has(w.c)).map(w => moved(w.c)), wider = []; let step = 0;

    /* Back to how it was, also when Excel refuses something halfway */
    const rewind = async (c, name = t.sheet) => {
      const s = c.workbook.worksheets.getItem(name), col = (x, rows = t.rows) => s.getRangeByIndexes(t.top, x, rows, 1);
      if (step > 0 && p) { const r = s.getRangeByIndexes(t.top, p.C, t.rows, p.many); if (free) { r.clear(); putBack(r, free); } else (p.how === 'column' ? r.getEntireColumn() : r).remove(true); }
      if (step > 1) {
        for (const x of p?.totals || []) s.getRange(x.was).formulas = [[x.f]];
        for (const w of M.write) { const old = was(w.c); col(t.left + w.c).formulas = old.map((v, i) => [w.cells.some(([k]) => k === i) || !i && M.heads?.some(h => h.c === w.c) ? v : null]); }
        for (const [x, width] of wider) s.getRangeByIndexes(0, x, 1, 1).look({ columnWidth: width });
        for (const w of M.write) if (t.hidden.has(w.c)) s.getRangeByIndexes(0, t.left + w.c, 1, 1).getEntireColumn().look({ columnHidden: true });
      }
      if (p) pin(c, job, { ...t, sheet: name }); await c.sync();
    };
    let end;
    await quiet(ctx, async () => {
      try {
        if (p) {
          const area = ws.getRangeByIndexes(t.top, p.C, t.rows, p.many);
          if (p.how !== 'free') { if (at.ws.isFiltered) ws.showAll(); (p.how === 'column' ? area.getEntireColumn() : area).insert(true); }
          await ctx.sync(); step = 1;
          for (const s of p.columns) column(p.S).copyTo(column(s.col)); await ctx.sync(); step = 2;
          const now2 = ws.getRangeByIndexes(t.top, 0, t.rows, p.edge + p.many); now2.load('formulas'); await ctx.sync(); const G = now2.formulas, next = (i, s) => forNext(G[i][p.S], p.E != null && G[i][p.E], s.col - p.S);
          for (const s of p.columns) {
            const x = cells(s.col); x.col.forEach(r => { r[0] = ''; }); x.col[0][0] = isF(s.title) ? next(0, s) : asText(s.title); for (const i of p.copied) x.col[i][0] = next(i, s);
            for (const [k, i] of M.rowOf) { const v = data.months.get(s.ym)?.get(k) ?? ''; x.put(i, v); count += !isBlank(v); } jobs.push(x);
          }
          for (const x of p.totals) ws.getRange(x.cell).formulas = [[p.widen(G[x.i][x.x])]];
          const size = ws.getRangeByIndexes(0, 0, 1, p.edge + p.many).getLooks(['columnWidth']); await ctx.sync();
          if (p.how !== 'column') {
            const have = spread(size.value.columnWidth), want = x => p.columns.some(s => s.col === x) ? p.widths[t.left + p.src.c] : p.how === 'cells' && x >= p.C + p.many ? p.widths[x - p.many] : 0;
            have.forEach((w, x) => { if (want(x) > w) { wider.push([x, w]); ws.getRangeByIndexes(0, x, 1, 1).look({ columnWidth: want(x) }); } });
          }
          for (const s of p.columns) if (t.hidden.has(p.src.c)) shown.push(s.col);
          pin(ctx, job, now);
        }
        step = 2;
        for (const c of shown) ws.getRangeByIndexes(0, c, 1, 1).getEntireColumn().look({ columnHidden: false });
        for (const x of jobs) column(x.c).formulas = x.col;
        end = ws.getRangeByIndexes(t.top, t.left, t.rows, now.cols); end.load('formulas'); await ctx.sync();
      } catch (e) {
        await ctx.sync().catch(() => {});
        const back = await rewind(ctx).then(() => 'The cells were put back as they were.', () => 'The cells may be incomplete: close the workbook without saving, or run it again.');
        throw new Error(`${friendly(e)} ${back}`);
      }
    });
    if (p?.columns.some(s => isF(s.title))) {  // a heading such as =EDATE(D4,1): does it say the new month?
      const h = ws.getRangeByIndexes(t.top, 0, 1, p.edge + p.many); h.load('values,numberFormat'); await ctx.sync();
      for (const s of p.columns) if (isF(s.title) && s.value !== null && month(h.values[0][s.col], h.numberFormat[0][s.col], job.year)?.ym !== s.ym) column(s.col, 1).formulas = [[asText(s.value)]];
      end.load('formulas'); await ctx.sync();
    }
    if (!p && now.cols !== at.cols) { pin(ctx, job, now); await ctx.sync(); }
    const after = JSON.stringify(end.formulas), old = p ? await stillOld(ctx, t, p) : null;
    const months = [...M.write.map(w => w.ym), ...M.add].sort(), filled = p ? p.ref : M.write.length === 1 ? refAt(t, 0, M.write[0].c, t.rows, 1) : refAt(now), seen = { keys: [...new Set([...(job.seen?.keys || []), ...data.paths.keys()])], groups: M.found.groups, other: M.found.other };
    await saveJob({ key: job.key, ref: refAt(now), seen, rows: count, at: Date.now(), used: l.used, by: l.by });
    UI.changed({
      text: `${job.name}: ${p ? `added ${M.add.join(', ')} and ` : ''}filled ${n(count, 'cell')}${p ? '' : ` for ${months.length > 3 ? `${months[0]} to ${months.at(-1)}` : months.join(', ')}`}` + (emptied ? `. ${n(emptied, 'cell')} emptied: no data any more` : '') + (M.skipped.length ? `. Not in the sheet: ${some(M.skipped)}` : '')
        + (shown.length ? '. A hidden column is shown again' : '') + (p && p.how !== 'free' && at.ws.isFiltered ? '. All rows are shown again: a filter was on' : ''),
      ref: filled, size: t.rows * (M.write.length + (p?.many || 0)), table: job.key,
      undo: () => run(async c => {
        const x = await place(c, job); if (x.top !== t.top || x.left !== t.left || x.rows !== t.rows) throw new Error('rows or columns were added or deleted beside it since then');
        const r = x.ws.getRangeByIndexes(t.top, t.left, t.rows, now.cols); r.load('formulas'); await c.sync();
        if (JSON.stringify(r.formulas) !== after && !await UI.approve({ title: 'These cells have changed since then. Undo anyway?', ref: refAt({ ...now, sheet: x.sheet }), yes: 'Undo', note: p ? 'The added column goes, with everything in it.' : 'The newer content is replaced by what was there before.' })) return false;
        await quiet(c, () => rewind(c, x.sheet)); await saveJob({ key: job.key, ...runOf(job), ref: refAt({ ...t, sheet: x.sheet }) });
      }),
    });
    if (old && (old.charts.length || old.formulas.length)) UI.stillOld?.({ job, from: p.src.ym, to: M.add.at(-1), ...old });
    return { cells: count, written: true, address: filled, months, added: M.add.length ? M.add : undefined, emptied: emptied || undefined, months_without_a_column: M.skipped.length ? M.skipped : undefined, may_still_end_at_the_old_month: old && (old.charts.length || old.formulas.length) ? old : undefined };
  });

  /* ---------- a list ---------- */
  const LEAST = 2;  // rows. New rows go in between the first and the last one, so that formulas such as SUM(E2:E419) grow along
  /* A list in the shape of an Excel table, for fillTable */
  async function asTable(ctx, job) {
    const at = await place(ctx, job), { ws, top, left, cols } = at; let count = at.rows - 1, name = refAt(at);
    if (!count) throw stop('The list has no rows', 'Press Edit to choose the heading with the rows below it.');
    const head = ws.getRangeByIndexes(top, left, 1, cols); head.load('values'); await ctx.sync();
    const has = head.values[0].map(v => String(v).trim()), gone = Object.values(job.map).find(h => h && !has.includes(h));
    if (gone) {
      const old = job.heads || [], fresh = has.map((h, j) => h && !old.includes(h) ? j : -1).filter(j => j >= 0), was = old.indexOf(gone), i = was >= 0 && (fresh.includes(was) || has[was] === '') ? was : fresh.length === 1 ? fresh[0] : -1;
      throw stop(`The heading “${gone}” is gone`, `${i >= 0 ? `${colName(left + i)}${top + 1} now says “${has[i] || '(empty)'}”. ` : ''}Nothing was written.`, i >= 0 && has[i] ? { heading: gone, now: has[i] } : {});
    }
    const twice = Object.values(job.map).find(h => h && has.indexOf(h) !== has.lastIndexOf(h)); if (twice) throw stop(`Two columns are both named “${twice}”`, 'Nothing was written. Give one of them another name.');
    const rows = (from, many) => ws.getRangeByIndexes(top + 1 + from, left, many, cols);
    return {
      list: true, name, worksheet: ws, criteria: [], isDataFiltered: ws.isFiltered, load() {}, clearFilters: () => ws.showAll(),
      getRange: () => ws.getRangeByIndexes(top, left, count + 1, cols), getHeaderRowRange: () => ws.getRangeByIndexes(top, left, 1, cols), getDataBodyRange: () => rows(0, count),
      async setRows(need) {
        const more = need - count; if (!more) return;
        const used = ws.getUsedRange(); used.load('rowIndex,rowCount'); await ctx.sync();
        const under = Math.max(1, used.rowIndex + used.rowCount - top - 1 - count), below = rows(count, under), filled = below.getUsedRangeOrNullObject(true), merged = below.getMergedAreasOrNullObject(); filled.load('address'); await ctx.sync();
        if (more < 0 && filled.isNullObject && merged.isNullObject) rows(need, -more).clear();  // nothing below: the rows can stay, and so do the formulas that point at them
        else {
          const [from, wide] = await withMerged(ctx, ws, top + 1 + count, left, cols), first = count > 1 ? 1 : count, many = Math.abs(more);
          if (wide > cols) {  // merged cells below that are wider than the list would tear what stands beside it
            const beside = ws.getRangeByIndexes(top, from, count + 1, wide).getUsedRangeOrNullObject(true); beside.load('columnIndex,columnCount'); await ctx.sync();
            if (beside.columnIndex < left || beside.columnIndex + beside.columnCount > left + cols) throw stop('There is no room for this list', 'Merged cells below it are wider than the list, and there is something beside it. Unmerge them, then run again.');
          }
          const r = ws.getRangeByIndexes(top + 1 + first, from, many, wide); more > 0 ? r.insert() : r.remove();
        }
        count = need; name = refAt({ ...at, rows: count + 1 }); pin(ctx, job, { ...at, rows: count + 1 }); await ctx.sync();
      },
      run: () => ({ ref: refAt({ ...at, rows: count + 1 }), heads: has }), least: LEAST,
    };
  }
  /* Other tables go on while a question is open. So the sheet is read again after the answer, and when something has changed there the user is asked again */
  const asking = queue();
  async function fillRange(l, job) {
    if (job.kind === 'list') return inTurn(() => fillTable(l, job, asTable));
    const first = await inTurn(() => fillMonths(l, job)), halts = UI.halts; if (!first.ask) return first;
    Auto.writing(job.key, WAITS);
    return asking(async () => {
      for (;;) {
        const r = await inTurn(() => fillMonths(l, job)); if (!r.ask) return r;
        if (UI.halts !== halts || !await r.ask()) return r.no;  // halts: the user pressed Stop while another question was open
      }
    });
  }

  /* ---------- setting one up ---------- */
  const isSame = (a, b) => { const x = isBlank(a) ? 0 : a, y = isBlank(b) ? 0 : b; return typeof x === 'number' && typeof y === 'number' ? Math.abs(x - y) <= Math.max(1e-6, Math.abs(y) * 1e-9) : cmp(x) === cmp(y); };
  async function area(ctx, ref) {
    const [name, addr] = split(ref); if (!name || !/^\$?[A-Z]{1,3}\$?\d+:\$?[A-Z]{1,3}\$?\d+$/i.test(addr)) throw new Error('Give the cells with the sheet, such as Monthly!A4:F11');
    const ws = ctx.workbook.worksheets.getItemOrNullObject(name); ws.load('name,protected,isFiltered'); await ctx.sync(); if (ws.isNullObject) throw new Error(`There is no sheet named ${name}`);
    const r = ws.getRange(addr), tables = r.getTables(); r.load('rowIndex,columnIndex,rowCount,columnCount'); tables.load('items/name'); await ctx.sync();
    if (tables.items.length) throw new Error(`These cells are in Excel table ${tables.items[0].name}. Use an auto table for it`);
    return { ws, sheet: ws.name, top: r.rowIndex, left: r.columnIndex, rows: r.rowCount, cols: r.columnCount };
  }
  /* Which row holds the months and which column the names, when nobody said so */
  async function lookAt(ctx, d) {
    const at = await area(ctx, d.ref), top = at.ws.getRangeByIndexes(at.top, at.left, Math.min(at.rows, 15), at.cols); top.load('values,numberFormat'); await ctx.sync();
    const rows = top.values.map((r, i) => ({ row: at.top + i + 1, i, months: r.map((v, j) => { const m = month(v, top.numberFormat[i][j], d.year); return m && { ...m, c: j }; }).filter(Boolean), text: r.filter(v => !isBlank(v)).slice(0, 3).map(String).join(', ') }));
    const best = rows.find(r => r.row === d.head) || rows.reduce((a, b) => b.months.length > a.months.length ? b : a), bare = !d.year && !best.months.length && top.values.some((r, i) => r.filter((v, j) => month(v, top.numberFormat[i][j], 2000)).length > 1);
    return { at, rows, best, bare };
  }
  /* A setup as Claude or the Edit screen gives it, on the sheet as it is: where everything goes, or why not */
  async function fit(ctx, d, l) {
    if (d.kind === 'list') {
      const at = await area(ctx, d.ref), r = at.ws.getRangeByIndexes(at.top, at.left, 1, at.cols), body = at.rows > 1 ? at.ws.getRangeByIndexes(at.top + 1, at.left, at.rows - 1, at.cols).getUsedRangeOrNullObject(true) : null; r.load('values'); body?.load('rowIndex,rowCount'); await ctx.sync();
      const heads = r.values[0].map(v => String(v).trim()), map = { ...autoMap(l.columns, heads), ...Object.fromEntries(Object.entries(d.map || {}).filter(([c]) => l.columns.includes(c))) }, wrong = Object.values(map).filter(h => h && !heads.includes(h));
      if (wrong.length) throw new Error(`Not a heading of ${d.ref}: ${wrong.join(', ')}. Headings: ${heads.join(', ')}`); if (!Object.values(map).some(Boolean)) throw new Error(`No query column matches a heading. Headings in row ${at.top + 1}: ${heads.join(', ')}`);
      const twice = Object.values(map).find((h, i, all) => h && (all.indexOf(h) !== i || heads.indexOf(h) !== heads.lastIndexOf(h))); if (twice) throw new Error(`“${twice}” comes twice. Every query column needs its own heading`);
      const lastRow = body && !body.isNullObject && body.rowCount > 1 ? at.ws.getRangeByIndexes(at.top + 1, at.left, body.rowIndex + body.rowCount - at.top - 1, at.cols) : null, ends = lastRow && [lastRow.getRow(0), lastRow.getLastRow()]; ends?.forEach(x => x.load('formulas')); await ctx.sync();
      if (ends && heads.some((h, j) => Object.values(map).includes(h) && isF(ends[1].formulas[0][j]) && !isF(ends[0].formulas[0][j]))) throw new Error(`Row ${body.rowIndex + body.rowCount} holds formulas, such as a total. Give the cells without that row`);
      const filled = body && !body.isNullObject ? body.rowIndex + body.rowCount - at.top - 1 : 0, rows = Math.max(filled, Math.min(at.rows - 1, LEAST));
      if (rows < LEAST) { const next = at.ws.getRangeByIndexes(at.top + 1 + rows, at.left, LEAST - rows, at.cols).getUsedRangeOrNullObject(true); next.load('address'); await ctx.sync(); if (!next.isNullObject) throw new Error(`The list needs ${LEAST} rows below its heading in ${d.ref}. Insert empty rows there first`); }
      return { at: { ...at, rows: Math.max(rows, LEAST) + 1 }, job: { kind: 'list', map, heads }, filled };
    }
    const { at, best, bare } = await lookAt(ctx, d), firstMonth = best.months[0]?.c;
    if (!best.months.length) throw new Error(bare ? `The months in ${d.ref} have no year. Give year` : `No row in ${d.ref} holds months, such as 2026-11 or Nov-26`);
    if (!firstMonth) throw new Error(`There is no column with names before the first month in ${d.ref}`);
    const data = l.data.length ? readData(l, d) : { months: new Map(), paths: new Map() }, side = at.ws.getRangeByIndexes(at.top + best.i, at.left, at.rows - best.i, firstMonth); side.load('values'); await ctx.sync();
    const paths = [...data.paths.values()], given = d.names?.map(x => colNo(x) - at.left), all = Array.from({ length: firstMonth }, (_, i) => i);
    if (given?.some(j => j < 0 || j >= firstMonth)) throw new Error('The names must be in columns before the first month');
    const ways = given ? [given] : [...all.map(j => [j]), ...(d.cols.group ? all.flatMap(i => all.filter(j => j > i).map(j => [i, j])) : [])], score = w => { const { at: f } = findRows(side.values.map(r => w.map(j => r[j])), paths, undefined, true); return paths.filter(x => f.get(pathKey(x))?.length === 1).length; };
    const labels = ways.map(w => [w, score(w)]).reduce((a, b) => b[1] > a[1] ? b : a)[0], from = labels[0], job = { kind: 'months', labels: labels.map(j => j - from), cols: d.cols, ...(d.year ? { year: d.year } : {}), ...(d.roll ? { roll: true } : {}) };
    return { at: { ...at, top: at.top + best.i, left: at.left + from, rows: at.rows - best.i, cols: at.cols - from }, job, data };
  }
  /* What the query returns next to what stands in the sheet. Claude gets the counts and the cells that differ, never the rows */
  async function compare(ctx, f, l) {
    const { at, job } = f, out = { compared: 0, same: 0, different: [], sample: [] }, put = (cell, what, a, b) => { out.compared++; const x = { cell: `${quote(at.sheet)}!${cell}`, what, sheet: a, databricks: b }; if (isSame(a, b)) { out.same++; if (out.sample.length < 4) out.sample.push(x); } else out.different.push(x); };
    if (job.kind === 'months') {
      const t = await readTable(ctx, job, at), M = match(job, t, f.data, l.used, true), known = new Set([...M.rowOf.values()]), months = job.roll ? t.months.filter(m => f.data.months.has(m.ym)) : M.write; out.period = months.map(w => w.ym).join(', '); out.unit = 'cell';
      for (const w of months) for (const [k, i] of M.rowOf) { const v = f.data.months.get(w.ym).get(k) ?? ''; if (!isBlank(t.values[i][w.c])) put(cellAt(t, i, w.c), f.data.paths.get(k).filter(x => !isBlank(x)).join(', '), t.values[i][w.c], v); else out.empty = (out.empty || 0) + !isBlank(v); }
      const rows = t.formulas.map((r, i) => [i, r, t.labels[i].at(-1)]).slice(1).filter(([i, , x]) => !known.has(i) && !isBlank(x)); out.no_column = [...M.add, ...M.skipped];
      out.typed = rows.filter(([, r]) => t.months.some(m => !isBlank(r[m.c]) && !isF(r[m.c]))).map(([, , x]) => String(x)); out.formulas = t.formulas.flatMap((r, i) => r.map((v, c) => isF(v) && i && c >= job.labels.length ? cellAt(t, i, c) : null)).filter(Boolean).length;
      return { ...out, table: t, found: M.found, keys: [...f.data.paths.keys()] };
    }
    const cols = l.columns.map((c, i) => [i, job.heads.indexOf(job.map[c])]).filter(([, j]) => j >= 0), body = at.ws.getRangeByIndexes(at.top + 1, at.left, at.rows - 1, at.cols), first = body.getRow(0); out.unit = 'row'; first.load('formulas'); await ctx.sync();
    out.formulas = job.heads.filter((h, j) => isF(first.formulas[0][j]) && !cols.some(c => c[1] === j)); out.typed = job.heads.filter((h, j) => h && !isF(first.formulas[0][j]) && !cols.some(c => c[1] === j)); out.replaces = job.heads.filter((h, j) => isF(first.formulas[0][j]) && cols.some(c => c[1] === j));
    const sheet = []; for (let i = 0; i < f.filled; i += 2000) { const r = body.getCell(i, 0).getResizedRange(Math.min(2000, f.filled - i) - 1, at.cols - 1); r.load('values'); await ctx.sync(); sheet.push(...r.values); }
    const text = new Set(cols.filter(([i, j]) => l.kinds[i] !== 'number').map(c => c[0])), as = new Set(cols.filter(([i, j]) => text.has(i) && wantsNumbers(sheet.map(r => r[j]))).map(c => c[0])), row = r => r.map((v, i) => as.has(i) && plain(v) ? Number(v) : v);
    const T = cols.filter(([i]) => text.has(i)), N = cols.filter(([i]) => !text.has(i)), key = (r, side, C) => rowKey(r, C.map(c => c[side])), left = new Map(), take = (k, map) => { const x = map.get(k); return x?.length ? x.shift() : undefined; }, add = (map, k, v) => map.has(k) ? map.get(k).push(v) : map.set(k, [v]);
    sheet.forEach((r, i) => add(left, key(r, 1, cols), i)); let rest = l.data.map(row).filter(r => { const i = take(key(r, 0, cols), left); if (i === undefined) return true; out.compared++; out.same++; return false; });
    const near = new Map(); for (const i of [...left.values()].flat()) add(near, key(sheet[i], 1, T), i);
    rest = rest.filter(r => { const i = T.length ? take(key(r, 0, T), near) : undefined; if (i === undefined) return true; const bad = N.filter(([a, b]) => !isSame(sheet[i][b], r[a])); out.compared++; if (!bad.length) { out.same++; return false; } const [a, b] = bad[0]; out.different.push({ cell: `${quote(at.sheet)}!${colName(at.left + b)}${at.top + 2 + i}`, what: T.map(c => cmp(r[c[0]])).join(', '), sheet: sheet[i][b], databricks: r[a] }); return false; });
    out.only_in_databricks = rest.length; out.only_in_sheet = [...near.values()].flat().length; out.compared += Math.max(rest.length, out.only_in_sheet); out.not_loaded = l.columns.filter(c => !job.map[c]);
    if (!f.filled) out.compared = out.only_in_databricks = 0; return out;
  }
  const nothing = c => c.compared ? null : c.no_column?.length ? `${some(c.no_column)} has no column yet, so there is nothing to compare` : 'The cells are still empty, so there is nothing to compare';
  const result = (c, short) => { const bad = c.compared - c.same; return nothing(c) ? { note: nothing(c) } : bad ? { warn: `${c.unit === 'row' || short ? `${n(bad, c.unit)} ${bad === 1 ? 'is' : 'are'}` : `${bad} of ${n(c.compared, 'cell')} ${bad === 1 ? 'is' : 'are'}`} different` } : { good: c.compared === 1 ? `The ${c.unit} is the same` : `All ${n(c.compared, c.unit)} are the same` }; };
  const cellRow = d => [{ ref: d.cell }, say(d.sheet), say(d.databricks)];

  /* The card before a setup is saved: what goes where, and the check against the numbers in the sheet */
  function askSave(all) {
    const old = 'The data may have changed since those numbers were made', queries = all.map(x => [x.d.name, x.d.sql]);
    if (all.length > 1) {
      const bad = all.filter(x => x.c.compared > x.c.same), cells = all.flatMap(x => x.c.different), k = bad.reduce((s, x) => s + x.c.compared - x.c.same, 0), period = [...new Set(all.map(x => x.c.period).filter(Boolean))];
      return { title: `Save ${all.length} auto ranges?`, yes: all.length === 2 ? 'Save both' : `Save all ${all.length}`, queries, safe: true, ...(k ? { warn: `${n(k, 'difference')}. ${old}.` } : {}),
        tables: [{ head: [period.length === 1 ? `Check: ${period[0]}` : 'Check', 'The same'], number: true, rows: all.map(x => [x.d.name, x.c.compared ? `${x.c.same.toLocaleString('en-GB')} of ${n(x.c.compared, x.c.unit)}` : 'Nothing to compare']) }, cells.length && { head: ['Cell', 'In the sheet', 'Databricks'], number: true, after: true, rows: cells.slice(0, 4).map(cellRow), more: Math.max(0, cells.length - 4) }].filter(Boolean) };
    }
    const [{ d, f, c }] = all, r = result(c), t = c.table, show = c.different.length ? c.different : c.sample, path = t && [...f.data.paths.values()][0];
    const facts = [['Name', d.name], ['Where', { ref: refAt(f.at) }], ...(t ? [['Column', `The month in row ${t.top + 1}, such as ${t.months.at(-1).ym}`], ['Row', path ? `${f.job.cols.group ? 'The group and name' : 'The name'} in column ${f.job.labels.map(j => colName(t.left + j)).join(' and ')}, such as ${path.filter(x => !isBlank(x)).join(', ')}` : ''], ['New month', f.job.roll ? 'The headings move on, the oldest month drops out' : ''], ['Kept', [c.formulas ? 'Formulas' : '', c.typed.length ? `what you typed in ${some(c.typed, 3)}` : ''].filter(Boolean).join(', ')]]
      : [['Rows', 'Old rows make way for the new ones'], ['Columns', `${Object.values(f.job.map).filter(Boolean).length} filled by heading${c.replaces.length ? `. This replaces the formula in ${some(c.replaces, 3)}` : ''}`], ['Kept', [c.formulas.length ? `Formulas in ${some(c.formulas, 3)}` : '', c.typed.length ? `what you typed in ${some(c.typed, 3)}` : ''].filter(Boolean).join(', ')]])].filter(([, v]) => v);
    return { title: d.old ? 'Change this auto range?' : 'Save this auto range?', yes: 'Save', safe: true, facts, queries, ...r, ...(r.warn ? { warn: `${r.warn}. ${old}.` } : {}), tables: show.length ? [{ head: [c.period ? `Check: ${c.period}` : 'Check', 'In the sheet', 'Databricks'], number: true, rows: show.slice(0, 4).map(x => [c.unit === 'row' ? { ref: x.cell } : x.what, say(x.sheet), say(x.databricks)]), more: Math.max(0, c.different.length - 4) }] : [] };
  }
  /* key: of the one that changes. seen: which names belong to it, learned from the sheet */
  async function saveRange(d, f, c) {
    const key = d.old?.key || newKey(), ref = refAt(f.at), had = d.old?.seen?.keys || [], deep = k => k.split(SEP).length, seen = f.job.kind !== 'months' ? undefined : !c.keys.length && had.length ? d.old.seen : { keys: [...new Set([...had.filter(k => !c.keys.length || deep(k) === deep(c.keys[0])), ...c.keys])], groups: c.found.groups, other: c.found.other };
    await run(async ctx => { pin(ctx, { key }, f.at); await ctx.sync(); });
    const none = Object.fromEntries(['map', 'heads', 'labels', 'cols', 'year', 'roll', 'seen'].map(k => [k, undefined]));  // what the other kind has
    return saveJob({ ...none, key, name: d.name, sql: d.sql, ref, ...f.job, seen });
  }
  const restoreRange = job => run(async ctx => { ctx.workbook.setName(nameOf(job), '=' + (([s, a]) => quote(s) + '!' + a.replace(/[A-Z]+|\d+/g, x => '$' + x))(split(job.ref))); await ctx.sync(); }).then(() => saveJob(job));
  /* Gives the setup with the place that it has now, for restoreRange */
  const dropRange = async job => { const ref = await run(async ctx => { const names = await loadNames(ctx), ref = refFrom(names, job); if (names.some(x => x.name === nameOf(job))) { ctx.workbook.deleteName(nameOf(job)); await ctx.sync(); } return ref; }).catch(() => job.ref); await forget(job.key); return { ...job, ref: /#REF!/.test(ref) ? job.ref : ref }; };

  /* Claude's setups, each with the rows of its query for a period that is in the sheet already */
  ops.range_save = a => inTurn(async () => {
    const all = [], taken = a.loads.map(id => { const l = loads[id]; delete loads[id]; return l; }); await readSetup();
    for (const l of taken) {
      const d = { ...l.job, old: store().jobs.find(j => j.name.toLowerCase() === l.job.name.toLowerCase()) };
      try {
        if (d.old && !d.old.kind) throw new Error('There is an auto table with this name. Choose another name');
        await run(async ctx => { const was = d.old && refFrom(await loadNames(ctx), d.old), f = await fit(ctx, d, l), c = await compare(ctx, f, l); all.push({ d, f, c, was: /#REF!/.test(was) ? d.old.ref : was }); });
      } catch (e) { throw Object.assign(new Error(taken.length > 1 ? `${d.name}: ${friendly(e)}` : friendly(e)), { stop: e.stop }); }
    }
    if (!await UI.approve(askSave(all))) return { saved: false, reason: 'The user declined. Ask what they want instead.' };
    const made = []; for (const x of all) made.push(await saveRange(x.d, x.f, x.c));
    UI.changed({ text: all.length > 1 ? `Set up ${all.length} auto ranges: ${made.map(j => j.name).join(', ')}` : `${all[0].d.old ? 'Changed' : 'Set up'} auto range “${made[0].name}”`, undo: async () => { for (const [i, x] of all.entries()) x.d.old ? await restoreRange({ ...x.d.old, ref: x.was }) : await dropRange(made[i]); } });
    return { saved: true, ranges: all.map(({ f, c }, i) => ({ name: made[i].name, address: refAt(f.at), check: { period: c.period || undefined, compared: c.compared, same: c.same, unit: c.unit, different: c.different.slice(0, 20), note: nothing(c) || undefined, empty_cells: c.empty || undefined, only_in_databricks: c.only_in_databricks || undefined, only_in_sheet: c.only_in_sheet || undefined }, months_without_a_column: c.no_column?.length ? c.no_column : undefined, not_loaded: c.not_loaded?.length ? c.not_loaded : undefined, typed_by_people_and_left_alone: c.typed.length ? c.typed.slice(0, 20) : undefined })) };
  });

  const goRange = job => run(async ctx => { const at = await place(ctx, job); return show(ctx, at.ws, at.ws.getRangeByIndexes(at.top, at.left, at.rows, at.cols)); });
  Object.assign(XL.kit, { fillRange, dropRange, restoreRange });
  XL.ranges = { places, month, findRows, forNext, mapRefs, goRange, dropRange, restoreRange, saveRange, look: d => run(async ctx => {
      const { at, rows, best, bare } = await lookAt(ctx, d), first = best.months[0]?.c, name = d.names?.length === 1 ? colNo(d.names[0]) - at.left : first ? 0 : -1; let twice = [];
      if (name >= 0 && name < at.cols) { const r = at.ws.getRangeByIndexes(at.top + best.i + 1, at.left + name, Math.max(1, at.rows - best.i - 1), 1); r.load('values'); await ctx.sync(); const all = r.values.map(x => String(x[0]).trim()).filter(Boolean); twice = [...new Set(all.filter((x, i) => all.indexOf(x) !== i))]; }
      return { left: at.left, rows: rows.map(({ row, months }) => ({ row, months: months.length })), head: best.months.length ? best.row : null, first, bare, twice };
    }),
    headings: ref => run(async ctx => { const at = await area(ctx, ref), r = at.ws.getRangeByIndexes(at.top, at.left, Math.min(at.rows, 201), at.cols); r.load('values,formulas'); await ctx.sync(); const heads = r.values[0].map(v => String(v).trim()); return { headers: heads.filter(Boolean), held: Object.fromEntries(heads.map((h, j) => [h, { formula: isF(r.formulas[1]?.[j]), values: r.values.slice(1).map(x => x[j]).filter(v => !isBlank(v)) }]).filter(([h]) => h)) }; }),
    fit: (d, l) => run(async ctx => { const f = await fit(ctx, d, l), c = f.job.kind === 'months' ? await compare(ctx, f, l) : null; return { f, c }; }) };
})();
