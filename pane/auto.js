/* "Auto tables" tab: Excel tables linked to queries, one shared data period. Uses helpers from app.js. */
const Auto = (() => {
  const FROM = 'from_date', TO = 'to_date';
  const PERIODS = {
    prev_month: ['Last month', 'prev_month_start', 'prev_month_end'],
    mtd: ['This month to yesterday', 'mtd_start', 'yesterday'],
    prev_week: ['Last week', 'prev_week_start', 'prev_week_end'],
    ytd: ['This year to yesterday', 'ytd_start', 'yesterday'],
    month: ['One month'], custom: ['Custom dates'],
  };
  const MODES = {
    key: ['Replace the same period', 'Deletes rows with the same value in the key column, then adds the new rows. Keeps history and is safe to run twice.'],
    replace: ['Replace everything', 'Deletes all old rows and keeps only the data of this run.'],
    append: ['Add new rows only', 'Keeps old rows and adds the new ones at the end. Running the same period twice creates duplicates.'],
  };
  const dmy = Pick.dmy, pick = Pick.list;
  const lastDay = ym => { const [y, m] = ym.split('-'); return `${ym}-${new Date(y, m, 0).getDate()}`; };
  const uses = (job, p) => XL.paramNames(job.sql).includes(p);
  const field = (label, ...kids) => el('label', 'field', el('span', '', label), ...kids);
  /* Query box coloured like the Databricks SQL editor: a transparent textarea on top of the coloured text */
  const KEYWORDS = new Set(('select from where and or not in is null like ilike rlike between exists case when then else end as on join inner left right full outer cross semi anti lateral view using '
    + 'group by order having limit offset distinct all any union intersect except minus with recursive over partition rows range unbounded preceding following current row asc desc nulls first last '
    + 'qualify window pivot unpivot for values true false interval filter grouping sets rollup cube tablesample').split(' '));
  const NAME = '(?:`[^`]*`|[a-z_]\\w*)';
  const TOKEN = new RegExp(`(--[^\\n]*|/\\*[\\s\\S]*?(?:\\*/|$))|('(?:[^'\\\\]|\\\\[\\s\\S])*(?:'|$)|"[^"]*(?:"|$))|((?<![\\w:\\])]):[a-z_]\\w*)|(${NAME})\\.(${NAME})(?!\\s*\\()|(\\b\\d+(?:\\.\\d+)?\\b)|(${NAME})|([()]+)|([=<>!+\\-*/%|&^~]+)`, 'gi');
  function paintSql(pre, sql, badLine) {
    const lines = [el('div')];
    const put = (text, cls) => text.split('\n').forEach((part, i) => { if (i) lines.push(el('div')); if (part) lines.at(-1).append(cls ? el('i', cls, part) : part); });
    let at = 0;
    for (const m of sql.matchAll(TOKEN)) {
      put(sql.slice(at, m.index)); at = m.index + m[0].length;
      const [all, note, text, param, owner, column, number, word, paren, op] = m;
      if (owner) { put(owner, 'col'); put('.'); put(column, 'col'); continue; }
      const next = sql.slice(at, at + 20);
      put(all, note ? 'note' : text ? 'str' : param ? 'par' : number ? 'num' : paren ? 'bra' : op ? 'op'
        : KEYWORDS.has(word.toLowerCase()) || /^\s*\(/.test(next) || /^(date|timestamp)$/i.test(word) && /^\s*'/.test(next) ? 'key' : '');
    }
    put(sql.slice(at));
    lines[badLine - 1]?.classList.add('err');
    pre.replaceChildren(...lines);
  }

  let running = false, halted = false, choice = null;  // choice: 'month' / 'custom' picked but not filled in yet
  const NEW = '\u0001new';             // map value: make a new table column for this query column
  const state = new Map();             // job key -> {busy}, {note} or {error}

  /* Replace the fixed dates of a pasted query by the shared period */
  function periodize(sql) {
    const found = [...sql.matchAll(/(<=|>=|<|>|=|\bbetween\b|\band\b)?(\s*(?:(?:to_)?date\s*\(\s*)?)(\bdate\s*)?'(\d{4})(-?)(\d\d)\5(\d\d)'/gi)]
      .map(m => ({ all: m[0], at: m.index, op: (m[1] || '').toLowerCase(), gap: m[2], dash: m[5], day: `${m[4]}-${m[6]}-${m[7]}` }));
    let from, to;
    for (let i = 0; i < found.length - 1 && !from; i++) if (found[i].op === 'between' && found[i + 1].op === 'and') [from, to] = [found[i], found[i + 1]];
    if (!from) { from = found.find(f => f.op === '>='); to = found.find(f => f.op === '<=' || f.op === '<'); }
    if (!from || !to) return null;
    const put = (name, f) => { const d = f.op === '<' ? `date_add(:${name}, 1)` : `:${name}`; return f.dash ? d : `date_format(${d}, 'yyyyMMdd')`; };
    let out = '', at = 0; const rest = [];
    for (const f of found) {
      const name = f.day === from.day && f.op !== '<' ? FROM : f.day === to.day && (f.op === '<') === (to.op === '<') ? TO : null;
      if (!name) { rest.push(f.day); continue; }
      const word = sql.slice(f.at, f.at + f.op.length);
      out += sql.slice(at, f.at) + word + (f.gap || ' ') + put(name, f); at = f.at + f.all.length;
    }
    const end = to.op === '<' ? new Date(Date.parse(to.day) - 864e5).toISOString().slice(0, 10) : to.day;
    return { sql: out + sql.slice(at), from: from.day, to: end, rest: [...new Set(rest)] };
  }

  async function setPeriod(a, b, keep = null) {
    await XL.saveParam({ name: FROM, type: 'date', value: a }, { name: TO, type: 'date', value: b });
    choice = keep; show();
  }
  const span = (a, b) => Promise.all([a, b].map(v => XL.resolveDate(v))).then(d => d.map(dmy).join(' to '));
  const periodSaved = () => XL.store().params.some(p => p.name === FROM) && XL.store().params.some(p => p.name === TO);

  /* ---------- list ---------- */
  let turn = 0, seen = '';  // seen: the setup that the list shows now
  const setup = () => { const { jobs, params } = XL.store(); return JSON.stringify([jobs.map(XL.setupOf), params]); };
  /* Did a colleague who has the same file open change something, or run a table? Excel does not tell, so this looks when the user comes to the list, and at each click in the workbook */
  async function look() {
    if (running || $('data').hidden) return;
    const was = JSON.stringify(XL.store());
    await XL.readSetup();
    if (JSON.stringify(XL.store()) !== was) show();
  }
  async function show() {
    const mine = ++turn, shows = setup(), { jobs, params } = XL.store();
    $('data-count').hidden = !jobs.length; $('data-count').textContent = jobs.length;
    if ($('data').hidden) return;
    const val = n => params.find(p => p.name === n)?.value;
    const box = [];
    if (jobs.some(j => uses(j, FROM) || uses(j, TO))) {
      const a = val(FROM), b = val(TO);
      const kind = choice || Object.keys(PERIODS).find(k => PERIODS[k][1] === a && PERIODS[k][2] === b)
        || (/-01$/.test(a) && lastDay(a.slice(0, 7)) === b ? 'month' : 'custom');
      const days = await XL.resolveFor(`:${FROM} :${TO}`).catch(() => []), at = i => days[i]?.value;
      const card = el('section', 'period', field('Data period', pick(await Promise.all(Object.entries(PERIODS).map(async ([k, v]) => [k, v[0], v[1] && await span(v[1], v[2])])), kind, k => {
        if (PERIODS[k][1]) return setPeriod(PERIODS[k][1], PERIODS[k][2]);
        const ym = (at(0) || Pick.iso(new Date())).slice(0, 7);  // start from the period shown now, never from an empty field
        k === 'month' ? setPeriod(ym + '-01', lastDay(ym)) : setPeriod(at(0) || ym + '-01', at(1) || lastDay(ym), 'custom');
      })));
      if (kind === 'month') card.append(Pick.month(at(0).slice(0, 7), v => setPeriod(v + '-01', lastDay(v))));
      if (kind === 'custom') card.append(el('div', 'two', field('From', Pick.date(at(0), v => setPeriod(v, at(1) < v ? v : at(1), 'custom'))), field('To', Pick.date(at(1), v => setPeriod(at(0) > v ? v : at(0), v, 'custom')))));
      if (at(0) && kind !== 'custom') card.append(el('small', '', `${dmy(at(0))} to ${dmy(at(1))}`));
      box.push(card);
    }
    const others = params.filter(p => p.name !== FROM && p.name !== TO && jobs.some(j => uses(j, p.name)));
    if (others.length) box.push(el('section', 'period', ...others.map(p => paramField(p, v => XL.saveParam(v).then(show)))));

    const rows = [];
    for (const j of jobs) {
      const s = state.get(j.key) || {};
      const now = await XL.resolveFor(j.sql).catch(e => e);
      const stale = now instanceof Error ? now.message : j.at && now.length && JSON.stringify(now) !== JSON.stringify(j.used) ? 'Not run for this period yet' : null;
      const when = j.at ? `${vn(j.rows)} rows, last run ${new Date(j.at).toLocaleString('en-GB', { hour: '2-digit', minute: '2-digit', day: '2-digit', month: '2-digit' })}${j.by ? ` by ${j.by}` : ''}` : 'Never run';
      const still = b => { b.disabled = !!s.busy; return b; };
      const go = s.busy ? btn('Stop', 'btn', stopRun) : btn('Run', 'btn', () => run([j], seen)); go.disabled = running && !s.busy || halted && running;
      rows.push(el('div', 'item', el('div', 'top', el('b', '', j.name), go),
        s.busy ? el('small', 'going', s.busy) : s.error ? el('small', 'bad', s.error) : s.note ? el('small', 'warn', s.note) : j.create ? el('small', 'warn', `Table ${j.table} is not in this workbook. Run creates it, or press Edit to use another table.`) : el('small', stale ? 'warn' : '', stale || when),
        el('div', 'acts', j.create ? null : btn('Open table', 'link', () => XL.goTable(j).catch(e => toast(friendly(e)))),
          still(btn('Edit', 'link', () => edit(j))), btn('Ask about it', 'link', () => { tab('chat'); submit(`Explain the auto table “${j.name}”: what data it loads, for which period, and how it updates`); }),
          s.connect ? btn('Connect to Databricks', 'link', () => Dbx.open()) : s.error && btn('Ask Claude to fix it', 'link', () => { tab('chat'); submit(`Running the auto table “${j.name}” failed: ${s.detail || s.error}\nFind the cause and fix it. Ask me before you change what the data means.`); }),
          still(btn('Unlink', 'link', () => unlink(j))))));
    }
    if (mine !== turn) return;  // a newer redraw has started
    seen = shows;
    if (!jobs.length) rows.push(el('div', 'none', el('p', '', 'Link an Excel table to a Databricks query. Every week or month, pick the period and press Run.')));
    $('auto-top').replaceChildren(...box);
    $('auto-list').replaceChildren(...rows);
    $('run-all').hidden = jobs.length < 2; $('run-all').disabled = halted && running;
    $('run-all').textContent = running ? (halted ? 'Stopping…' : 'Stop') : `Run all ${jobs.length} tables`;
    $('run-all').onclick = () => running ? stopRun() : run(jobs, seen);
  }

  async function unlink(j) {
    await XL.forget(j.key); state.delete(j.key);
    if (!running) setTarget($('auto-log'));
    UI.changed({ text: `Unlinked “${j.name}”. The data stays in the table`, undo: () => XL.saveJob(j) });
    if (!running) setTarget(null);
    show();
  }

  /* Up to 3 queries at a time; the tables are written one after the other. shown: the setup that the user saw when pressing Run */
  async function run(jobs, shown) {
    if (busy) return toast('Wait for the current request in Chat to finish first');
    if (!$('remote').hidden) return toast('This workbook is on Remote Control. Bring the chat back first');
    if (running) return;
    running = true; halted = false;
    if (shown) {
      await XL.readSetup().catch(() => {});
      if (setup() !== shown) { running = false; show(); return toast('Someone else changed the auto tables just now. Check them, then run again'); }
    }
    setTarget($('auto-log')); $('auto-log').replaceChildren();
    const { params } = XL.store();  // one period for all tables, also when a colleague changes it meanwhile
    let ok = 0;
    const waiting = [...jobs], lane = async () => {
      for (let j; !halted && (j = waiting.shift());) {
        const job = XL.store().jobs.find(x => x.key === j.key); if (!job) continue;  // unlinked while it was waiting
        state.set(j.key, { busy: 'Waiting for Databricks…' }); show();
        try {
          const r = await call('run', { job, used: await XL.resolveFor(job.sql, params) });
          state.set(j.key, r.written ? {} : { note: r.note || r.reason }); ok += r.written ? 1 : 0;
        } catch (e) { state.set(j.key, e.info?.stopped ? { note: 'Stopped, the table was left as it was' } : { error: e.message, ...e.info }); }
        show();
      }
    };
    await Promise.all(Array.from({ length: Math.min(3, jobs.length) }, lane));
    running = false; setTarget(null); show();
    toast(halted ? 'Stopped' : ok === jobs.length ? `Updated ${ok} table${ok > 1 ? 's' : ''}` : `Updated ${ok} of ${jobs.length} tables`);
  }
  const stopRun = () => { halted = true; for (const c of [...cards]) c(); send({ t: 'stop' }); };
  const writing = key => { if (state.get(key)?.busy) { state.set(key, { busy: 'Writing to Excel…' }); show(); } };

  /* ---------- comparing a query with a table ---------- */
  function edits(a, b) {  // Levenshtein distance
    let row = Array.from({ length: b.length + 1 }, (_, i) => i);
    for (let i = 1; i <= a.length; i++) { const next = [i]; for (let j = 1; j <= b.length; j++) next[j] = Math.min(next[j - 1] + 1, row[j] + 1, row[j - 1] + (a[i - 1] !== b[j - 1])); row = next; }
    return row[b.length];
  }
  function similar(col, headers) {
    const a = XL.norm(col); if (a.length < 4) return null;
    const near = headers.map(h => { const b = XL.norm(h); return [h, b.length < 4 ? 99 : a.includes(b) || b.includes(a) ? 1 : edits(a, b)]; }).sort((x, y) => x[1] - y[1]);
    return near[0]?.[1] <= (a.length < 8 ? 1 : 2) && near[0][1] !== near[1]?.[1] ? near[0][0] : null;  // only when one header is clearly the closest
  }
  const shape = v => String(v).replace(/^'/, '').replace(/\d/g, '9').replace(/[a-z]+/gi, 'a');
  function differs(got, has, isKey) {
    if (!got.length || !has.length) return null;
    if (XL.wantsNumbers(has)) got = got.map(v => XL.plain(v) ? Number(v) : v);  // the same happens when the rows are loaded
    const num = l => l.every(v => typeof v === 'number'), a = num(got), b = num(has);
    if (a !== b && (a || has.every(v => isNaN(v)) || isKey)) return `The table has ${b ? 'numbers' : 'text'} here (${has[0]}), the query returns ${a ? 'numbers' : 'text'} (${got[0]}).` + (isKey ? ' Old rows of the same period will not be found, so rows can be duplicated.' : '');
    if (isKey && !a && !got.some(v => has.some(h => shape(h) === shape(v)))) return `Written differently in the table (${has[0]}) and in the query (${got[0]}). Old rows of the same period will not be found, so rows can be duplicated.`;
    return null;
  }
  const shown = (v, kind) => kind?.startsWith('date') && typeof v === 'number' ? dmy(new Date((v + (v < 60) - 25569) * 864e5).toISOString().slice(0, 10)) : typeof v === 'number' ? v.toLocaleString('en-GB') : String(v).replace(/^'/, '');

  function paramField(p, save) {
    const cell = String(p.value ?? '').startsWith('cell:'), token = p.type === 'date' && XL.DATES[p.value];
    const kind = cell ? 'cell' : token ? p.value : 'fixed';
    if (kind === 'fixed' && p.type === 'date') return field(p.name, how(), Pick.date(p.value, v => save({ ...p, value: v })));
    const i = el('input'); i.value = cell ? p.value.slice(5) : p.value ?? ''; i.placeholder = cell ? 'Sheet1!B1' : '';
    i.onchange = () => save({ ...p, value: (kind === 'cell' ? 'cell:' : '') + i.value.trim() });
    function how() { return pick([...(p.type === 'date' ? Object.entries(XL.DATES).map(([k, v]) => [k, v[0]]) : []), ['fixed', p.type === 'date' ? 'Fixed date' : 'Fixed value'], ['cell', 'From a cell']], kind,
      k => save({ ...p, value: k === 'fixed' ? '' : k === 'cell' ? 'cell:' : k })); }
    return field(p.name, how(), token ? null : i);
  }

  /* ---------- add / edit ---------- */
  async function edit(job) {
    let tables = await XL.listTables();
    await XL.readSetup();
    if (job && !(job = XL.store().jobs.find(j => j.key === job.key))) { show(); return toast('Someone else unlinked this auto table'); }
    const f = { key: null, name: '', sql: '', map: null, mode: 'key', keys: [], ...job };
    f.table = (job && XL.tableOf(tables, job) || tables.find(t => t.selected) || tables[0])?.name;
    let fills = [];  // parts of the screen that wait for the example values
    let sample = null, note = null, fail = null, modeSet = false, showSpare = false, held = {}, kept = new Map(), guessed = new Set();  // held: what the Excel table contains now
    const extra = Object.fromEntries(XL.store().params.map(p => [p.name, p])), given = { ...extra };
    let before = job && JSON.stringify(XL.setupOf(job));  // to see whether a colleague changes it meanwhile
    const page = $('form');
    const close = () => { send({ t: 'stop_check' }); page.hidden = true; $('btn-add').focus(); };
    const table = () => tables.find(t => t.name === f.table);
    const TIME = /tháng|thang|month|kỳ|period|week|tuần/i;
    const guessKey = () => { const h = Object.values(f.map).filter(x => x && x !== NEW); return h.find(x => TIME.test(x)) || h.find(x => /ngày|ngay|date/i.test(x)) || h[0]; };

    /* The user may have changed the table while this screen was open */
    async function refresh() {
      tables = await XL.listTables();
      if (!table()) throw new Error('This table is no longer in the workbook. Choose another one');
    }
    async function check() {
      await refresh();
      const names = XL.paramNames(f.sql);
      for (const n of names) if (!extra[n]) extra[n] = { name: n, type: [FROM, TO].includes(n) ? 'date' : 'text', value: n === FROM ? 'prev_month_start' : n === TO ? 'prev_month_end' : '' };
      const empty = names.find(n => String(extra[n].value ?? '').replace(/^cell:/, '') === '');
      if (empty) throw new Error(`Parameter “${empty}” has no value. Fill it in below the query`);
      const mine = names.filter(n => extra[n] !== given[n]);  // the others can have been changed by a colleague meanwhile
      if (mine.length) await XL.saveParam(...mine.map(n => given[n] = extra[n]));
      const params = await XL.resolveFor(f.sql), [got, now] = await Promise.all([call('columns', { sql: f.sql, params }), XL.tableSample(f.table)]);
      const twice = got.columns.find((c, i) => got.columns.indexOf(c) !== i);
      if (twice) throw Object.assign(new Error(), { info: { title: `Two columns are both named “${twice}”`, text: `Give one of them another name, for example: b.${twice} AS ${twice}_2` } });
      held = now; guessed = new Set();
      const headers = table().headers, before = Object.fromEntries(Object.entries(f.map || {}).filter(([c, h]) => got.columns.includes(c) && (!h || headers.includes(h))));
      f.map = { ...XL.autoMap(got.columns, headers), ...before };
      kept = new Map();
      for (const c of got.columns) if (!(c in before) && held[f.map[c]]?.formula) { kept.set(c, f.map[c]); f.map[c] = null; }  // a formula column stays a formula unless the user chooses otherwise
      for (const c of got.columns) if (!f.map[c] && !(c in before) && !kept.has(c)) {
        const h = similar(c, headers.filter(h => !Object.values(f.map).includes(h) && !held[h]?.formula));
        if (h) { f.map[c] = h; guessed.add(c); }
      }
      if (!f.keys.every(k => Object.values(f.map).includes(k)) || !f.keys.length) f.keys = [guessKey()].filter(Boolean);
      if (!f.key && !modeSet) f.mode = names.some(n => n === FROM || n === TO) || periodize(f.sql) || Object.values(f.map).some(h => TIME.test(h)) ? 'key' : 'replace';  // no period anywhere: the query returns everything each time
      sample = got;
      examples(got, params);
    }
    /* Example values take as long as the query itself. They come when they are ready; the user can go on without them */
    async function examples(mine, params) {
      page.dataset.examples = 'loading';
      try { mine.rows = await call('examples', { sql: f.sql, params }); } catch (e) { mine.rows = []; mine.error = e.info; }
      if (sample !== mine) return;
      page.dataset.examples = 'ready';
      if (mine.error?.stopped || page.hidden) return;
      if (mine.error) { fail = mine.error; draw(); } else fills.forEach(fill => fill());
    }
    async function save(andRun) {
      await refresh();
      const lost = Object.values(f.map).find(h => h && h !== NEW && !table().headers.includes(h));
      if (lost) { sample = null; throw new Error(`The table no longer has the column “${lost}”. Check the query again to match the columns`); }
      await XL.readSetup();
      const now = job && XL.store().jobs.find(j => j.key === job.key), text = now && JSON.stringify(XL.setupOf(now));
      if (text !== before) { before = text; throw new Error('Someone else changed this auto table while this screen was open. Close the screen to keep that version, or save again to replace it with yours'); }
      const add = sample.columns.filter(c => f.map[c] === NEW), taken = new Set(table().headers.map(h => h.toLowerCase()));
      const names = add.map(c => { let n = c; for (let i = 2; taken.has(n.toLowerCase()); i++) n = `${c} ${i}`; taken.add(n.toLowerCase()); return n; });
      if (add.length) await XL.addColumns(f.table, names);
      add.forEach((c, i) => { f.map[c] = names[i]; });  // not before: when there is no room for them, the user makes room and saves again
      const j = await XL.saveJob({ ...XL.setupOf(f), create: false, key: f.key || XL.newKey(), name: f.name.trim() || f.table });
      close(); show();
      if (andRun) run([j]); else toast('Saved in this workbook. Press Ctrl+S to keep it');
    }

    function draw() {
      const kids = [el('div', 'data-head', el('h1', '', job ? 'Edit auto table' : 'Add auto table'), (() => { const b = btn('', 'icon', close); b.ariaLabel = 'Close'; b.append(icon('x')); return b; })())];
      if (!tables.length) {
        kids.push(el('p', 'none', 'This workbook has no Excel tables yet. Select your data, press Ctrl+T to make a table, then open this screen again.'));
        page.replaceChildren(...kids); return;
      }
      kids.push(field('Excel table', pick(tables.map(t => [t.name, `${t.name} (${t.sheet})`]), f.table, v => { f.table = v; f.map = sample = fail = null; draw(); })));
      const name = el('input'); name.value = f.name; name.placeholder = table().name; name.oninput = () => { f.name = name.value; };
      kids.push(field('Name', name));
      const sql = el('textarea', 'sql'), paint = el('pre'); sql.value = f.sql; sql.spellcheck = false; paint.ariaHidden = 'true'; sql.placeholder = "SELECT …\nWHERE order_date BETWEEN '2026-11-01' AND '2026-11-30'";
      const hint = el('div', 'hint');
      const scan = () => {
        f.sql = sql.value; paintSql(paint, f.sql, fail?.line);
        const p = periodize(f.sql);
        hint.replaceChildren(...(p ? [el('span', '', `This query is fixed to ${dmy(p.from)} to ${dmy(p.to)}, so you would have to edit it every period.`),
          btn('Use the data period', 'btn', async () => {
            f.sql = p.sql; sample = null;
            if (!periodSaved()) for (const [n, v] of [[FROM, 'prev_month_start'], [TO, 'prev_month_end']]) extra[n] = { name: n, type: 'date', value: v };
            note = p.rest.length ? `Other fixed dates remain: ${p.rest.map(dmy).join(', ')}. If they should move too, ask Claude to change them.` : null;
            draw();
          })] : note ? [el('span', '', note)] : []));
        hint.hidden = !hint.childNodes.length;
      };
      sql.oninput = () => { note = null; const had = sample; sample = fail = null; if (had && !had.rows) send({ t: 'stop_check' }); page.querySelector('.problem')?.remove(); scan(); if (had) { page.querySelectorAll('.after').forEach(x => x.remove()); page.append(checkBar()); } };
      kids.push(field('Databricks query', el('div', 'sqlbox', el('div', 'sqlin', paint, sql))), hint, btn('No query yet? Ask Claude to write it', 'link', () => {
        close(); tab('chat'); input.value = `Update the table ${table().name} from Databricks every month. The data I need: `; sync(); input.focus();
      }));
      const names = XL.paramNames(f.sql).filter(n => n !== FROM && n !== TO);
      for (const n of names) {
        extra[n] ||= { name: n, type: 'text', value: '' };
        kids.push(el('div', 'two', field(`Parameter ${n}`, pick([['text', 'Text'], ['number', 'Number'], ['date', 'Date']], extra[n].type, t => { extra[n] = { name: n, type: t, value: '' }; draw(); })), paramField(extra[n], async v => { extra[n] = v; draw(); })));
      }
      if (fail) kids.push(problem(fail));
      if (!sample) kids.push(checkBar());
      else kids.push(...matching());
      const y = page.scrollTop; page.replaceChildren(...kids.filter(Boolean)); page.scrollTop = y; scan();
    }
    /* Check query, with a way out when it takes long */
    function checkBar() {
      const wait = el('small', '', ''), stop = btn('Cancel', 'link', () => { stopped = true; send({ t: 'stop_check' }); }), go = btn('Check query', 'btn main', test);
      let stopped = false;
      stop.hidden = true;
      async function test() {
        if (!f.sql.trim()) return page.querySelector('.sql').focus();
        const from = Date.now(), tick = setInterval(() => {
          const s = Math.round((Date.now() - from) / 1000); go.textContent = `Checking… ${s}s`;
          if (s >= 6) wait.textContent = 'The first query of the day can take about 30 seconds.';
          stop.hidden = s < 3;
        }, 1000);
        page.querySelector('.problem')?.remove(); go.disabled = true; go.textContent = 'Checking…'; fail = null;
        try { await check(); } catch (e) { fail = stopped ? { title: 'Check cancelled' } : e.info || { title: e.message }; }
        clearInterval(tick);
        if (page.hidden) return;
        draw();
        const box = page.querySelector('.sqlbox'), line = box.querySelector('.err');
        if (line) box.scrollTop = line.offsetTop - 40;
        page.querySelector(fail ? '.problem' : '.after')?.scrollIntoView({ behavior: 'smooth', block: fail ? 'nearest' : 'start' });
      }
      const bar = el('div', 'acts check', go, stop, wait); bar.test = test; return bar;
    }

    const askFix = what => { close(); tab('chat'); submit(`Fix this Databricks query, then link it to the Excel table ${table().name} as an auto table. ${what}\n\`\`\`sql\n${f.sql}\n\`\`\``); };
    function problem(x) {
      const use = w => { const lines = f.sql.split('\n'), re = new RegExp(`(^|[^\\w])\`?${x.word}\`?(?![\\w])`, 'g'), at = x.line ? x.line - 1 : 0;
        for (let i = at; i < (x.line || lines.length); i++) lines[i] = lines[i].replace(re, `$1${/^[a-z_]\w*$/i.test(w) ? w : '`' + w + '`'}`);
        f.sql = lines.join('\n'); fail = null; draw(); page.querySelector('.check').test(); };
      return el('div', 'problem', el('b', '', x.title + (x.line ? ` (line ${x.line})` : '')), x.text ? el('span', '', x.text) : null,
        x.suggest?.length ? el('div', 'acts', ...x.suggest.map(w => btn(w, 'btn code', () => use(w)))) : null,
        x.connect ? el('div', 'acts', btn('Connect to Databricks', 'btn', () => Dbx.open(null, 'btn-add')))
          : x.detail || x.text ? el('div', 'acts', btn('Ask Claude to fix it', 'link', () => askFix(`The error is: ${x.detail || x.title}`))) : null,
        x.detail ? el('details', '', el('summary', '', 'Full message'), el('pre', '', x.detail)) : null);
    }

    /* Which query column fills which table column, and everything that does not fit */
    function matching() {
      const headers = table().headers, cols = sample.columns, out = [];
      const spare = cols.filter(c => !f.map[c] && !kept.has(c)), used = Object.values(f.map).filter(Boolean), mapped = used.filter(h => h !== NEW);
      const twice = mapped.find((h, i) => mapped.indexOf(h) !== i);
      fills = [];
      const idle = headers.filter(h => !mapped.includes(h)), calc = idle.filter(h => held[h]?.formula), blank = idle.filter(h => !held[h]?.formula);
      const set = (list, v) => { list.forEach((c, i) => { f.map[c] = typeof v === 'function' ? v(i) : v; guessed.delete(c); }); if (!f.keys.every(k => Object.values(f.map).includes(k))) f.keys = [guessKey()].filter(Boolean); draw(); };
      const addAll = btn(`Add ${spare.length > 1 ? `these ${spare.length} columns` : 'it'} to the table`, 'btn', () => set(spare, NEW));

      const many = used.length && spare.length > 3;  // long lists stay folded
      const tell = [];
      if (!used.length) tell.push(el('div', 'problem', el('b', '', 'No column name in the query matches the table'), el('span', '', `The table has: ${headers.join(', ')}. Choose the columns below, or:`),
        el('div', 'acts', btn('Match in the same order', 'btn', () => { const free = headers.filter(h => !held[h]?.formula); set(cols, i => free[i] || null); }), addAll)));
      else if (spare.length) tell.push(el('div', 'hint', el('span', '', many ? `${spare.length} query columns are not in the table, so they are not loaded.` : `Not in the table, so not loaded: ${spare.join(', ')}. Choose a column below if it has another name there.`), addAll));
      else if (!guessed.size && !kept.size) tell.push(el('small', 'good', icon('check'), `All ${cols.length} query columns have a place in the table`));
      if (guessed.size) tell.push(el('div', 'hint', el('span', '', `Matched by a similar name, please check: ${[...guessed].map(c => `${c} → ${f.map[c]}`).join(', ')}`)));
      const same = [...kept].filter(([c]) => !f.map[c]);
      if (same.length) tell.push(el('div', 'hint', el('span', '', `Your formula is kept in ${same.map(([, h]) => `“${h}”`).join(', ')}, so ${same.map(([c]) => c).join(', ')} from the query is not loaded. Choose the column below to use the query instead.`)));
      const none = el('small', 'warn', 'The query works but has no rows for this period.'); tell.push(none);
      fills.push(() => { none.hidden = !sample.rows || sample.rows.length > 0 || !!sample.error; });

      const line = c => {
        const i = cols.indexOf(c), h = f.map[c], old = h && h !== NEW ? held[h] : null, eg = el('small'), warn = el('small', 'warn');
        fills.push(() => {
          const got = (sample.rows || []).map(r => r[i]).filter(v => v !== '' && v != null);
          eg.textContent = !sample.rows ? 'Loading an example…' : sample.rows.length ? `e.g. ${got.length ? shown(got[0], sample.kinds[i]) : 'empty'}` : '';
          warn.textContent = old ? differs(got, old.values, f.mode === 'key' && f.keys[0] === h) || (old.formula ? `“${h}” has a formula. Loading data here replaces it.` : '') : '';
          warn.hidden = !warn.textContent;
        });
        return el('div', 'map', el('span', '', c, eg), pick([['', 'Do not load'], ...headers.map(x => [x, x, held[x]?.formula ? 'formula' : '']), [NEW, 'Add as a new column']], h || '', v => set([c], v || null)), warn);
      };
      const fold = many ? el('details', 'fold', el('summary', '', `Choose from the ${spare.length} other columns`), ...spare.map(line)) : null;
      if (fold) { fold.open = showSpare; fold.ontoggle = () => { showSpare = fold.open; }; }
      out.push(el('section', 'after', el('h2', '', 'Which column goes where'), ...tell, ...cols.filter(c => !many || !spare.includes(c)).map(line), fold,
      calc.length ? el('small', '', `Formulas are kept and copied down: ${calc.join(', ')}`) : null,
      blank.length ? el('small', '', `Not filled by the query: ${blank.join(', ')}. What you type there stays with its row, new rows start empty`) : null));

      out.push(el('section', 'after', el('h2', '', 'When it runs again'), ...Object.entries(MODES).map(([k, [t, d]]) => {
        const b = btn(t, 'opt', () => { f.mode = k; modeSet = true; draw(); }); b.ariaPressed = String(f.mode === k); b.append(el('small', '', d)); return b;
      }), f.mode === 'key' && mapped.length ? field('Key column', pick(mapped.map(h => [h, h]), f.keys[0], v => { f.keys = [v]; draw(); })) : null));
      const bad = !used.length ? 'Choose at least one column to load.' : twice ? `Two query columns go into “${twice}”. Change one of them.`
        : f.mode === 'key' && !mapped.length ? '“Replace the same period” needs a key column that is already in the table.' : null;
      const go = again => async e => { e.target.disabled = true; try { await save(again); } catch (x) { fail = { title: x.message }; draw(); } };
      const a = btn('Save and run', 'btn main', go(true)), b = btn('Save only', 'btn', go(false)); a.disabled = b.disabled = !!bad;
      out.push(el('div', 'after', bad && el('small', 'warn', bad), el('div', 'acts', a, b)));
      fills.forEach(fill => fill());
      return out;
    }

    page.hidden = false; draw();
    page.querySelector('select, button')?.focus();
  }

  return { show, look, writing, edit, periodize, isRunning: () => running };
})();
