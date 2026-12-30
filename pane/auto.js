/* The tabs "Auto tables" (Excel tables) and "Auto ranges" (cells in the user's own layout, see ranges.js): both linked to queries, with one shared data period. Uses helpers from app.js. */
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
  const state = new Map();             // job key -> {busy}, {note}, {error} or {stop}: why an auto range has no place for something
  const goTab = name => tab(name);  // in app.js
  let here = 'data', done = null;      // the tab: 'data' (tables) or 'ranges'. done: what the last run did in each of them
  const of = j => j.kind ? 'ranges' : 'data', WORD = { data: 'table', ranges: 'range' }, many = (n, w) => `${vn(n)} ${w}${n === 1 ? '' : 's'}`;
  const both = jobs => ['data', 'ranges'].map(k => [jobs.filter(j => of(j) === k).length, WORD[k]]).filter(([n]) => n).map(x => many(...x)).join(' and ');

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
  async function show(tab) {
    if (tab) here = tab;
    const mine = ++turn, shows = setup(), { jobs, params } = XL.store(), list = jobs.filter(j => of(j) === here), ranges = here === 'ranges';
    for (const k of ['data', 'ranges']) { const n = jobs.filter(j => of(j) === k).length; $(k + '-count').hidden = !n; $(k + '-count').textContent = n; }
    if ($('data').hidden) return;
    const val = n => params.find(p => p.name === n)?.value;
    const box = [];
    if (list.length && jobs.some(j => uses(j, FROM) || uses(j, TO))) {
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
    if (list.length && others.length) box.push(el('section', 'period', ...others.map(p => paramField(p, v => XL.saveParam(v).then(show)))));

    const rows = [], places = ranges ? await XL.ranges.places(list).catch(() => ({})) : {};
    for (const j of list) {
      const s = state.get(j.key) || {}, place = places[j.key] ?? (j.key in places ? null : j.ref), ask = text => { goTab('chat'); submit(text); };
      const now = await XL.resolveFor(j.sql).catch(e => e);
      const stale = now instanceof Error ? now.message : j.at && now.length && JSON.stringify(now) !== JSON.stringify(j.used) ? 'Not run for this period yet' : null;
      const when = j.at ? `${many(j.rows, j.kind === 'months' ? 'cell' : 'row')}, last run ${new Date(j.at).toLocaleString('en-GB', { hour: '2-digit', minute: '2-digit', day: '2-digit', month: '2-digit' })}${j.by ? ` by ${j.by}` : ''}` : 'Never run';
      const still = b => { b.disabled = !!s.busy; return b; };
      const go = s.busy ? btn('Stop', 'btn', stopRun) : btn('Run', 'btn', () => run([j], seen)); go.disabled = running && !s.busy || halted && running;
      rows.push(el('div', 'item', el('div', 'top', el('b', '', j.name), go),
        ranges ? el('small', '', place ? `${j.kind === 'list' ? 'List' : 'Month table'} in ${place}` : 'The cells of this range are gone. Press Edit to choose them again.') : null,
        s.busy ? el('small', 'going', s.busy) : s.stop ? stopBox(j, s.stop, ask) : s.error ? el('small', 'bad', s.error) : s.note ? el('small', 'warn', s.note) : j.create ? el('small', 'warn', `Table ${j.table} is not in this workbook. Run creates it, or press Edit to use another table.`) : el('small', stale ? 'warn' : '', stale || when),
        el('div', 'acts', j.create || ranges && !place ? null : btn(ranges ? 'Go to range' : 'Open table', 'link', () => (ranges ? XL.ranges.goRange : XL.goTable)(j).catch(e => toast(friendly(e)))),
          still(btn('Edit', 'link', () => edit(j))), btn('Ask about it', 'link', () => ask(`Explain the auto ${WORD[of(j)]} “${j.name}”: what data it loads, for which period, and how it updates`)),
          s.connect ? btn('Connect to Databricks', 'link', () => Dbx.open()) : s.error && btn('Ask Claude to fix it', 'link', () => ask(`Running the auto ${WORD[of(j)]} “${j.name}” failed: ${s.detail || s.error}\nFind the cause and fix it. Ask me before you change what the data means.`)),
          still(btn('Unlink', 'link', () => unlink(j))))));
    }
    if (mine !== turn) return;  // a newer redraw has started
    seen = shows;
    if (!list.length) rows.push(ranges ? empty() : el('div', 'none', el('p', '', 'Link an Excel table to a Databricks query. Every week or month, pick the period and press Run.')));
    $('data').setAttribute('aria-labelledby', 'tab-' + here); $('data-title').textContent = ranges ? 'Auto ranges' : 'Auto tables';
    $('btn-add').textContent = ranges ? 'Add range' : 'Add table'; $('btn-add').hidden = ranges && !list.length;  // then the button below does the same
    $('data-share').textContent = `The setup is saved inside this workbook. Colleagues who have this add-in can open the file and run the ${WORD[here]}s too.`;
    $('auto-top').replaceChildren(...box);
    $('auto-list').replaceChildren(...rows); selected(selection);
    const mixed = new Set(jobs.map(of)).size > 1, other = here === 'data' ? 'ranges' : 'data', was = !running && done?.[other];
    $('run-all').hidden = !running && (jobs.length < 2 || !list.length); $('run-all').disabled = halted && running;
    $('run-all').textContent = running ? (halted ? 'Stopping…' : 'Stop') : mixed ? `Run all ${jobs.length}` : `Run all ${jobs.length} ${WORD[here]}s`;
    $('run-what').hidden = !mixed || $('run-all').hidden || running; $('run-what').textContent = both(jobs);
    for (const r of $('auto-log').querySelectorAll('[data-of]')) r.hidden = r.dataset.of !== here;  // what the other tab did is one line, with the rest of it over there
    $('auto-other').replaceChildren(...(was?.all ? [el('div', 'change', was.ok < was.all ? null : icon('check'), el('div', was.ok < was.all ? 'warn' : '', was.ok < was.all ? `Updated ${was.ok} of ${many(was.all, WORD[other])}` : `Updated ${many(was.all, WORD[other])}`), btn('Show', 'link', () => goTab(other)))] : []));
    $('run-all').onclick = () => running ? stopRun() : run(jobs, seen);
  }

  /* What an auto range could not place, and the way out */
  function stopBox(j, x, ask) {
    const fix = x.fix || {}, acts = [];
    if (fix.add) acts.push(btn(`Ask Claude to add the row${fix.add.length > 1 ? 's' : ''}`, 'btn', () => ask(`The auto range “${j.name}” stopped, because Databricks returns names that have no row in the sheet: ${fix.add.join(', ')}. Add a row for each in the right group, with the same formulas and look, and see that the totals count them. Then run it again.`)));
    else {
      if (fix.heading) acts.push(btn('It is the same column', 'btn', async () => {
        const map = Object.fromEntries(Object.entries(j.map).map(([c, h]) => [c, h === fix.heading ? fix.now : h])); await XL.saveJob({ key: j.key, map }); state.delete(j.key); await show(); run([j]);
      }));
      if (x.fix) acts.push(btn('Ask Claude to fix it', acts.length ? 'link' : 'btn', () => ask(`Running the auto range “${j.name}” stopped: ${x.title}. ${x.text}\nFind the cause and fix it. Ask me before you change what the data means.`)));
    }
    return el('div', 'problem', el('b', '', x.title), el('span', '', x.text), acts.length ? el('div', 'acts', ...acts) : null);
  }
  /* The Auto ranges tab without a range: what it is for, and the way to start */
  function empty() {
    const cells = marks => { const g = el('span', 'cells'); g.ariaHidden = 'true'; for (let i = 0; i < 16; i++) g.append(el('i', marks[i] || '')); return g; };
    const kind = (marks, name, text) => el('div', 'kind', cells(marks), el('div', '', el('b', '', name), el('small', '', text)));
    const now = el('span', 'at'); now.id = 'range-at';
    const add = btn('Set up with Claude', 'btn main', () => start());
    return el('div', 'none', el('p', '', 'Fill cells in your own layout from Databricks. You do not need an Excel table.'),
      kind({ 0: 'a', 1: 'a', 2: 'a', 3: 'b', 4: 'a', 7: 'b', 8: 'a', 11: 'b', 12: 'a', 15: 'b' }, 'Month table', 'A column for each month and a name on each row. Run fills the month you choose.'),
      kind({ 0: 'a', 1: 'a', 2: 'a', 3: 'a', ...Object.fromEntries(Array.from({ length: 8 }, (_, i) => [i + 4, 'b'])) }, 'List', 'Rows below a heading. The list grows and shrinks with the data.'),
      el('section', 'period', el('span', '', 'Select the cells in Excel, then ask Claude to set them up.'), el('div', 'linked', icon('cells'), now), add),
      btn('Moving from a Python script? Attach it in the chat', 'link', () => { goTab('chat'); say('I update this workbook with the Python script that I attach. Move it to auto ranges, and compare a month that is in the sheet already.'); $('attach-file').click(); }));
  }
  const say = text => { input.value = text; sync(); input.focus(); };
  function selected(s) { const at = $('range-at'); if (at) at.textContent = s?.refs?.length ? `Selected: ${s.refs.join(', ')}` : 'Nothing selected yet'; }
  /* Only Claude sets up a range: it reads the cells, writes the query, and compares the two */
  async function start() {
    if (!Dbx.ready()) return Dbx.open();
    if (busy) return toast('Wait for the current request in Chat to finish first');
    await addQuote(); say('Set up these cells as an auto range, so that one click fills them from Databricks. The data I need: ');
  }

  async function unlink(j) {
    const back = await XL.unlink(j); state.delete(j.key);
    if (!running) setTarget($('auto-log'));
    UI.changed({ text: `Unlinked “${j.name}”. The data stays in the ${j.kind ? 'cells' : 'table'}`, undo: back });
    if (!running) setTarget(null);
    show();
  }

  /* Up to 3 queries at a time; the tables are written one after the other. shown: the setup that the user saw when pressing Run */
  async function run(jobs, shown) {
    if (busy) return toast('Wait for the current request in Chat to finish first');
    if (!$('remote').hidden) return toast('This workbook is on Remote Control. Bring the chat back first');
    if (running) return;
    running = true; halted = false; const start = Date.now();
    if (shown) {
      await XL.readSetup().catch(() => {});
      if (setup() !== shown) { running = false; show(); return toast(`Someone else changed the auto ${WORD[here]}s just now. Check them, then run again`); }
    }
    setTarget($('auto-log')); $('auto-log').replaceChildren(); done = null;
    const { params } = XL.store();  // one period for all tables, also when a colleague changes it meanwhile
    const good = [];
    const waiting = [...jobs], lane = async () => {
      for (let j; !halted && (j = waiting.shift());) {
        const job = XL.store().jobs.find(x => x.key === j.key); if (!job) continue;  // unlinked while it was waiting
        state.set(j.key, { busy: 'Waiting for Databricks…' }); show();
        try {
          const r = await call('run', { job, used: await XL.resolveFor(job.sql, params) });
          state.set(j.key, r.written ? {} : { note: r.note || r.reason }); if (r.written) good.push(j);
        } catch (e) { if (!state.get(j.key)?.stop) state.set(j.key, e.info?.stopped ? { note: `Stopped, the ${j.kind ? 'cells were' : 'table was'} left as ${j.kind ? 'they were' : 'it was'}` } : { error: e.message, ...e.info }); }
        show();
      }
    };
    await Promise.all(Array.from({ length: Math.min(3, jobs.length) }, lane));
    const count = k => ({ ok: good.filter(j => of(j) === k).length, all: jobs.filter(j => of(j) === k).length });
    running = false; done = { data: count('data'), ranges: count('ranges') }; setTarget(null); show();
    const said = halted ? 'Stopped' : good.length === jobs.length ? `Updated ${both(good)}` : `Updated ${good.length} of ${new Set(jobs.map(of)).size > 1 ? jobs.length : both(jobs)}`;
    toast(said); if (!halted && Date.now() - start > LONG) tell('The run is done', said);
  }
  const stopRun = () => { halted = true; closeCards(); send({ t: 'stop' }); };
  /* The pane writes the rows of this one now. In the chat, a run by Claude also ends what the last one here said */
  const writing = (key, busy = 'Writing to Excel…') => { if (state.get(key)?.busy) { state.set(key, { busy }); show(); } else state.delete(key); };
  const stopped = (key, stop) => { if (stop) state.set(key, { stop }); };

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
  function differs(got, has, isKey, what = 'table') {
    if (!got.length || !has.length) return null;
    if (XL.wantsNumbers(has)) got = got.map(v => XL.plain(v) ? Number(v) : v);  // the same happens when the rows are loaded
    const num = l => l.every(v => typeof v === 'number'), a = num(got), b = num(has);
    if (a !== b && (a || has.every(v => isNaN(v)) || isKey)) return `The ${what} has ${b ? 'numbers' : 'text'} here (${has[0]}), the query returns ${a ? 'numbers' : 'text'} (${got[0]}).` + (isKey ? ' Old rows of the same period will not be found, so rows can be duplicated.' : '');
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
    if (job && !(job = XL.store().jobs.find(j => j.key === job.key))) { show(); return toast(`Someone else unlinked this auto ${WORD[here]}`); }
    const f = { key: null, name: '', sql: '', map: null, mode: 'key', keys: [], ...job }, R = !!job?.kind;  // R: an auto range
    f.table = (job && XL.tableOf(tables, job) || tables.find(t => t.selected) || tables[0])?.name;
    let fills = [];  // parts of the screen that wait for the example values
    let sample = null, note = null, fail = null, modeSet = false, showSpare = false, held = {}, kept = new Map(), guessed = new Set();  // held: what the Excel table contains now
    const extra = Object.fromEntries(XL.store().params.map(p => [p.name, p])), given = { ...extra };
    let sees = null, off = null;  // for an auto range: what stands in its cells, or why they cannot be used
    let before = job && JSON.stringify(XL.setupOf(job));  // to see whether a colleague changes it meanwhile
    const page = $('form');
    const close = () => { send({ t: 'stop_check' }); page.hidden = true; $('btn-add').focus(); };
    const table = () => R ? { name: f.name, headers: sees?.headers || [] } : tables.find(t => t.name === f.table);
    const TIME = /tháng|thang|month|kỳ|period|week|tuần/i;
    const guessKey = () => { const h = Object.values(f.map).filter(x => x && x !== NEW); return h.find(x => TIME.test(x)) || h.find(x => /ngày|ngay|date/i.test(x)) || h[0]; };

    /* The user may have changed the table while this screen was open */
    async function refresh() {
      if (R) { await see(); if (off) throw new Error(off); return; }
      tables = await XL.listTables();
      if (!table()) throw new Error('This table is no longer in the workbook. Choose another one');
    }
    /* An auto range: its cells as they are now */
    async function see() {
      off = null;
      try {
        if (f.kind === 'list') { sees = await XL.ranges.headings(f.ref); held = sees.held; return; }
        sees = await XL.ranges.look({ ref: f.ref, year: f.year, head: f.head, names: f.names });
        f.head ??= sees.head; f.names ??= [XL.colName(sees.left)];
        if (!sees.first) off = sees.bare ? null : sees.head ? 'There is no column with names before the first month.' : 'No row in these cells holds months, such as 2026-11 or Nov-26.';
      } catch (e) { sees = null; off = friendly(e); }
    }
    const setting = () => ({ name: f.name.trim() || job.name, sql: f.sql, kind: f.kind, ref: f.ref, ...(f.kind === 'list' ? { map: f.map } : { cols: f.cols, head: f.head, names: f.names, year: f.year, roll: f.roll }) });
    const rowsOf = got => ({ columns: got.columns, kinds: got.kinds, data: got.rows || [], used: got.used });
    /* A month table: has every name that the query returns a row? */
    async function verify() {
      const mine = sample; mine.fits = null;
      try { const { c } = await XL.ranges.fit(setting(), rowsOf(mine)); mine.fits = { good: c.keys.length ? `All ${many(c.keys.length, 'name')} ${c.keys.length === 1 ? 'has' : 'have'} a row in the sheet`.replace('All 1 name', 'The name') : '' }; } catch (e) { mine.fits = { bad: friendly(e).replace(/ Nothing was written\.| *Without a row the total would be too low, so nothing was written\./g, '') }; }
      if (sample === mine && !page.hidden) fills.forEach(fill => fill());
    }
    async function check() {
      await refresh();
      const names = XL.paramNames(f.sql);
      for (const n of names) if (!extra[n]) extra[n] = { name: n, type: [FROM, TO].includes(n) ? 'date' : 'text', value: n === FROM ? 'prev_month_start' : n === TO ? 'prev_month_end' : '' };
      const empty = names.find(n => String(extra[n].value ?? '').replace(/^cell:/, '') === '');
      if (empty) throw new Error(`Parameter “${empty}” has no value. Fill it in below the query`);
      const mine = names.filter(n => extra[n] !== given[n]);  // the others can have been changed by a colleague meanwhile
      if (mine.length) await XL.saveParam(...mine.map(n => given[n] = extra[n]));
      const params = await XL.resolveFor(f.sql), [got, now] = await Promise.all([call('columns', { sql: f.sql, params }), R ? held : XL.tableSample(f.table)]);
      const twice = got.columns.find((c, i) => got.columns.indexOf(c) !== i);
      if (twice) throw Object.assign(new Error(), { info: { title: `Two columns are both named “${twice}”`, text: `Give one of them another name, for example: b.${twice} AS ${twice}_2` } });
      got.used = params;
      if (f.kind === 'months') {
        const c = f.cols = { ...f.cols }, T = got.columns.filter((_, i) => got.kinds[i] !== 'number'), taken = () => Object.values(c), free = list => list.find(x => !taken().includes(x));
        for (const k of Object.keys(c)) if (!got.columns.includes(c[k])) delete c[k];
        c.month ??= free(got.columns.filter((x, i) => got.kinds[i].startsWith('date') || TIME.test(x))); c.value ??= free(got.columns.filter((_, i) => got.kinds[i] === 'number').reverse()); c.name ??= free(T.reverse());
        sample = got; examples(got, params); return;
      }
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
      try { mine.rows = await call('examples', { sql: f.sql, params, ...(f.kind === 'months' ? { many: true } : {}) }); } catch (e) { mine.rows = []; mine.error = e.info; }
      if (sample !== mine) return;
      page.dataset.examples = 'ready';
      if (mine.error?.stopped || page.hidden) return;
      if (mine.error) { fail = mine.error; draw(); } else { fills.forEach(fill => fill()); if (f.kind === 'months') verify(); }
    }
    async function save(andRun) {
      await refresh();
      const lost = f.kind !== 'months' && Object.values(f.map).find(h => h && h !== NEW && !table().headers.includes(h));
      if (lost) { sample = null; throw new Error(`The ${R ? 'list' : 'table'} no longer has the column “${lost}”. Check the query again to match the columns`); }
      await XL.readSetup();
      const now = job && XL.store().jobs.find(j => j.key === job.key), text = now && JSON.stringify(XL.setupOf(now));
      if (text !== before) { before = text; throw new Error(`Someone else changed this auto ${WORD[here]} while this screen was open. Close the screen to keep that version, or save again to replace it with yours`); }
      if (R) {
        const d = setting(), { f: fit, c } = await XL.ranges.fit(d, rowsOf(sample)), j = await XL.ranges.saveRange({ ...d, old: now || job }, fit, c);
        return saved(j);
      }
      const add = sample.columns.filter(c => f.map[c] === NEW), taken = new Set(table().headers.map(h => h.toLowerCase()));
      const names = add.map(c => { let n = c; for (let i = 2; taken.has(n.toLowerCase()); i++) n = `${c} ${i}`; taken.add(n.toLowerCase()); return n; });
      if (add.length) await XL.addColumns(f.table, names);
      add.forEach((c, i) => { f.map[c] = names[i]; });  // not before: when there is no room for them, the user makes room and saves again
      const j = await XL.saveJob({ ...XL.setupOf(f), create: false, key: f.key || XL.newKey(), name: f.name.trim() || f.table });
      saved(j);
      function saved(j) { close(); state.delete(j.key); show(); if (andRun) run([j]); else toast('Saved in this workbook. Press Ctrl+S to keep it'); }
    }

    function draw() {
      const kids = [el('div', 'data-head', el('h1', '', job ? `Edit auto ${WORD[of(job)]}` : 'Add auto table'), (() => { const b = btn('', 'icon', close); b.ariaLabel = 'Close'; b.append(icon('x')); return b; })())];
      if (!R && !tables.length) {
        kids.push(el('p', 'none', 'This workbook has no Excel tables yet. Select your data, press Ctrl+T to make a table, then open this screen again.'));
        page.replaceChildren(...kids); return;
      }
      if (!R) kids.push(field('Excel table', pick(tables.map(t => [t.name, `${t.name} (${t.sheet})`]), f.table, v => { f.table = v; f.map = sample = fail = null; draw(); })));
      const name = el('input'); name.value = f.name; name.placeholder = R ? job.name : table().name; name.oninput = () => { f.name = name.value; };
      kids.push(field('Name', name));
      if (R) kids.push(...cellsOf());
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
      kids.push(field('Databricks query', el('div', 'sqlbox', el('div', 'sqlin', paint, sql))), hint, R ? null : btn('No query yet? Ask Claude to write it', 'link', () => {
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
    /* An auto range: where it is and how it is laid out */
    function cellsOf() {
      const again = o => async () => { Object.assign(f, o()); sample = fail = null; await see(); draw(); }, moved = ref => again(() => ({ ref, head: undefined, names: undefined }))();
      const at = el('input'); at.value = f.ref; at.spellcheck = false; at.onchange = () => moved(at.value.trim());
      const out = [el('div', 'field', el('span', '', 'Where'), el('div', 'addrow', at, btn('Use selection', 'btn', async () => { const s = await XL.selection(); s.refs.length === 1 ? moved(s.refs[0]) : toast('Select one range of cells first'); })))]; at.ariaLabel = 'Where';
      out.push(el('section', '', ...[['months', 'Month table', 'Fills the column of the month you run'], ['list', 'List', 'Old rows make way for the new ones']].map(([k, t, d]) => { const b = btn(t, 'opt', () => k !== f.kind && again(() => ({ kind: k, map: null, cols: {}, head: undefined, names: undefined }))()); b.ariaPressed = String(f.kind === k); b.append(el('small', '', d)); return b; })));
      if (off) out.push(el('small', 'warn', off));
      if (!sees || f.kind === 'list') return out;
      const heads = sees.rows.filter(r => r.months), col = i => XL.colName(sees.left + i), first = sees.first ?? 1, names = [];
      for (let i = 0; i < first; i++) names.push([col(i), `Column ${col(i)}`]);
      for (let i = 0; i < first; i++) for (let k = i + 1; k < first; k++) names.push([`${col(i)},${col(k)}`, `Group in ${col(i)}, name in ${col(k)}`]);
      if (heads.length) out.push(el('div', 'two', field('Months are in', pick(heads.map(r => [r.row, `Row ${r.row}`]), f.head, v => again(() => ({ head: +v }))())), field('Names are in', pick(names, f.names.join(','), v => again(() => ({ names: v.split(',') }))()))));
      if (sees.bare || f.year) { const y = el('input'); y.type = 'number'; y.value = f.year ?? ''; y.placeholder = '2026'; y.onchange = again(() => ({ year: +y.value || undefined })); out.push(field('The headings have no year. They are months of', y)); }
      if (f.names.length === 1 && f.cols?.group && sees.twice.length) out.push(el('small', 'aside', `${sees.twice.slice(0, 2).map(x => `“${x}”`).join(' and ')} come${sees.twice.length === 1 ? 's' : ''} more than once, so the group above ${sees.twice.length === 1 ? 'it' : 'them'} counts too.`));
      out.push(field('When a new month has no column', pick([['', 'Ask me, then add a column'], ['roll', 'Move the headings, drop the oldest month']], f.roll ? 'roll' : '', v => { f.roll = !!v; if (sample?.rows) verify(); })));
      return out;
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

    const askFix = what => { close(); tab('chat'); submit(`Fix this Databricks query, then link it to ${R ? `the cells ${f.ref} as the auto range “${job.name}”` : `the Excel table ${table().name} as an auto table`}. ${what}\n\`\`\`sql\n${f.sql}\n\`\`\``); };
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

    /* A month table: which query column holds the months, the names and the numbers */
    function roles() {
      const cols = sample.columns, good = el('small', 'good'), bad = el('small', 'warn'), wait = el('small', '', 'Loading the rows, to see that each name has a row in the sheet…'); fills = [];
      const line = ([k, name, none]) => {
        const eg = el('small'); fills.push(() => { const i = cols.indexOf(f.cols[k]), v = (sample.rows || []).map(r => r[i]).find(v => v !== '' && v != null); eg.textContent = i < 0 ? '' : !sample.rows ? 'Loading an example…' : v === undefined ? '' : `e.g. ${shown(v, sample.kinds[i])}`; });
        return el('div', 'map', el('span', '', name, eg), pick([...(none ? [['', none]] : []), ...cols.map(c => [c, c])], f.cols[k] || '', v => { if (v) f.cols[k] = v; else delete f.cols[k]; draw(); if (sample.rows) verify(); }));
      };
      const list = [['month', 'Month'], ['group', 'Group', 'None'], ['name', 'Name'], ['value', 'Value']], used = Object.values(f.cols), twice = used.find((c, i) => used.indexOf(c) !== i), miss = list.find(([k, , none]) => !none && !f.cols[k]);
      const stop = miss ? `Choose the column with the ${miss[1].toLowerCase()}.` : twice ? `“${twice}” is chosen twice. Change one of them.` : null, a = btn('Save and run', 'btn main', go(true)), b = btn('Save only', 'btn', go(false));
      fills.push(() => { const x = sample.fits; wait.hidden = !!sample.rows || !!stop; good.hidden = !x?.good || !!stop; good.replaceChildren(icon('check'), x?.good || ''); bad.hidden = !(stop || x?.bad || sample.rows && !sample.rows.length); bad.textContent = stop || x?.bad || 'The query works but has no rows for this period.'; a.disabled = b.disabled = !!stop || !!x?.bad; });
      const out = [el('section', 'after', el('h2', '', 'What the query columns are'), ...list.map(line), wait, good, bad), el('div', 'after', el('div', 'acts', a, b))];
      fills.forEach(fill => fill()); return out;
    }
    const go = again => async e => { e.target.disabled = true; try { await save(again); } catch (x) { fail = { title: x.message }; draw(); } };

    /* Which query column fills which table column, and everything that does not fit */
    function matching() {
      if (f.kind === 'months') return roles();
      const headers = table().headers, cols = sample.columns, out = [], what = R ? 'list' : 'table';
      const spare = cols.filter(c => !f.map[c] && !kept.has(c)), used = Object.values(f.map).filter(Boolean), mapped = used.filter(h => h !== NEW);
      const twice = mapped.find((h, i) => mapped.indexOf(h) !== i);
      fills = [];
      const idle = headers.filter(h => !mapped.includes(h)), calc = idle.filter(h => held[h]?.formula), blank = idle.filter(h => !held[h]?.formula);
      const set = (list, v) => { list.forEach((c, i) => { f.map[c] = typeof v === 'function' ? v(i) : v; guessed.delete(c); }); if (!f.keys.every(k => Object.values(f.map).includes(k))) f.keys = [guessKey()].filter(Boolean); draw(); };
      const addAll = btn(`Add ${spare.length > 1 ? `these ${spare.length} columns` : 'it'} to the table`, 'btn', () => set(spare, NEW));

      const many = used.length && spare.length > 3;  // long lists stay folded
      const tell = [];
      if (!used.length) tell.push(el('div', 'problem', el('b', '', `No column name in the query matches the ${what}`), el('span', '', `The ${what} has: ${headers.join(', ')}. Choose the columns below, or:`),
        el('div', 'acts', btn('Match in the same order', 'btn', () => { const free = headers.filter(h => !held[h]?.formula); set(cols, i => free[i] || null); }), ...(R ? [] : [addAll]))));
      else if (spare.length) tell.push(el('div', 'hint', el('span', '', many ? `${spare.length} query columns are not in the ${what}, so they are not loaded.` : `Not in the ${what}, so not loaded: ${spare.join(', ')}. Choose a column below if it has another name there.`), ...(R ? [] : [addAll])));
      else if (!guessed.size && !kept.size) tell.push(el('small', 'good', icon('check'), `All ${cols.length} query columns have a place in the ${what}`));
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
          warn.textContent = old ? differs(got, old.values, !R && f.mode === 'key' && f.keys[0] === h, what) || (old.formula ? `“${h}” has a formula. Loading data here replaces it.` : '') : '';
          warn.hidden = !warn.textContent;
        });
        return el('div', 'map', el('span', '', c, eg), pick([['', 'Do not load'], ...headers.map(x => [x, x, held[x]?.formula ? 'formula' : '']), ...(R ? [] : [[NEW, 'Add as a new column']])], h || '', v => set([c], v || null)), warn);
      };
      const fold = many ? el('details', 'fold', el('summary', '', `Choose from the ${spare.length} other columns`), ...spare.map(line)) : null;
      if (fold) { fold.open = showSpare; fold.ontoggle = () => { showSpare = fold.open; }; }
      out.push(el('section', 'after', el('h2', '', 'Which column goes where'), ...tell, ...cols.filter(c => !many || !spare.includes(c)).map(line), fold,
      calc.length ? el('small', '', `Formulas are kept and copied down: ${calc.join(', ')}`) : null,
      blank.length ? el('small', '', `Not filled by the query: ${blank.join(', ')}. What you type there stays with its row, new rows start empty`) : null));

      if (!R) out.push(el('section', 'after', el('h2', '', 'When it runs again'), ...Object.entries(MODES).map(([k, [t, d]]) => {
        const b = btn(t, 'opt', () => { f.mode = k; modeSet = true; draw(); }); b.ariaPressed = String(f.mode === k); b.append(el('small', '', d)); return b;
      }), f.mode === 'key' && mapped.length ? field('Key column', pick(mapped.map(h => [h, h]), f.keys[0], v => { f.keys = [v]; draw(); })) : null));
      const bad = !used.length ? 'Choose at least one column to load.' : twice ? `Two query columns go into “${twice}”. Change one of them.`
        : !R && f.mode === 'key' && !mapped.length ? '“Replace the same period” needs a key column that is already in the table.' : null;
      const a = btn('Save and run', 'btn main', go(true)), b = btn('Save only', 'btn', go(false)); a.disabled = b.disabled = !!bad;
      out.push(el('div', 'after', bad && el('small', 'warn', bad), el('div', 'acts', a, b)));
      fills.forEach(fill => fill());
      return out;
    }

    if (R) {
      f.ref = (await XL.ranges.places([job]).catch(() => ({})))[job.key] || job.ref;
      if (f.kind === 'months') { const [, row] = f.ref.match(/![$]?[A-Z]+[$]?(\d+)/i) || [], left = f.ref.match(/!([A-Z]+)/i)?.[1]; f.head = +row; f.names = job.labels.map(i => XL.colName([...left.toUpperCase()].reduce((a, ch) => a * 26 + ch.charCodeAt(0) - 64, 0) - 1 + i)); }
      await see();
    }
    page.hidden = false; draw();
    page.querySelector('select, button')?.focus();
  }

  return { show, look, writing, stopped, selected, start, edit, periodize, isRunning: () => running };
})();
