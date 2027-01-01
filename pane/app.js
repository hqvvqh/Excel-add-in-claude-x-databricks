/* Pane UI: chat, approvals, data tab, setup. Everything that touches the workbook is in excel.js (XL). */
const $ = id => document.getElementById(id);
const el = (tag, cls, ...kids) => { const e = document.createElement(tag); if (cls) e.className = cls; e.append(...kids.filter(k => k != null)); return e; };
const icon = n => { const s = document.createElementNS('http://www.w3.org/2000/svg', 'svg'); s.innerHTML = `<use href="#i-${n}"/>`; return s; };
const btn = (label, cls, fn) => { const b = el('button', cls, label); b.type = 'button'; b.onclick = fn; return b; };
const vn = n => Number(n).toLocaleString('en-GB');

let ws, busy = false, session = null, selection = null, last = null, allowTurn = false, viaRemote = 0, ready = null;  // null: not known yet
const cards = new Set(), closeCards = () => { UI.halts++; for (const c of [...cards]) c(); };  // open approval / question cards; closed when the user stops

function toast(text) { const t = $('toast'); t.textContent = text; t.style.bottom = $('data').hidden ? '' : '16px'; t.classList.add('on'); clearTimeout(t.timer); t.timer = setTimeout(() => t.classList.remove('on'), 2600); }
const send = m => { if (ws?.readyState !== 1) return false; ws.send(JSON.stringify(m)); return true; };

/* ---------- connection ---------- */
function connect() {
  ws = new WebSocket(`${location.origin.replace('http', 'ws')}/ws?token=${document.querySelector('meta[name=token]').content}`);
  let opened = false;
  ws.onopen = () => { opened = true; $('offline').hidden = true; tellFile(); send({ t: 'status' }); if (session) send({ t: 'resume', session }); Update.hello(); };
  ws.onmessage = e => { const m = JSON.parse(e.data); on[m.t]?.(m); };
  ws.onclose = () => {
    $('offline').hidden = Update.running();
    putBack(Shelf.lost());
    if (busy) finish();
    for (const [, bad] of calls.values()) bad(new Error('The assistant was disconnected'));
    calls.clear();
    // After a restart the server has a new token, which only a reload can pick up
    setTimeout(async () => {
      if (opened) return connect();
      try { await fetch('/', { cache: 'no-store' }); location.reload(); } catch { connect(); }
    }, 2000);
  };
}

/* The name of this workbook, by which Claude in another workbook can ask for its cells */
let bookName = '';
const tellFile = () => XL.file().then(name => { bookName = name; send({ t: 'file', name }); }, () => {});

const calls = new Map(); let lastCall = 0;
const call = (op, data) => new Promise((ok, bad) => { calls.set(++lastCall, [ok, bad]); if (!send({ t: 'call', rid: lastCall, op, ...data })) bad(new Error('The assistant is not running')); });

/* ---------- messages from the server ---------- */
const on = {
  status: m => showSetup(m),
  databricks: m => Dbx.set(m),
  files: m => Files.set(m.files),
  block: m => { if (m.kind === 'text') newReply(); else if (!running()) working(m.kind === 'tool_use' ? 'Preparing the next step' : 'Thinking'); },  // a long query or many cells take a while to write
  waits: m => working({ start: 'Starting Claude', busy: 'Claude is busy. Trying again', offline: 'Claude cannot be reached. Trying again' }[m.why] || 'Thinking'),
  text: m => addText(m.text),
  tool: m => addStep(m),
  tool_end: m => {
    const li = stepItems.get(m.id); if (li) endStep(li, m.error, Shelf.holds(m.id) ? 'in the background' : Date.now() - li.from >= BRIEF ? minutes(Date.now() - li.from) : '');
    const other = running(); other ? working(other.label, other.from) : working('Thinking');
  },
  error: m => { working(null); showError(m.text); },
  read: m => {
    for (const x of Shelf.read(m.ids)) { closeSteps(); reply = null; allowTurn = false; last = x; mine(x); working('Thinking'); }
  },
  back: m => putBack(Shelf.back(m.ids)),
  next: () => { planned = false; closeSteps(); reply = null; Shelf.end(); working('Thinking'); },  // one answer is complete, and the message that waited gets its own
  done: m => { session = m.session || session; Shelf.waits() ? on.next() : finish(); },  // waits: sent just now, so it starts a new answer
  background: m => {
    for (const e of m.ended || []) { const li = stepItems.get(e.tool); if (li) endStep(li, e.state === 'failed', `${{ completed: 'done', failed: 'failed' }[e.state] || 'stopped'} after ${minutes(Date.now() - e.start)}`); }
    Shelf.work(m.items);
    if (!busy && !Shelf.running() && (m.ended || []).every(e => e.state === 'stopped')) { kept = null; Shelf.end(); Accounts.after(); sync(); }  // stopped by the user: Claude does not go on
  },
  /* What ran in the background is done, and Claude goes on by itself with the same request. busy: a message was sent at this moment, and joins */
  goes_on: () => { if (busy) return; busy = true; stopping = false; ({ allowTurn, planned } = kept || { allowTurn: false, planned: false }); kept = reply = null; raw = ''; sync(); working('Thinking'); },
  tasks: m => Shelf.tasks(m.items),
  excel: async m => {
    let value;
    viaRemote += !!m.remote;  // approved in the Remote Control window or on the phone, so no second card here
    const work = () => XL.run(m.op, m.args);
    try { value = { ok: true, value: await (m.other ? XL.kit.inTurn(work) : work()) }; } catch (e) { value = { ok: false, error: friendly(e) }; }
    viaRemote -= !!m.remote;
    send({ t: 'answer', id: m.id, value });
  },
  question: async m => { if (!running()) working('Waiting for your answer'); send({ t: 'answer', id: m.id, value: await askQuestions(m.questions) }); },
  history: m => showHistory(m.items),
  transcript: m => { for (const x of m.messages) x.role === 'user' ? addMine(x.text, [], x.files) : (newReply(), addText(x.text), reply = null); toBottom(true); },
  reply: m => { const c = calls.get(m.rid); calls.delete(m.rid); m.error ? c?.[1](Object.assign(new Error([m.error.title, m.error.text].filter(Boolean).join('. ')), { info: m.error })) : c?.[0](m.value); },
};

function friendly(e) {
  const c = e.code || '', t = e.message || String(e);
  if (e.stop) return t;  // already in plain words, see ranges.js
  if (/AccessDenied|protect/i.test(c + t)) return 'The sheet is protected. Unprotect it and try again.';
  if (/InactiveWorkbook/.test(c)) return 'Another workbook is in front. Click a cell in this one, then try again.';
  if (/ItemNotFound/.test(c)) return 'Not found: check the sheet, table or chart name.';
  if (/InsertDeleteConflict/.test(c)) return 'There is no room: another table or merged cells are in the way. Move them, or insert empty rows, then try again.';
  return t;
}
function plain(t) {
  if (/usage limit|rate.?limit|limit reached/i.test(t)) return 'Your Claude account has reached its usage limit for now. Try again later.';
  if (/log ?in|authenticat|unauthori[sz]ed|401/i.test(t)) return 'Your sign-in has expired. Sign in again, then retry.';
  if (/INSUFFICIENT_PERMISSIONS|PERMISSION_DENIED/i.test(t)) return 'Your Databricks account does not have access to this data.';
  if (/ENOTFOUND|getaddrinfo|network|timed? ?out|Max retries/i.test(t)) return 'No connection. Check your internet or VPN, then try again.';
  return t;
}

/* ---------- chat log ---------- */
const log = $('log');
let reply = null, raw = '', steps = null;
const stepItems = new Map();
const nearBottom = () => log.scrollHeight - log.scrollTop - log.clientHeight < 90;
const toBottom = force => { if (force || nearBottom()) log.scrollTop = log.scrollHeight; };
let target = null;  // where cards and results go while the auto tab runs
const setTarget = t => { target = t; };
function put(node) {
  if (target) { target.append(node); node.scrollIntoView({ block: 'nearest' }); return node; }
  $('empty').hidden = true; const stick = nearBottom(); log.append(node); if (stick) toBottom(true); return node;
}
function addMine(text, quotes = [], files = []) {
  const said = Paths.show(text);
  put(el('div', 'me', Attach.sent(files), ...quotes.map((q, i) => el('div', 'pair', place(q, i), q.ask ? el('div', '', ...Paths.show(q.ask)) : null)), ...quotes.length && text ? [el('div', '', ...said)] : said));
}
const mine = m => addMine(m.skill ? `/${m.skill.label} ${m.text}`.trim() : m.text, m.quotes, m.files);

function newReply() { closeSteps(); reply = put(el('div', 'reply')); raw = ''; }
function addText(t) {
  if (!reply) newReply();
  raw += t;
  const target = reply, source = raw;
  cancelAnimationFrame(target.frame);  // of this answer only: the one before it may still wait for its turn
  target.frame = requestAnimationFrame(() => { const stick = nearBottom(); draw(target, source); if (stick) toBottom(true); });
}
/* Only the parts that changed are drawn again. A click on a finished part counts, also while the rest is still coming in */
function draw(target, source) {
  const next = el('div'); next.innerHTML = markdown(source);
  const parts = [...next.children];
  parts.forEach((p, i) => { const old = target.children[i]; p.source = p.outerHTML; if (!old) target.append(p); else if (old.source !== p.source) old.replaceWith(p); });
  while (target.children.length > parts.length) target.lastChild.remove();
}

const RANGE = /^(?!'?\[)(?:(?:'[^'!]+'|[^\s'!`]+)!)?\$?[A-Z]{1,3}\$?\d{1,7}(?::\$?[A-Z]{1,3}\$?\d{1,7})?$/;
const esc = s => s.replace(/[&<>"]/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' }[c]));
function inline(s) {
  const codes = [];  // out of the way first, so that bold text can hold them
  return esc(s).replace(/`([^`]+)`/g, (_, code) => `\0${codes.push(RANGE.test(code) ? `<button type="button" class="ref" data-ref="${code}">${code}</button>` : `<code>${code}</code>`) - 1}\0`)
    .replace(/\*\*(.+?)\*\*/g, '<b>$1</b>').replace(/(^|[\s(])\*([^*\s][^*]*)\*/g, '$1<i>$2</i>').replace(/\[([^\]]+)\]\([^)]*\)/g, '$1')
    .replace(/([(“]?)\0(\d+)\0([)”.,;:]*)/g, (_, open, i, close) => (codes[i][1] === 'b' && open + close ? `<span class="keep">${open}${codes[i]}${close}</span>` : open + codes[i] + close));  // a bracket stays on the line of its cell
}
function markdown(src) {
  const lines = src.split('\n'), out = [];
  const numeric = c => /^[-−–+(]?[$€£¥₫]?[\d.,]+\s?(%|tỷ|triệu|tr|bn|mn|đ|₫|VND|pp)?\)?$/i.test(c.replace(/\*/g, '').trim());
  for (let i = 0; i < lines.length;) {
    const l = lines[i];
    if (!l.trim()) { i++; continue; }
    if (l.startsWith('```')) {
      const code = []; i++;
      while (i < lines.length && !lines[i].startsWith('```')) code.push(lines[i++]);
      const copy = i < lines.length ? '<button type="button" class="icon copy" title="Copy" aria-label="Copy"><svg><use href="#i-copy"/></svg></button>' : '';  // once the code is complete
      i++; out.push(`<div class="codebox">${copy}<pre><code>${esc(code.join('\n'))}</code></pre></div>`); continue;
    }
    if (/^#{1,6} /.test(l)) { out.push(`<h3>${inline(l.replace(/^#+ /, ''))}</h3>`); i++; continue; }
    if (l.trim().startsWith('|') && /^\s*\|[\s:|-]+\|?\s*$/.test(lines[i + 1] || '')) {
      const row = x => x.trim().replace(/^\||\|$/g, '').split('|').map(c => c.trim());
      const head = row(l), body = []; i += 2;
      while (i < lines.length && lines[i].trim().startsWith('|')) body.push(row(lines[i++]));
      const num = head.map((_, k) => body.length > 0 && body.every(r => !r[k] || numeric(r[k])));
      const tr = (r, t) => `<tr>${r.map((c, k) => `<${t}${num[k] ? ' class="n"' : ''}>${inline(c)}</${t}>`).join('')}</tr>`;
      out.push(`<div class="scroll"><table><thead>${tr(head, 'th')}</thead><tbody>${body.map(r => tr(r, 'td')).join('')}</tbody></table></div>`); continue;
    }
    const kind = /^\s*[-*] /.test(l) ? 'ul' : /^\s*\d+[.)] /.test(l) ? 'ol' : null;
    if (kind) {
      const items = [], start = parseInt(l) || 1;
      while (i < lines.length && lines[i].trim() && (/^\s*([-*]|\d+[.)]) /.test(lines[i]) || /^\s+\S/.test(lines[i]))) {
        if (/^\s*([-*]|\d+[.)]) /.test(lines[i])) items.push(inline(lines[i].replace(/^\s*([-*]|\d+[.)]) /, '')));
        else items[items.length - 1] += '<br>' + inline(lines[i].trim());
        i++;
      }
      out.push(`<${kind}${kind === 'ol' ? ` start="${start}"` : ''}>${items.map(x => `<li>${x}</li>`).join('')}</${kind}>`); continue;
    }
    const para = [];
    while (i < lines.length && lines[i].trim() && !/^(```|#{1,6} |\s*[-*] |\s*\d+[.)] |\s*\|)/.test(lines[i])) para.push(lines[i++]);
    if (!para.length) para.push(lines[i++]);
    out.push(`<p>${para.map(inline).join('<br>')}</p>`);
  }
  return out.join('');
}
document.addEventListener('click', e => {
  const r = e.target.closest?.('[data-ref]');
  if (r) XL.go(r.dataset.ref).catch(e => toast(e.code ? 'This range is not in the workbook' : e.message));
  const copy = e.target.closest?.('.copy');
  if (copy) navigator.clipboard.writeText(copy.nextElementSibling.textContent).then(() => {
    copy.replaceChildren(icon('check')); setTimeout(() => copy.replaceChildren(icon('copy')), 1500);
  }, () => toast('Could not copy. Select the text and press Ctrl+C.'));
});
const refLink = ref => { const b = el('button', 'ref', ref); b.type = 'button'; b.dataset.ref = ref; return b; };

/* ---------- progress in plain words ---------- */
const where = i => (i.workbook ? `${i.workbook}, ` : '') + (i.sheet ? `${i.sheet}, ` : '') + (i.range || i.cell || '');
const LABEL = {
  excel_overview: i => `Looking through ${i.workbook || 'the workbook'}`, excel_read: i => `Reading ${where(i)}`, excel_search: i => `Searching for “${i.text}”${i.workbook ? ` in ${i.workbook}` : ''}`, excel_copy_from: i => `Copying ${where(i)}`, excel_copy_sheets: i => `${i.sheets?.length ? `Copying ${i.sheets.length > 1 ? `${i.sheets.length} sheets` : `sheet ${i.sheets[0]}`} from` : 'Looking through'} ${String(i.workbook).split(/[\\/]/).pop()}`,
  excel_write: i => `Writing to ${where(i)}`, excel_format: i => `Formatting ${where(i)}`,
  excel_chart: i => i.delete ? `Deleting chart ${i.name}` : `Drawing chart ${i.title || i.name}`, excel_look: () => 'Checking how it looks',
  auto_tables_list: () => 'Reading the auto tables and ranges', auto_table_save: i => `Setting up auto table “${i.name}”`, auto_range_save: i => `Setting up ${(i.ranges || []).map(r => `“${r.name}”`).join(', ') || 'auto ranges'}`,
  auto_tables_run: i => i.names?.length ? `Running ${i.names.join(', ')}` : 'Running all auto tables and ranges', auto_table_remove: i => `Unlinking “${i.name}”`,
  excel_sheet: i => ({ add: `Adding sheet “${i.new_name}”`, copy: `Copying sheet ${i.sheet || ''}`, delete: `Deleting sheet ${i.sheet || ''}` }[i.action] || `Changing sheet ${i.sheet || ''}`),
  excel_rows_columns: i => ({ insert: `Inserting at ${where(i)}`, delete: `Deleting ${where(i)}`, freeze: 'Freezing panes', unfreeze: 'Unfreezing panes' }[i.action] || `Arranging ${where(i)}`),
  excel_cells: i => ({ clear: `Clearing ${where(i)}`, copy: `Copying ${where(i)}`, move: `Moving ${where(i)}`, replace: `Replacing “${i.find}”`, remove_duplicates: 'Removing duplicate rows', link: 'Adding a link', unlink: 'Removing links' }[i.action] || `Changing cells ${where(i)}`),
  excel_sort: () => 'Sorting', excel_filter: () => 'Filtering', excel_conditional_format: () => 'Colour rules', excel_validation: () => 'Setting what may be typed', excel_table: i => `Table ${i.new_name || i.table || ''}`, excel_name: i => `Name ${i.name}`,
  excel_calculate: i => i.formulas?.length > 1 ? `Calculating ${i.formulas.length} results` : 'Calculating', excel_trace: i => i.direction === 'used_by' ? `Looking what uses ${where(i)}` : `Following where ${where(i)} comes from`,
  excel_check: i => `Checking ${i.sheets?.length ? i.sheets.join(', ') : i.workbook || 'the workbook'}`, excel_compare: i => `Comparing ${[i.left, i.right].map(s => s?.workbook || s?.table || s?.sheet || s?.range || 'this sheet').join(' with ')}`,
  excel_what_if: i => ({ table: 'Making a what-if table', save: `Saving scenario “${i.name}”`, show: `Filling in scenario “${i.name}”`, delete: `Deleting scenario “${i.name}”`, list: 'Reading the scenarios' }[i.action] || 'Trying other inputs'), excel_clean: i => `Cleaning ${i.table || where(i) || 'the columns'}`,
  excel_goal_seek: i => `Goal Seek: ${i.cell} = ${i.target} by changing ${i.by_changing}`, powerpoint: i => ({ add: i.slide ? `Putting it on slide ${i.slide}` : `Making slide “${i.title}”`, remove: 'Taking a slide away' }[i.action] || 'Looking at the slides'),
  excel_pivot: i => `Pivot table ${i.name}`, excel_note: i => i.action === 'list' ? 'Reading the notes' : `Note in ${where(i)}`, excel_page_setup: () => 'Page setup', excel_shape: i => ({ add_text: 'Adding a text box', add_picture: 'Adding a picture', add_slicer: 'Adding a slicer', list: 'Looking at the shapes' }[i.action] || `Changing “${i.name}”`),
  show_plan: () => 'Making a plan', databricks_query: () => 'Querying Databricks', databricks_script_sign_in: () => 'Checking the Databricks sign-in of your scripts', databricks_to_excel: i => `Loading “${i.name}”`,
  Skill: i => i.skill ? `Using the skill “${i.skill.split(':').pop()}”` : 'Using a skill', Read: i => `Reading ${file(i)}`, Glob: () => 'Looking for files', Grep: () => 'Searching in files',
  Bash: i => i.description || 'Running a command', PowerShell: i => i.description || 'Running a command', TaskStop: () => 'Stopping the work in the background', Write: i => `Saving ${file(i)}`, Edit: i => `Changing ${file(i)}`,
  WebSearch: i => `Searching the web for “${i.query}”`, WebFetch: () => 'Reading a web page', memory_save: () => 'Remembering this', memory_remove: () => 'Forgetting this',
};
const webStep = i => {  // a step in the browser, or several at once
  const url = [i, ...(i.actions || []).map(a => a.input || {})].find(x => x.url)?.url;
  return url ? `Opening ${URL.parse(url)?.host || URL.parse('https://' + url)?.host || url}` : 'Working in the browser';
};
const file = i => String(i.file_path || 'a file').split(/[\\/]/).pop();
/* Every step shows how long it takes, unless it is brief */
const BRIEF = 3000, minutes = ms => `${Math.floor(ms / 60000)}:${String(Math.floor(ms / 1000) % 60).padStart(2, '0')}`;
const showTime = () => { if (steps) { const t = Date.now() - steps.from; steps.time.textContent = t < BRIEF ? '' : minutes(t); } };
function working(label, from = Date.now()) {
  if (!label || !busy) return;
  if (!steps) {
    const time = el('time'), s = el('summary', '', el('span', 'dot'), el('span', '', label), time); time.ariaHidden = 'true';  // or it is read aloud every second
    steps = put(el('details', 'steps', s, el('ul')));
    steps.count = 0; steps.time = time;
  }
  if (steps.label !== label) { steps.label = label; steps.from = from; showTime(); }
  steps.querySelector('summary span:last-of-type').textContent = label + '…';
}
function addStep(m) {
  if (m.name === 'ToolSearch' || m.name === 'Skill' && m.input.skill === 'claude-in-chrome') return;
  const label = (LABEL[m.name] || m.name.startsWith('mcp__claude-in-chrome__') && webStep || (() => `Using ${m.name.replace(/^mcp__/, '').replace(/__/g, ': ').replace(/_/g, ' ')}`))(m.input);
  reply = null;
  working(label);
  const li = el('li', '', label); li.label = label; li.runs = true; steps.from = li.from = Date.now(); showTime();
  if (m.input.sql) { const pre = el('pre', '', m.input.sql); pre.hidden = true; li.append(' ', btn('Show query', 'link', () => { pre.hidden = !pre.hidden; }), pre); }
  steps.querySelector('ul').append(li);
  steps.count++;
  stepItems.set(m.id, li);
  toBottom();
}
const running = () => [...steps?.querySelectorAll('ul > li') || []].findLast(l => l.runs);
function endStep(li, bad, text) {
  li.runs = false; li.classList.toggle('bad', !!bad); li.querySelector('time')?.remove();
  if (text) { li.firstChild.data = `${li.label} `; li.firstChild.after(el('time', '', text)); }
}
function closeSteps() {
  if (!steps) return;
  if (!steps.count) steps.remove();
  else steps.querySelector('summary').replaceChildren(`${steps.count} step${steps.count > 1 ? 's' : ''} done`, icon('down'));
  steps = null;
}
function showError(t) {
  const box = el('div', 'oops', plain(t), ' ');
  if (/[Ss]ign in/.test(box.textContent)) box.append(btn('Sign in', 'link', () => { showSetup({ installed: true, loggedIn: false }); signIn(); }), ' ');
  const again = last; if (again) box.append(btn('Retry', 'link', () => { if (!held()) { box.remove(); post(again); } }));
  put(box);
}

/* For a user who works in another window: Claude is done, or needs an answer */
const tell = (title, text) => { if (prefs?.notify !== false) Excel.notify(title, [bookName, text].filter(Boolean).join('\n')); };
const hold = (cancel, what) => { cards.add(cancel); tell(busy ? 'Claude needs your answer' : 'Your answer is needed', what); };
const LONG = 10_000;  // ms. Who asked something short is still here
let since = 0, stopping = false, kept = null;  // kept: what the user allowed for a request that goes on in the background
function tellDone() {
  if (Date.now() - since < LONG || stopping) return;
  const bad = log.lastElementChild?.matches('.oops'), said = Accounts.isHit() ? 'Your Claude account has reached its limit.' : bad ? log.lastElementChild.firstChild.textContent : raw.replace(/[*`#]/g, '');  // raw: a page that nobody sees is not always drawn
  tell(bad || Accounts.isHit() ? 'Claude could not finish' : 'Claude is done', said.trim().split('\n')[0]);
}
/* The keyboard goes to the button of a new card, but never away from what the user is typing: their next key would press it */
const answerNow = b => { if (!document.activeElement?.value || !document.activeElement.matches('input, textarea')) b.focus({ preventScroll: true }); };
let planned = false, changePlan = null;  // the user said yes to a plan for this request. While a plan waits for an answer: what a new message does

/* ---------- called by excel.js ---------- */
let undos = [];  // newest first. An undo keeps the old cells in memory: beyond a million cells the oldest ones go
const UI = {
  halts: 0,
  /* Card that shows old and new values before cells with data are overwritten. safe: Undo can bring back what goes, so "Accept all edits" needs no card for it.
     For auto ranges also: say (text with links to cells), facts [[label, text]], tables {title, head, rows, more, number, after}, good, warn, queries [[name, sql]]. A link is {ref} */
  approve({ title, ref, diff = [], more = 0, yes = 'Overwrite', note, safe, say, facts, tables = [], good, warn, queries }) {
    if (allowTurn || viaRemote || safe && busy && (planned || prefs?.edits === 'accept')) return Promise.resolve(true);
    return new Promise(done => {
      const close = v => { cards.delete(cancel); card.remove(); done(v); };
      const cancel = () => close(false);
      const card = el('div', 'card', el('b', '', title), ref && el('div', '', refLink(ref)));
      if (diff.length) {
        const cell = v => { const td = el('td', '', v === '' ? '(empty)' : String(v)); td.title = v; return td; };
        const body = el('tbody', '', ...diff.map(d => el('tr', '', el('td', '', d.cell), cell(d.before), cell(d.after))));
        card.append(el('table', 'diff', el('thead', '', el('tr', '', el('th', '', 'Cell'), el('th', '', 'Now'), el('th', '', 'Will be'))), body));
        if (more) card.append(el('small', '', `and ${vn(more)} more cells`));
      }
      const text = x => x?.ref ? refLink(x.ref) : x, told = [good && el('small', 'good', icon('check'), good), warn && el('small', 'warn', warn)].filter(Boolean);
      if (say) card.append(el('p', '', ...say.map(text)));
      if (facts) card.append(el('dl', '', ...facts.flatMap(([k, v]) => [el('dt', '', k), el('dd', '', text(v))])));
      for (const t of tables) {
        if (t.after) card.append(...told.splice(0));  // what is different comes below what is wrong
        if (t.title) card.append(el('b', 'sub', t.title));
        card.append(el('table', t.number ? 'diff set number' : 'diff set', el('thead', '', el('tr', '', ...t.head.map(h => el('th', '', h)))), el('tbody', '', ...t.rows.map(r => el('tr', '', ...r.map(v => { const td = el('td', '', text(v)); if (!v?.ref) td.title = v; return td; }))))));
        if (t.more) card.append(el('small', '', `and ${vn(t.more)} more cell${t.more === 1 ? '' : 's'}`));
      }
      card.append(...told);
      if (note) card.append(el('div', '', note));
      const acts = el('div', 'acts', btn(yes, 'btn main', () => close(true)), btn('No', 'btn', cancel));
      if (queries) {
        const pre = el('pre', 'code', queries.map(([name, sql]) => queries.length > 1 ? `-- ${name}\n${sql}` : sql).join('\n\n')); pre.hidden = true;
        acts.append(btn(queries.length > 1 ? 'View queries' : 'View query', 'link', e => { pre.hidden = !pre.hidden; e.target.textContent = (pre.hidden ? 'View' : 'Hide') + (queries.length > 1 ? ' queries' : ' query'); })); card.append(pre);
      } else if (busy) acts.append(btn('Yes to all for this request', 'link', () => { allowTurn = true; close(true); }));
      card.append(acts);
      hold(cancel, title);
      put(card); toBottom(true); answerNow(acts.firstChild);
    });
  },
  /* What Claude is going to do. Start: it does that without asking about each edit, as long as Undo can bring it back. What the user writes instead goes to Claude, which then shows another plan */
  plan({ title, steps: list, note }) {
    return new Promise(done => {
      const close = (v, says) => { cards.delete(cancel); changePlan = null; sync(); acts.remove(); card.className = 'plan over'; card.append(el('small', v.go ? 'good' : '', v.go ? icon('check') : null, says)); done(v); };
      const cancel = () => close({}, 'Not started'), go = asks => () => { planned = !asks; close({ go: true }, 'Started'); working('Starting'); };
      const line = html => { const li = el('li'); li.innerHTML = inline(html); return li; };
      const acts = el('div', 'acts', btn('Start', 'btn main', go(false)), btn('No', 'btn', cancel), btn('Start, but ask before each edit', 'link', go(true)));
      const card = el('div', 'card plan', el('small', '', 'Plan'), el('b', '', title), el('ol', '', ...list.map(line)), note ? el('div', '') : null, acts);
      if (note) card.querySelector(':scope > div').innerHTML = inline(note);
      changePlan = id => close({ change: id }, 'You asked for something else'); sync();
      closeSteps(); reply = null; hold(cancel, `Plan: ${title}`); put(card); toBottom(true); answerNow(acts.firstChild);
      if (card.offsetHeight > log.clientHeight) card.scrollIntoView();  // start at the first step
    });
  },
  /* One line per change, with undo. size: cells that undo keeps; table: loads of one table can only be undone newest first */
  changed({ text, ref, undo, size = 0, table }) {
    undos = undos.filter(u => u.b.isConnected);
    const same = () => undos.filter(u => table && u.table === table), isRange = XL.store().jobs.find(j => j.key === table)?.kind, again = `This ${isRange ? 'range' : 'table'} was updated again since then`;
    const row = el('div', 'change', icon('check'), el('div', '', text, ref ? ' ' : null, ref ? refLink(ref) : null));
    if (undo) {
      const b = btn('Undo', 'link', async () => {
        b.disabled = true;
        try {
          if (await undo() === false) { b.disabled = false; return; }
          row.classList.add('undone'); b.replaceWith('Undone'); undos = undos.filter(u => u.b !== b); Auto.show();
          const older = same()[0]; if (older) { older.b.disabled = false; older.b.title = ''; }
        } catch (e) { b.disabled = false; toast('Could not undo: ' + friendly(e)); }
      });
      row.append(b);
      let sum = size;
      undos = [{ b, size, table }, ...undos.filter(u => (sum += u.size) <= 1e6 || u.b.remove())];
      for (const u of same().slice(1)) { u.b.disabled = true; u.b.title = `${again}. Undo that first`; }
    } else for (const u of same()) { u.b.disabled = true; u.b.title = again; }
    closeSteps(); reply = null;
    if (target && table) row.dataset.of = isRange ? 'ranges' : 'data';
    put(row);
  },
  /* After a month was added: what the add-in cannot change by itself. In the chat Claude hears it, here the user does */
  stillOld({ job, from, to, charts, formulas }) {
    if (busy) return;
    const names = charts.map(c => `“${c}”`).join(', '), cells = formulas.slice(0, 3).join(', ') + (formulas.length > 3 ? ` and ${formulas.length - 3} more` : ''), box = el('div', 'hint pink');
    if (formulas.length) box.append(el('span', '', `${formulas.length > 1 ? 'Formulas' : 'A formula'} in ${cells} still end${formulas.length > 1 ? '' : 's'} at ${from}.`));
    if (charts.length) box.append(el('span', '', `Check the chart${charts.length > 1 ? 's' : ''} ${names}: ${charts.length > 1 ? 'they' : 'it'} may still end at ${from}.`));
    box.append(btn(`Ask Claude to add ${to}`, 'btn', () => { box.remove(); tab('chat'); submit(`The auto range “${job.name}” has a new column for ${to}. ${formulas.length ? `These formulas still end at ${from}: ${formulas.slice(0, 20).join(', ')}. ` : ''}${charts.length ? `These charts may still end at ${from}: ${names}. ` : ''}Look at them and add ${to} where it belongs.`); }));
    put(box);
  },
};

function askQuestions(questions) {
  return new Promise(done => {
    const answers = {};
    const close = v => { cards.delete(cancel); card.remove(); done(v); };
    const cancel = () => close(null);
    const card = el('div', 'card');
    const submitBtn = btn('Continue', 'btn main', () => { put(el('div', 'me', Object.values(answers).flat().join(', '))); close(answers); });
    const todo = el('small');  // with more questions than fit on the screen: why Continue does not work yet
    const check = () => {
      const left = questions.filter(q => !(answers[q.question]?.length)).length;
      submitBtn.disabled = left > 0; todo.textContent = questions.length > 1 && left ? `${left} question${left === 1 ? '' : 's'} left` : '';
    };
    for (const q of questions) {
      const opts = q.options.map(o => {
        const b = btn('', 'opt', () => {
          if (q.multiSelect) { b.ariaPressed = String(b.ariaPressed !== 'true'); answers[q.question] = opts.filter(x => x.ariaPressed === 'true').map(x => x.label); }
          else { opts.forEach(x => { x.ariaPressed = 'false'; }); b.ariaPressed = 'true'; answers[q.question] = o.label; }
          other.value = ''; check();
          if (questions.length === 1 && !q.multiSelect) submitBtn.click();
        });
        b.label = o.label; b.ariaPressed = 'false'; b.append(o.label, el('small', '', o.description || ''));
        return b;
      });
      const other = el('input'); other.placeholder = 'Or type another answer'; other.ariaLabel = 'Another answer';
      other.oninput = () => { opts.forEach(x => { x.ariaPressed = 'false'; }); answers[q.question] = other.value.trim(); check(); };
      other.onkeydown = e => { if (e.key === 'Enter' && !e.isComposing && !submitBtn.disabled) submitBtn.click(); };
      card.append(el('b', '', q.question), ...opts, other);
    }
    card.append(el('div', 'acts', submitBtn, btn('Skip', 'btn', cancel), todo));
    check(); hold(cancel, questions[0].question);
    put(card); toBottom(true);
    if (card.offsetHeight > log.clientHeight) card.scrollIntoView();  // start at the first question
  });
}

/* ---------- composer ---------- */
const input = $('input');
function sync() {
  input.style.height = 'auto'; input.style.height = Math.min(input.scrollHeight, 160) + 'px'; Paths.box();
  const some = filled() || Attach.loading();
  if (!busy && document.activeElement === $('stop')) input.focus();  // the button goes away
  $('stop').hidden = !busy; $('stop').classList.toggle('quiet', some);
  $('send').hidden = busy && !some; $('send').disabled = !ready || Attach.loading() || !some;
  input.placeholder = changePlan ? 'Press Start, or say what to change…' : skill ? 'Add details, or just send…' : quotes.length ? `Anything else${quotes.length > 1 ? ', for all of them' : ''}? (optional)` : busy ? 'Add something while Claude works…' : Shelf.running() ? 'You can go on asking meanwhile…' : 'Ask a question or give a task…';
}
/* Is there something to send? A range alone is not: what should happen with it? */
const filled = () => !!(input.value.trim() || skill || Attach.any() || quotes.some(q => q.ask.trim()));
/* The user can drag the pane to any width: refit the message box and stay at the newest message */
let atEnd = true;
log.addEventListener('scroll', () => { atEnd = nearBottom(); });
addEventListener('resize', () => { const end = atEnd; sync(); toBottom(end); });

/* Send what is in the message box. While Claude works the message waits above the box, until the server says that Claude has read it */
function submit(text) {
  if (Attach.loading() || !text && !filled() || held()) return;
  const m = { text, quotes: quotes.map(({ card, ...q }) => ({ ...q, ask: q.ask.trim() })), skill, files: Attach.take() };
  quotes = []; skill = null; input.value = ''; Skills.chip(); showQuotes();
  return post(m);
}
function held() {
  const why = !$('remote').hidden ? 'This chat is on Remote Control. Bring it back first' : !busy && Auto.isRunning() ? 'Wait for the run to finish first' : '';
  if (why) toast(why);
  return !!why;
}
function post(m) {
  m = { ...m, id: crypto.randomUUID() };
  if (busy) Shelf.wait(m); else { Accounts.leave(); busy = true; allowTurn = planned = stopping = false; kept = null; if (!Shelf.running()) since = Date.now(); reply = null; raw = ''; last = m; if (!m.goOn) mine(m); sync(); working('Thinking'); toBottom(true); }
  return inTurn(() => deliver(m));
}
let queue = Promise.resolve();  // one message after the other, in the order in which they were sent
const inTurn = job => queue = queue.then(job, job);
async function deliver(m) {
  let context = {};
  try { context = await XL.context(); } catch (e) { context = { error: friendly(e) }; }
  if (m.gone) return;
  if (m.quotes.length) context.quotes = m.quotes.map(({ preview, ask, ...q }, i) => ({ number: i + 1, ...q }));
  const other = busy && changePlan;
  if (!send({ t: 'prompt', id: m.id, text: words(m), context, skill: m.skill?.name, files: m.files.map(f => f.id), go_on: m.goOn })) { showError('The message was not sent because the assistant is still starting.'); finish(); }
  else if (other && other === changePlan) other(m.id);
}
/* Requests that belong to a range carry its number, and so do the ranges in the context */
const words = ({ text, quotes }) => quotes.some(q => q.ask) ? [quotes.map((q, i) => `${i + 1}. ${q.ref}${q.ask ? `: ${q.ask}` : ' (no request of its own)'}`).join('\n'), text].filter(Boolean).join('\n\n') : text;
/* Back into the message box, before what is there already: messages that Claude has not read */
function putBack(list) {
  if (!list.length) return;
  input.value = [...list.map(m => Paths.short(m.text)), input.value].filter(Boolean).join('\n');
  quotes = [...list.flatMap(m => m.quotes.map(q => ({ ...q }))), ...quotes]; skill = list.find(m => m.skill)?.skill || skill;
  Attach.put([...list.flatMap(m => m.files), ...Attach.take()]); Skills.chip(); showQuotes();
}
function finish() {
  const more = Shelf.running();  // in the background: Claude is not done yet
  if (busy && !more) tellDone();
  kept = more ? { allowTurn, planned } : null;
  busy = allowTurn = planned = false;
  if (!Auto.isRunning()) closeCards();
  closeSteps(); reply = null; Shelf.end(); if (!more) Accounts.after(); sync(); Auto.show();
}
const stop = () => { stopping = true; closeCards(); send({ t: 'stop' }); working('Stopping'); };
$('stop').onclick = stop;
const typed = () => Paths.full(input.value).trim();
$('composer').onsubmit = e => { e.preventDefault(); submit(typed()); };
input.oninput = () => { sync(); Skills.show(); };
input.onkeydown = e => { if (Skills.key(e)) return; if (e.key === 'Enter' && !e.shiftKey && !e.isComposing) { e.preventDefault(); if (ready) submit(typed()); } };
document.addEventListener('keydown', e => { if (e.key === 'Escape' && !document.querySelector('.cal, select:open')) { if (!$('update').hidden) { if (!Update.running()) Update.close(); } else if (!$('connect').hidden) Dbx.close(); else if (!$('history').hidden) $('history').hidden = true; else if (!$('settings').hidden) Settings.close(); else if (!$('form').hidden) $('form').hidden = true; else if (busy) stop(); } });
$('ctx').onclick = () => addQuote();

/* Quote: a range in the message, with its own request. From the box at the cells (addin/Quote.cs) with what was typed there: { sheet, areas, text, send }.
   From the chip below: the selected cells, and the request is typed here */
let quotes = [];
async function addQuote(from) {
  tab('chat'); $('history').hidden = $('form').hidden = $('settings').hidden = $('connect').hidden = true;
  const got = await (from?.areas ? XL.quoteCells(from.sheet, from.areas) : XL.quoteSelection()).catch(() => []);
  let ask = from?.text || '', at;
  for (const q of got) {
    const same = quotes.find(x => x.ref === q.ref && (!ask || !x.ask));
    if (same) same.ask ||= ask; else quotes.push({ ...q, ask });
    at ??= same || quotes.at(-1); if (same?.card) same.card.querySelector('textarea').value = same.ask;
    ask = '';  // more areas at once: one request, with the first
  }
  if (!got.length && ask) input.value = [input.value, ask].filter(Boolean).join('\n');  // what was typed is never lost
  if (!got.length) toast(from?.areas ? 'These cells are no longer in the workbook' : selection?.chart ? 'Claude already sees the chart you selected' : 'Select a range of cells first');
  showQuotes();
  if (from?.areas) { $('quotes').lastChild?.scrollIntoView({ block: 'nearest' }); if (from.send && got.length) submit(typed()); }  // the user is in the cells
  else (at?.card.querySelector('textarea') || input).focus();
}
const place = (q, i) => { const n = el('i', '', String(i + 1)); n.ariaHidden = 'true'; return el('div', 'place', n, refLink(q.ref), el('span', '', (q.preview || '').replace(/\n/g, ' · '))); };
function card(q) {
  const x = btn('', 'icon', () => { quotes = quotes.filter(y => y !== q); showQuotes(); input.focus(); }), ask = el('textarea'); x.ariaLabel = `Remove ${q.ref}`; x.append(icon('x'));
  ask.rows = 1; ask.value = q.ask; ask.placeholder = 'What should Claude do with these cells?'; ask.ariaLabel = `Request for ${q.ref}`;
  ask.oninput = () => { q.ask = ask.value; sync(); };
  ask.onkeydown = e => {  // Enter goes on to the next range without a request, and then to the message. Only there it sends
    if (e.key !== 'Enter' || e.shiftKey || e.isComposing) return;
    e.preventDefault(); (quotes.find(y => y !== q && !y.ask.trim())?.card.querySelector('textarea') || input).focus();
  };
  return el('div', 'quote', el('div', ''), ask, x);
}
function showQuotes() {
  const at = document.activeElement;
  quotes.forEach((q, i) => { q.card ||= card(q); q.card.firstChild.replaceChildren(place(q, i)); });
  $('quotes').replaceChildren(...quotes.map(q => q.card));
  if (at !== document.activeElement && at.isConnected) at.focus();  // still typing in one of them
  sync();
}

function showSelection() {
  const c = $('ctx');
  c.querySelector('span').textContent = selection?.label || 'Nothing selected';
  if (!$('empty').hidden) showIdeas();
}
function showIdeas() {
  const has = selection && !selection.sheetEmpty, many = selection && selection.cells > 1;
  const list = [
    has && ['text', 'Explain what this sheet calculates'],
    has && ['find', 'Find and fix formula errors in this sheet'],
    has && ['chart', many ? 'Draw a chart from my selection' : 'Draw a chart that fits this table'],
    !has && ['cells', 'Build an actual vs budget table'],
    Files.first() && ['link', `Compare this workbook with ${Files.first()}`],
    XL.store().jobs.length && ['db', `Where do the auto ${XL.store().jobs.some(j => !j.kind) ? 'tables' : 'ranges'} in this file get their data?`],
    Dbx.ready() ? ['db', 'Which Databricks tables can I use, and what is in them?'] : ['db', 'Connect to Databricks', () => Dbx.open(null, 'tab-chat')],
  ].filter(Boolean);
  $('ideas').replaceChildren(...list.map(([i, t, go]) => { const b = btn('', '', go || (() => submit(t))); b.append(icon(i), t); b.disabled = !ready && !go; return b; }));
}

/* ---------- tabs, data, history ---------- */
function tab(name) {
  for (const t of ['chat', 'data', 'ranges']) $('tab-' + t).ariaSelected = String(t === name);
  $('data').hidden = name === 'chat'; $('chat').hidden = name !== 'chat' || ready === false; $('setup').hidden = name !== 'chat' || ready !== false;
  $('btn-new').hidden = $('btn-history').hidden = $('btn-settings').hidden = ready === false;
  Computer.move(name);
  if (name !== 'chat') { Auto.show(name); Auto.look().catch(() => {}); }
}
/* From the ribbon: straight to Auto tables or Settings. When the pane has only just opened, this waits until the page knows whether Claude Code is ready */
let goal = null;
function goTo(place) {
  if (ready === null) { goal = place; return; }
  goal = null; $('history').hidden = true; if (!$('connect').hidden) Dbx.close();
  if (place === 'data') { $('settings').hidden = true; tab('data'); }
  else if (!ready) tab('chat');  // first the steps to set it up
  else if ($('settings').hidden) Settings.open();
}
for (const t of ['chat', 'data', 'ranges']) $('tab-' + t).onclick = () => tab(t);
$('btn-add').onclick = () => $('tab-ranges').ariaSelected === 'true' ? Auto.start() : Dbx.ready() ? Auto.edit() : Dbx.open();
$('btn-history').onclick = () => { $('history-list').replaceChildren(el('p', 'none', 'Loading…')); $('history').hidden = false; send({ t: 'history' }); $('close-history').focus(); };
$('close-history').onclick = () => { $('history').hidden = true; };
function showHistory(items) {
  $('history-list').replaceChildren(...(items.length ? items.map(x => {
    const b = btn(x.title, 'past', () => { if (busy) return toast('Wait for the current request to finish first'); if (atWork()) return; clearLog(); session = x.id; send({ t: 'open', session: x.id }); $('history').hidden = true; tab('chat'); });
    b.append(el('small', '', new Date(x.at).toLocaleString('en-GB', { dateStyle: 'short', timeStyle: 'short' }))); return b;
  }) : [el('p', 'none', 'No chats yet.')]));
}
const atWork = () => { if (!Shelf.running()) return false; toast('Claude is still working in the background. Wait for it, or stop it first'); return true; };
function clearLog() { for (const n of [...log.children]) if (n !== $('empty')) n.remove(); $('empty').hidden = false; reply = steps = last = null; Shelf.clear(); Accounts.leave(); stepItems.clear(); }
$('btn-new').onclick = () => { if (busy) return toast('Stop the current request before starting a new chat'); if (atWork()) return; clearLog(); session = null; send({ t: 'new' }); tab('chat'); showSelection(); input.focus(); };

/* ---------- setup: Claude Code installed and signed in? ---------- */
let signIn, clock;
/* The browser tells Claude Code by itself that the sign-in is done. Where it cannot, the user carries a code over. quiet: an account that is added, see account.js */
function inBrowser(more, draw, failed, quiet) {
  const open = btn('Open the sign-in page', 'link'), code = Object.assign(el('input'), { placeholder: 'Code from the browser', ariaLabel: 'Code from the browser', spellcheck: false }), wait = btn('Waiting for sign-in…', 'btn main');
  const go = btn('Continue', 'btn', () => { if (code.value.trim()) { send({ t: 'code', code: code.value }); go.disabled = true; } }), stop = btn('Cancel', 'link', () => { stop.disabled = true; send({ t: 'stop_login', quiet }); if (quiet) failed(); });
  code.onkeydown = e => { if (e.key === 'Enter') { e.preventDefault(); go.click(); } };
  open.disabled = wait.disabled = true;
  on.setup = m => { if (m.error) failed(m.error); else if (m.link) { open.disabled = false; open.onclick = () => window.open(m.link); } };
  draw(el('div', 'acts', wait, stop), el('details', '', el('summary', '', 'The browser did not open?'), el('p', '', open, ' and sign in there. Then copy the code that you see, and paste it here:'), el('div', 'code', code, go)));
  send({ t: 'login', ...more });
}
function showSetup(s, problem) {
  const before = ready; ready = s.installed && s.loggedIn;
  if (before && ready) return;
  if (before === false && ready) send({ t: 'status' });  // starts the chat, with the skills and models
  tab(['data', 'ranges'].find(t => $('tab-' + t).ariaSelected === 'true') || 'chat');
  clearInterval(clock);
  sync(); showSelection();
  if (goal) goTo(goal);
  if (ready) return;
  $('settings').hidden = true;
  const step = (n, state, title, text, action) => el('li', state, el('span', 'mark', state === 'done' ? icon('check') : String(n)), el('div', '', el('b', '', title), text && el('p', '', text), action));
  const work = el('div', ''), draw = (...now) => work.replaceChildren(...now), wrong = problem ? [el('p', 'oops', problem)] : [];
  const wait = label => { const b = btn(label, 'btn main'); b.disabled = true; return b; };
  on.setup = m => { if (m.error) showSetup(s, m.error); };
  const install = () => {
    const from = Date.now(), note = el('small', ''); let mb = 0;
    const show = () => { const t = Math.floor((Date.now() - from) / 1000); note.textContent = `${mb ? `${mb} MB downloaded` : 'Getting ready'} · ${Math.floor(t / 60)}:${String(t % 60).padStart(2, '0')}`; };
    on.setup = m => { if (m.error) showSetup(s, m.error); else if (m.mb) { mb = m.mb; show(); } };
    clock = setInterval(show, 1000); show(); draw(wait('Installing…'), note); send({ t: 'install' });
  };
  signIn = more => inBrowser(more, draw, why => showSetup(s, why));
  draw(...wrong, s.installed ? el('div', 'acts', btn('Sign in', 'btn main', () => signIn()), ...Accounts.instead(), btn('Use an Anthropic Console account', 'link', () => signIn({ console: true }))) : btn('Install Claude Code', 'btn main', install));
  $('setup-steps').replaceChildren(
    s.installed ? step(1, 'done', 'Claude Code is installed', s.version && `Version ${s.version}`)
      : step(1, '', 'Install Claude Code', 'Downloads the official version from claude.ai, about 330 MB. No admin rights needed.', work),
    step(2, s.installed ? '' : 'wait', 'Sign in to Claude', Accounts.signedOut() + 'Your browser opens. Sign in with your Claude account, then come back to Excel. You need a paid plan, such as Pro, Max or Team.', s.installed ? work : null));
}

/* ---------- start ---------- */
$('btn-start').onclick = () => Excel.startServer();
XL.start({
  onSelection: s => { selection = s; showSelection(); Auto.selected(s); Auto.look().catch(() => {}); }, onQuote: addQuote, onGo: goTo, onWorkbook: () => { Auto.show(); tellFile(); },
  onBusy: m => { if (busy || Auto.isRunning()) toast(m.slides ? 'PowerPoint or Excel is waiting for you: close the window that is open there' : 'Excel is waiting for you: finish typing in the cell, or close the open window'); },
}).then(ok => {
  if (!ok) { $('offline').hidden = false; $('offline').replaceChildren(el('b', '', 'Open this pane in Excel'), el('span', '', 'This page only works inside Excel on your computer.')); return; }
  showSelection(); Auto.show();
  if (document.readyState === 'loading') addEventListener('DOMContentLoaded', connect); else connect();  // the scripts below this one take messages too
});
