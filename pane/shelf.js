/* What lies on top of the message box while Claude works: what runs in the background, its list of tasks, and the messages that it has not read yet. Uses helpers from app.js. */
const Shelf = (() => {
  const shelf = $('shelf'), waits = el('div', 'waits');
  let items = [], waiting = [], open = true, card = null;  // card: the finished list, in the chat

  /* ---------- work in the background ---------- */
  const QUIET = 3 * 60_000, runs = el('div', 'runs'), running = new Map();  // ms without news. id -> { item, asked, and the parts of its row }
  const ago = ms => { const s = Math.max(1, Math.floor(ms / 1000)), n = s < 60 ? s : Math.floor(s / 60); return `${n} ${s < 60 ? 'second' : 'minute'}${n > 1 ? 's' : ''} ago`; };
  function run(id) {
    const r = { name: el('b'), time: el('time'), last: el('small', 'last'), note: el('small') };
    r.note.role = 'status';
    r.check = btn('Ask Claude to check', 'link', () => { if (held()) return; r.asked = Date.now(); tick(); post({ text: `Please check “${r.name.textContent}” in the background. Is it still working, or is it stuck?`, quotes: [], skill: null, files: [] }); });
    const end = btn('Stop', 'link', () => { if (send({ t: 'stop_work', id })) { end.disabled = true; end.textContent = 'Stopping…'; } });
    r.row = el('div', 'run', el('span', 'dot'), el('div', '', el('p', '', r.name, r.time), r.last, r.note, el('div', 'acts', r.check, end)));
    runs.append(r.row); return r;
  }
  /* The server sends the list after every change, with the newest line that each of them printed */
  function work(list) {
    const before = [...running.keys()].join();
    for (const [id, r] of running) if (!list.some(x => x.id === id)) { r.row.remove(); running.delete(id); }
    for (const x of list) {
      if (!running.has(x.id)) running.set(x.id, run(x.id));
      const r = running.get(x.id); r.item = x; r.name.textContent = stepItems.get(x.tool)?.label || x.text || 'Running a command';
    }
    tick();
    if ([...running.keys()].join() !== before) { draw(); sync(); } else if (atEnd) toBottom(true);
  }
  function tick() {
    for (const { item: x, asked = 0, ...r } of running.values()) {
      const now = Date.now(), news = x.at || x.start, quiet = now - Math.max(news, asked) >= QUIET;
      r.row.classList.toggle('quiet', quiet); r.check.hidden = !quiet; r.time.textContent = minutes(now - x.start);
      r.last.textContent = quiet ? `No news for ${Math.floor((now - news) / 60_000)} minutes.${x.last ? ` Last: “${x.last}”` : ''}` : x.last ? `“${x.last}” · ${ago(now - news)}` : '';
      const note = quiet ? 'It is still open, but it may be stuck.' : 'Runs in the background. Claude goes on when it is done.';
      if (r.note.textContent !== note) r.note.textContent = note;
    }
  }
  setInterval(() => { showTime(); tick(); }, 1000);

  /* ---------- tasks ---------- */
  const done = () => items.filter(t => t.state === 'completed').length;
  function ring() {
    const s = document.createElementNS('http://www.w3.org/2000/svg', 'svg'), part = 100 * done() / items.length;
    s.setAttribute('viewBox', '0 0 16 16'); s.setAttribute('class', done() === items.length ? 'ring full' : 'ring'); s.ariaHidden = 'true';
    s.innerHTML = `<circle cx="8" cy="8" r="6.5"/><circle cx="8" cy="8" r="6.5" pathLength="100" stroke-dasharray="${part} 100"/>`;
    return s;
  }
  const SAY = { completed: 'Done', in_progress: 'Working on it', pending: 'To do' };
  const list = () => el('ol', '', ...items.map((t, i) => {
    const mark = el('span', 'mark', t.state === 'completed' ? icon('check') : t.state === 'in_progress' ? el('i', 'dot') : String(i + 1)); mark.role = 'img'; mark.ariaLabel = SAY[t.state];
    return el('li', t.state, mark, el('span', '', t.text));
  }));
  function face(say, count, isOpen, go) {
    const b = btn('', '', go); b.ariaExpanded = String(isOpen);
    b.append(ring(), el('b', '', say), el('span', '', count), icon('down')); return b;
  }
  /* The list comes from the server after every change. When all is done it moves to the chat, and it comes back if Claude adds something */
  function tasks(list) {
    if (card) { card.remove(); card = null; }
    items = list;
    if (items.length && done() === items.length) keep(); else draw();
  }
  function keep() {
    closeSteps(); reply = null;
    const n = items.length, all = done() === n, box = el('div', 'tasks done'), body = list(); body.hidden = true;
    const b = face(all ? `All ${n} tasks done` : `${done()} of ${n} tasks done`, '', false, () => { body.hidden = !body.hidden; b.ariaExpanded = String(!body.hidden); });
    box.append(b, body); card = put(box); items = []; draw(); working('Thinking');
  }
  /* The answer is complete. The list stays while something runs in the background */
  function end() { if (items.length && !running.size) keep(); card = null; draw(); }

  /* ---------- messages that wait ---------- */
  const text = m => [m.skill && `/${m.skill.label}`, ...m.quotes.map(q => q.ask ? `${q.ref}: ${q.ask}` : q.ref), m.text, m.files.length && `${m.files.length} file${m.files.length > 1 ? 's' : ''}`].filter(Boolean).join('\n');
  function row(m) {
    const act = (name, label, then) => { const b = btn('', 'icon', () => { m.then = then; for (const x of b.parentElement.querySelectorAll('.icon')) x.disabled = true; inTurn(() => send({ t: 'take_back', id: m.id })); }); b.title = b.ariaLabel = label; b.append(icon(name)); return b; };
    // Claude Code starts a skill only after the answer. While a card is open (:has in app.css), the answer to that card comes first
    const when = m.skill ? [el('span', '', 'Waiting. Claude starts it after this answer')] : [el('span', 'step', 'Waiting. Claude reads it after this step'), el('span', 'ask', 'Waiting. Claude reads it after you answer the card')];
    return el('div', 'wait', el('div', '', el('p', '', ...Paths.show(text(m))), el('small', '', icon('clock'), ...when)), act('pen', 'Edit this message', 'edit'), act('x', 'Remove this message', 'remove'));
  }
  function wait(m) { m.row = row(m); waiting.push(m); waits.append(m.row); draw(); m.row.scrollIntoView({ block: 'nearest' }); }
  function leave(ids) {
    const out = waiting.filter(m => ids.includes(m.id)); waiting = waiting.filter(m => !out.includes(m));
    for (const m of out) { m.row.remove(); delete m.row; }
    draw(); return out;
  }
  /* What goes back into the message box: all but the ones that the user removed. The cursor goes there after Edit */
  function back(ids) {
    const out = leave(ids);
    if (out.some(m => m.then)) input.focus();
    return out.filter(m => m.then !== 'remove');
  }
  /* The assistant is gone, so nothing will be read any more */
  const lost = () => { work([]); const out = leave(waiting.map(m => m.id)); for (const m of out) m.gone = true; return out.filter(m => m.then !== 'remove'); };

  function draw() {
    shelf.hidden = !items.length && !waiting.length && !running.size;
    const now = items.find(t => t.state === 'in_progress') || items.find(t => t.state === 'pending'), at = shelf.querySelector('.tasks'), held = at?.contains(document.activeElement);
    at?.remove();
    if (items.length) {
      const count = `${done()} of ${items.length} done`, box = el('div', 'tasks', face(open ? 'Tasks' : now.text, count, open, () => { open = !open; draw(); }), open ? list() : null);
      box.classList.toggle('open', open); runs.after(box);
      box.querySelector('.in_progress')?.scrollIntoView({ block: 'nearest' });
      if (held) box.firstChild.focus();
    }
    if (atEnd) toBottom(true);  // the chat got shorter or longer
  }
  shelf.append(runs, waits);
  return { work, running: () => running.size > 0, holds: tool => [...running.values()].some(r => r.item.tool === tool), tasks, end, wait, read: leave, back, lost, waits: () => waiting.length > 0, count: () => items.length ? `${done()} of ${items.length}` : '', clear: () => { items = []; card = null; work([]); draw(); } };
})();
