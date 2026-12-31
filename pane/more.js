/* Skills menu, permission cards, what is below the message box (edits, model, effort), settings and Remote Control. Uses helpers from app.js. */
let caps = { skills: [], models: [] }, prefs = null, skill = null;
const EFFORT = { low: ['Low', 'Quick answers'], medium: ['Medium', 'Balanced'], high: ['High', 'More careful'], xhigh: ['Very high', 'Slower'], max: ['Maximum', 'Slowest, most thorough'] };

/* ---------- skills: type "/" anywhere in the message, or press the button ---------- */
const Skills = (() => {
  const box = $('skills'); let hits = [], at = 0, from = -1, to = 0, left = -1;  // from..to: the "/word" before the cursor. left: the "/" where Escape closed the menu
  const first = () => from === 0 && !skill;  // the skill that starts the message, shown above the text. Any other one is a name in the text
  function show() {
    to = input.selectionStart; const m = /(?:^|\s)\/(\S*)$/.exec(input.value.slice(0, to));
    from = m ? to - m[1].length - 1 : -1; if (from !== left) left = -1;
    if (!m || left >= 0) { box.hidden = true; return; }
    const n = XL.norm(m[1]), rank = s => { const l = XL.norm(s.label); return l.startsWith(n) ? 0 : l.includes(n) ? 1 : XL.norm(s.text).includes(n) ? 2 : 9; };
    hits = caps.skills.map(s => [rank(s), s]).filter(([r]) => r < (first() ? 9 : 2)).sort((a, b) => a[0] - b[0]).map(([, s]) => s); at = 0;
    box.hidden = !first() && !hits.length && caps.skills.length > 0; draw();  // "bills /day" is no skill
  }
  function draw() {
    const groups = new Map(); for (const s of hits) groups.set(s.source, [...(groups.get(s.source) || []), s]);
    hits = [...groups.values()].flat();
    let i = 0;
    box.replaceChildren(...(hits.length ? [...groups].flatMap(([name, list]) => [el('small', 'group', name), ...list.map(s => {
      const n = i++, b = btn('', 'skill', () => choose(s)); b.append(el('b', '', s.label), el('span', '', s.text)); b.role = 'option'; b.ariaSelected = String(n === at); b.tabIndex = -1; b.onmousedown = e => e.preventDefault(); return b;
    })]) : [el('p', 'none', caps.skills.length ? 'No skill with this name' : 'Loading skills…')]));
    mark();
  }
  const mark = () => box.querySelectorAll('.skill').forEach((b, i) => { b.ariaSelected = String(i === at); if (i === at) b.scrollIntoView({ block: 'nearest' }); });
  function choose(s) {
    const twice = caps.skills.some(o => o !== s && o.label === s.label), name = '/' + (twice ? s.name : s.label) + (/^\s/.test(input.value.slice(to)) ? '' : ' ');
    if (first()) { skill = s; chip(); input.setRangeText('', from, to, 'end'); } else input.setRangeText(name, from, to, 'end');
    box.hidden = true; sync(); input.focus();
  }
  function chip() {
    const c = $('skill'); c.hidden = !skill; if (!skill) return;
    const x = btn('', 'icon', () => { skill = null; chip(); sync(); input.focus(); }); x.ariaLabel = `Remove skill ${skill.label}`; x.append(icon('x'));
    c.replaceChildren(el('b', '', '/' + skill.label), el('span', '', skill.text), x);
  }
  function key(e) {
    if (box.hidden) { if (e.key === 'Backspace' && skill && !input.value) { skill = null; chip(); sync(); } return false; }
    if (e.key === 'ArrowDown' || e.key === 'ArrowUp') { at = (at + (e.key === 'ArrowDown' ? 1 : -1) + hits.length) % (hits.length || 1); mark(); }
    else if ((e.key === 'Enter' || e.key === 'Tab') && hits[at]) choose(hits[at]);
    else if (e.key === 'Escape') { if (to - from === input.value.length) input.value = ''; else left = from; box.hidden = true; sync(); }
    else return false;
    e.preventDefault(); e.stopPropagation(); return true;
  }
  $('btn-skill').onclick = () => {
    const p = input.selectionEnd;
    if (!box.hidden) { input.setRangeText('', from, to, 'end'); box.hidden = true; } else { input.setRangeText(/\S$/.test(input.value.slice(0, p)) ? ' /' : '/', p, p, 'end'); left = -1; show(); }
    sync(); input.focus();
  };
  input.addEventListener('blur', () => setTimeout(() => { if (document.activeElement !== input) box.hidden = true; }, 150));
  return { show, key, chip };
})();

/* ---------- a tool wants to do something on the computer ---------- */
function permit({ title, note, code, yes, same }) {
  return new Promise(done => {
    const close = v => { cards.delete(cancel); card.remove(); done(v); }, cancel = () => close({ allow: false });
    const card = el('div', 'card', el('b', '', title), note ? el('div', '', note) : null, code ? el('pre', 'code', code) : null,
      el('div', 'acts', btn(yes, 'btn main', () => close({ allow: true })), btn('No', 'btn', cancel), btn(`Always allow ${same} in this chat`, 'link', () => close({ allow: true, always: true }))));
    hold(cancel, title); put(card); toBottom(true);
  });
}
on.permit = async m => send({ t: 'answer', id: m.id, value: await permit(m) });
on.plan = async m => send({ t: 'answer', id: m.id, value: await UI.plan(m) });

/* ---------- models ---------- */
function showModels() {
  const s = $('model'), now = prefs?.model || 'default', list = caps.models.length ? caps.models : [{ value: 'default', name: 'Default', note: '' }];
  const current = list.length > 7 ? 6 : list.length;  // current models first; older ones below the line, by name only
  const opts = list.map((m, i) => { const note = m.note.split(' · ')[0], o = el('option', '', el('span', '', m.name.replace(' (recommended)', '')), i < current && note ? el('small', '', m.value === 'default' ? `Recommended, now ${note}` : note) : null); o.value = m.value; return o; });
  if (current < list.length) opts.splice(current, 0, el('hr'));
  opts.push(flips());
  fill(s, opts, list.some(m => m.value === now) ? now : 'default');
  const efforts = list.find(m => m.value === s.value)?.efforts || []; $('effort').hidden = !efforts.length;  // not every model has them
  fill($('effort'), [['', 'Standard', 'What fits most work'], ...efforts.map(e => [e, ...(EFFORT[e] || [e, ''])])].map(([v, name, note]) => choice(v, note, el('span', '', name))), efforts.includes(prefs?.effort) ? prefs.effort : '');
  fill($('edits'), [choice('ask', 'You see old and new values first', el('span', '', icon('hand'), el('i', '', 'Ask', el('i', '', ' before edits')))), choice('accept', 'Only asks about what Undo cannot bring back', el('span', '', icon('fast'), el('i', '', 'Accept all', el('i', '', ' edits')))),
    choice('plan', 'Claude looks, then shows what it wants to do. Nothing changes before you press Start', el('span', '', icon('list'), el('i', '', 'Plan first')))], prefs?.edits || 'ask');
}
/* Two switches as the last lines of the list of models. The browser is for this chat only, and has no Code mode. A chat that began without Code mode stays that way */
const CODE = 'code-mode', WEB = 'browser'; let code = {};  // of this chat. why: it does not work here, old: it began without, browser: that is on
function flip(value, picture, name, note, lit) {
  const o = el('option', 'flip', icon(picture), el('span', '', name, el('small', '', note)), el('i', lit ? 'switch on' : 'switch'));
  o.value = value; o.ariaLabel = `${name}: ${lit ? 'on' : 'off'}`; return o;
}
const flips = () => el('optgroup', '', el('hr'), flip(WEB, 'web', 'Browser', code.browser ? 'On for this chat' : 'Work on websites in Chrome', code.browser),
  flip(CODE, 'code', 'Code mode', code.browser ? 'Off while the browser is on' : prefs?.code && (code.why || code.old && 'From your next new chat') || 'Better with a lot of data', prefs?.code && !code.why && !code.browser));
function switchCode() {
  showModels();
  if (code.browser) return toast('Switch the browser off first');
  setPrefs({ code: !prefs.code }); showModels();
  toast(!prefs.code ? 'Code mode is off' : session || busy ? 'Code mode starts with your next new chat' : 'Code mode is on');
}
function switchWeb() {
  code = { browser: !code.browser }; send({ t: 'browser', on: code.browser }); showModels();
  toast(code.browser ? busy ? 'Claude can use your browser after this answer' : 'Claude can use your browser in this chat' : 'The browser is off');
}
on.code = m => { code = m; showModels(); };
const choice = (value, note, name) => { const o = el('option', '', name, note ? el('small', '', note) : null); o.value = value; return o; };
function fill(s, opts, value) {
  s.querySelectorAll('option, hr, optgroup').forEach(o => o.remove());
  if (!s.firstElementChild) { const face = el('button'); face.type = 'button'; face.append(document.createElement('selectedcontent')); s.replaceChildren(face); }  // stays: a second one would show no text
  s.append(...opts); s.value = value;
}
const setPrefs = set => { Object.assign(prefs, set); send({ t: 'prefs', set }); };
$('model').onchange = e => { if (e.target.value === CODE) return switchCode(); if (e.target.value === WEB) return switchWeb(); setPrefs({ model: e.target.value === 'default' ? null : e.target.value }); showModels(); };
$('effort').onchange = e => setPrefs({ effort: e.target.value || null });
$('edits').onchange = e => setPrefs({ edits: e.target.value });

/* ---------- settings ---------- */
const Settings = (() => {
  const page = $('settings');
  let used = null, kept = '';
  const row = (title, text, ...kids) => el('section', '', el('h2', '', title), text ? el('p', '', text) : null, ...kids);
  function open() { page.hidden = false; used = null; kept = ''; Accounts.look(); draw(); send({ t: 'usage' }); page.querySelector('.icon').focus(); }
  const close = () => { page.hidden = true; $('btn-settings').focus(); };
  function draw() {
    if (!prefs) return;
    const x = btn('', 'icon', close); x.ariaLabel = 'Close'; x.append(icon('x'));
    const say = el('textarea', 'text'); say.rows = 5; say.maxLength = 6000; say.value = prefs.instructions; say.placeholder = 'For example: Show amounts in thousands. Revenue always means net of returns. Answer in Vietnamese.'; say.ariaLabel = 'Instructions';
    const keep = el('small', '', kept); let timer;
    const store = () => { clearTimeout(timer); if (say.value !== prefs.instructions) { setPrefs({ instructions: say.value }); keep.textContent = kept = 'Saved. Used from your next message'; } };
    say.oninput = () => { keep.textContent = kept = ''; clearTimeout(timer); timer = setTimeout(store, 900); }; say.onblur = store;
    const add = el('input'); add.placeholder = 'Add something to remember'; add.ariaLabel = 'New memory'; add.maxLength = 500;
    const save = () => { const t = add.value.trim(); if (t) { send({ t: 'remember', text: t }); add.value = ''; } };
    add.onkeydown = e => { if (e.key === 'Enter' && !e.isComposing) save(); };
    const opt = (title, text, value) => { const b = btn(title, 'opt', () => { setPrefs({ mode: value }); draw(); }); b.ariaPressed = String(prefs.mode === value); b.append(el('small', '', text)); return b; };
    const connect = el('input'); connect.type = 'checkbox'; connect.checked = prefs.connectors; connect.onchange = () => setPrefs({ connectors: connect.checked });
    const told = el('input'); told.type = 'checkbox'; told.checked = prefs.notify; told.onchange = () => setPrefs({ notify: told.checked });
    const across = el('input'); across.type = 'checkbox'; across.checked = prefs.files; across.onchange = () => setPrefs({ files: across.checked });
    const parts = [el('div', 'data-head', el('h1', '', 'Settings'), x),
      row('Version', ...Update.row()),
      Accounts.section(),
      row('Databricks', Dbx.ready() ? `Connected: ${Dbx.where()}.` : 'Not connected. Auto tables and questions about your company’s data need it.', btn(Dbx.ready() ? 'Change connection' : 'Connect to Databricks', 'btn', () => Dbx.open(null, 'btn-settings'))),
      Computer.section(),
      row('Instructions', 'Followed in every chat, in every workbook on this computer.', say, keep),
      row('Memory', 'Facts Claude keeps between chats. Say “remember that…” in Chat, or add one here.',
        ...prefs.memory.map(m => { const d = btn('', 'icon', () => send({ t: 'forget', id: m.id })); d.ariaLabel = `Delete: ${m.text}`; d.append(icon('x')); return el('div', 'fact', el('span', '', m.text, m.workbook ? el('small', '', `Only for ${m.workbook}`) : null), d); }),
        el('div', 'addrow', add, btn('Add', 'btn', save))),
      row('Commands and files', 'Some skills run scripts or save files. For changes to the workbook, choose below the message box.',
        opt('Ask me every time', 'You see each command and file before anything happens.', 'default'),
        opt('Let Claude decide', 'Claude Code checks each step itself and stops at risky ones. Faster for long skills.', 'auto')),
      row('Notifications', '', el('label', 'tick', told, el('span', '', 'Tell me when Claude is done or needs an answer', el('small', '', 'Only while you work in another window.')))),
      row('Other open workbooks', '', el('label', 'tick', across, el('span', '', 'Let Claude read my other open workbooks', el('small', '', 'Only those where this pane is open too. It changes nothing there.')))),
      row('Connectors', '', el('label', 'tick', connect, el('span', '', 'Use the connectors of my Claude account', el('small', '', 'Chats start slower. Claude asks before it uses one.')))),
      row('Remote Control', 'Continue this chat from the Claude app on your phone or from claude.ai/code. Excel and this pane must stay open.', btn('Continue on my phone', 'btn', () => { if (busy) return toast('Wait for the current request to finish first'); if (atWork()) return; send({ t: 'remote', on: true }); close(); tab('chat'); toast('Opening a Claude Code window…'); })),
      row('This chat', used == null ? '' : `${Math.round(used)}% of the memory of this chat is in use.`, btn('Summarise to free space', 'btn', () => { if (busy || !session) return toast(busy ? 'Wait for the current request to finish first' : 'This chat is still empty'); close(); tab('chat'); compact(); }))];
    const at = document.activeElement; page.replaceChildren(...parts);
    if (page.contains(at)) at.focus();  // in a part that stays: the accounts, or this computer
  }
  on.usage = m => { used = m.percent; if (!page.hidden && !page.contains(document.activeElement?.closest('textarea, input'))) draw(); };
  $('btn-settings').onclick = open;
  return { draw, close, open };
})();
function compact() { busy = true; sync(); working('Summarising the chat'); inTurn(() => send({ t: 'prompt', text: '/compact', context: null })); }

on.caps = m => { caps = m; showModels(); if (!$('settings').hidden) Settings.draw(); if (!$('skills').hidden) Skills.show(); };
on.prefs = m => {
  prefs = m.prefs; showModels(); Update.hint();
  if (m.saved) UI.changed({ text: `Remembered: ${m.saved.text}`, undo: async () => { send({ t: 'forget', id: m.saved.id }); } });
  if (!$('settings').hidden && document.activeElement?.tagName !== 'TEXTAREA') { Settings.draw(); }
};
on.notice = m => put(el('p', 'note', m.text));
on.limit = m => { const at = m.resets ? new Date(m.resets * 1000).toLocaleString('en-GB', { weekday: 'short', hour: '2-digit', minute: '2-digit' }) : ''; toast(`You have used ${m.used != null ? Math.round(m.used * (m.used <= 1 ? 100 : 1)) + '%' : 'most'} of your Claude limit.${at ? ` It resets ${at}.` : ''}`); };

/* ---------- Remote Control ---------- */
on.remote = m => {
  $('composer').hidden = m.on; $('remote').hidden = !m.on; $('btn-new').disabled = $('btn-history').disabled = m.on;
  if (!m.on) { clearLog(); session = m.session || null; toast('The chat is back in Excel'); showSelection(); }
};
$('remote').append(el('b', '', 'This chat is on Remote Control'),
  el('span', '', 'Open the Claude app on your phone, or claude.ai/code, and choose “Claude x Databricks”. The first time, confirm in the window that opened. Keep Excel and this pane open.'),
  btn('Bring it back here', 'btn', () => send({ t: 'remote', on: false })));
