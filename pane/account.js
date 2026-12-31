/* The Claude accounts of the user: how much of the one in use is used (the ring below the message box and what it opens), going on with another one
   when a limit is reached, and the list in Settings. The server keeps them, see server/accounts.py. Uses helpers from app.js. */
const Accounts = (() => {
  const ringAt = $('used'), part = el('section', '');
  const KINDS = { five_hour: '5-hour limit', seven_day_opus: 'weekly limit for Opus', seven_day_sonnet: 'weekly limit for Sonnet', overage: 'limit for usage credits' };
  const GOES = 'This chat goes along, with everything Claude read from your workbooks.';
  let list = [], box = null;           // box: the panel that the ring opens
  let mine = null, later = null;       // the account that this chat was told about. later: said after the answer that runs now
  let adding = null;                   // a sign-in in the browser: { account: 'new' or one of the list, node }
  let asking = null, leaving = null, wrong = null;  // in Settings: sign out or remove? The one that is on its way out, and what went wrong
  let hit = null, card = null;         // the limit that ended this answer, and its card in the chat

  /* ---------- words ---------- */
  const now = () => list.find(a => a.use), others = () => list.filter(a => !a.use);
  const over = l => l.resets && l.resets * 1000 < Date.now(), percent = l => over(l) ? 0 : l.percent;  // a limit that has started again since then
  const blocks = a => a.limits.filter(l => l.kind === 'five_hour' || l.kind === 'seven_day');  // the others are about one model, or about paying more
  const fullest = a => blocks(a).reduce((m, l) => !m || percent(l) > percent(m) ? l : m, null), isFull = a => !!fullest(a) && percent(fullest(a)) >= 100;
  /* "17:00" today, "Sun 10:00" or "3 Jan 10:00" after it. In a sentence: "at 17:00", "on Sunday at 10:00" */
  function when(s, sentence) {
    const d = new Date(s * 1000), style = sentence ? 'long' : 'short', time = `${sentence ? 'at ' : ''}${d.toLocaleTimeString('en-GB', { hour: '2-digit', minute: '2-digit' })}`;
    if (d.toDateString() === new Date().toDateString()) return time;
    return `${sentence ? 'on ' : ''}${d.toLocaleDateString('en-GB', d - Date.now() < 6 * 864e5 ? { weekday: style } : { day: 'numeric', month: style })} ${time}`;
  }
  const called = (a, name = a.short) => !a.email ? 'your API key or company service' : name.includes('@') ? name : `the ${name}`;

  /* ---------- the ring and its panel ---------- */
  const tone = p => p >= 100 ? 'full' : p >= 80 ? 'high' : '';
  function meter(l) {
    const p = percent(l), m = el('meter', tone(p)); m.max = 100; m.high = 80; m.value = p; m.ariaLabel = l.name;
    return el('div', 'meter', el('span', '', l.name), el('small', '', `${p}% used${l.resets && !over(l) ? `, resets ${when(l.resets)}` : ''}`), m);
  }
  const limits = a => a.limits.map(meter);
  function ring() {
    const a = now(), l = a && fullest(a), p = l ? percent(l) : 0;
    ringAt.hidden = !a?.email; if (ringAt.hidden) return;
    ringAt.className = tone(p);
    const [circle, person] = ringAt.querySelectorAll('svg'); circle.toggleAttribute('hidden', !l); person.toggleAttribute('hidden', !!l);
    circle.lastElementChild.setAttribute('stroke-dasharray', `${p} 100`); ringAt.querySelector('span').textContent = l ? `${p}%` : '';
    ringAt.title = ringAt.ariaLabel = l ? `${a.name}: ${p}% of the ${l.kind === 'five_hour' ? '5-hour' : 'weekly'} limit is used` : `${a.name}: usage and accounts`;
  }
  const state = a => a.out ? 'signed\u00a0out' : fullest(a) ? `${percent(fullest(a))}%\u00a0used` : '';  // stays on one line, below a long email
  const line = a => [a.email, state(a)].filter(Boolean).join(', ');
  const act = a => a.out ? btn('Sign in', 'btn', () => signInTo(a.id)) : btn('Switch', 'btn', () => { box?.hidePopover(); move(a); });
  const addLink = cls => btn('Add an account', cls, () => signInTo('new'));
  function panel() {
    const a = now(), x = btn('', 'icon', () => box.hidePopover()); x.ariaLabel = 'Close'; x.append(icon('x'));
    keepFocus(box, el('div', 'who', el('div', '', el('b', '', a.name), el('small', '', `${a.email}, in\u00a0use\u00a0now`)), x),
      ...(a.limits.length ? limits(a) : [el('p', '', 'How much is used is not known yet.')]),
      el('div', 'more', ...others().map(o => el('div', 'who', icon('person'), el('div', '', el('span', '', o.name), el('small', '', line(o))), adding?.account === o.id ? null : act(o))),
        others().some(o => !o.out) ? el('small', '', GOES) : null, adding ? adding.node : addLink('link')));
  }
  /* New numbers, and the cursor stays on the button where it was */
  function keepFocus(place, ...kids) {
    if (adding && place.contains(document.activeElement) && document.activeElement.matches('input')) return;  // the user types the code from the browser
    const all = () => [...place.querySelectorAll('button')], at = all().indexOf(document.activeElement);
    place.replaceChildren(...kids.filter(Boolean)); if (at >= 0) all()[Math.min(at, all().length - 1)]?.focus();
  }
  ringAt.onclick = () => {
    box = el('div', 'cal files usage'); box.popover = 'auto'; box.role = 'dialog'; box.ariaLabel = 'Usage'; panel(); document.body.append(box);
    box.ontoggle = e => { if (e.newState === 'closed') { box?.remove(); box = null; ringAt.style.anchorName = ''; draw(); } };
    ringAt.style.anchorName = '--cal'; box.showPopover(); box.querySelector('button').focus(); send({ t: 'account_look' });
  };

  /* ---------- going on with another one ---------- */
  const strip = text => put(el('div', 'moved', el('span', '', icon('swap'), text)));
  function said(a, now) {
    mine = a.id;
    if (!now && (busy || Shelf.running())) { later = a; toast(`Claude finishes ${busy ? 'this answer' : 'what runs in the background'} first, then goes on with ${called(a)}`); }
    else ($('empty').hidden ? strip : toast)(`Now on ${called(a, a.name)}`);
  }
  function move(a, now) { if (!a.use) { said(a, now); send({ t: 'account_use', account: a.id }); } }
  /* From the card of a limit: the work that was not done goes on by itself */
  function goOn(a) { if (held()) return; hit = null; card.remove(); card = null; move(a, true); post({ text: '', quotes: [], skill: null, files: [], goOn: true }); }
  function drawCard() {
    const was = list.find(a => a.id === hit.account), free = list.filter(a => a !== was && !a.out && !isFull(a)), full = list.filter(a => a !== was && !a.out && isFull(a));
    const no = btn('Not now', 'btn', () => { hit = null; card.remove(); card = null; input.focus(); });
    const text = [hit.resets ? `It resets ${when(hit.resets, true)}.` : '', hit.done, /_(opus|sonnet)$/.test(hit.kind) ? 'Another model can still work: choose it below the message box.' : ''].filter(Boolean).join(' ');
    keepFocus(card, el('div', 'warn', icon('warn'), el('div', '', el('b', '', `Your ${was?.email ? was.short : 'Claude account'} has reached its ${KINDS[hit.kind] || 'weekly limit'}`), el('div', '', text))),
      ...full.map(a => el('small', '', `${a.name} is full too. It resets ${when(blocks(a).filter(l => percent(l) >= 100).map(l => l.resets || 0).sort((x, y) => y - x)[0], true)}.`)),
      adding && !free.length && !box ? adding.node : el('div', 'acts', ...free.slice(0, 3).map((a, i) => btn(`Continue with ${called(a)}`, i ? 'btn' : 'btn main', () => goOn(a))), free.length ? null : addLink('btn main'), no),
      el('small', '', free.length ? GOES : 'With another account or plan of your own, this chat can go on now.'));
  }
  /* The answer is complete, see finish() in app.js */
  function after() {
    if (later) { strip(`Now on ${called(later, later.name)}`); later = null; }
    if (hit && !card) { card = el('div', 'card limit'); card.role = 'alert'; drawCard(); put(card); toBottom(true); const b = card.querySelector('.main'); if (b) answerNow(b); }
  }
  const leave = () => { hit = null; card?.remove(); card = null; };  // the user went on in another way

  /* ---------- signing in, in the browser ---------- */
  function signInTo(account) {
    if (adding) send({ t: 'stop_login', quiet: true });
    const node = el('div', 'signin'); adding = { account, node }; wrong = null;
    inBrowser({ account }, (...kids) => node.replaceChildren(...kids), why => { adding = null; wrong = why && { account, text: why }; draw(); }, true);
    draw(); node.querySelector('button:enabled')?.focus();
  }
  on.signed = m => {
    const was = adding && ['new', m.account].includes(adding.account) && adding, a = list.find(x => x.id === m.account);  // not the one on the sign-in screen
    if (was) adding = null;
    draw(); if (was && a) toast(m.known ? `${a.name} is in your list already` : `${was.account === 'new' ? 'Added' : 'Signed in'}: ${a.name}`);
  };
  on.account_error = m => { leaving = null; wrong = m; draw(); };

  /* ---------- in Settings ---------- */
  function sure(a, what) {
    const next = a.use && list.find(o => o !== a && !o.out), group = el('div', 'account'); group.role = 'group';
    const text = [what === 'out' ? '' : 'It is signed out on this computer and leaves this list.', next ? `Your chats stay, and go on with ${called(next)}.` : 'Your chats stay.',
      a.use && !next && !a.out ? 'Then sign in again before you use Claude here.' : '', a.main && !a.out ? 'Claude Code in your terminal and in VS Code uses this sign-in too, so you are signed out there as well.' : '', what === 'out' ? '' : 'You can add it again later.'].filter(Boolean).join(' ');
    const title = `${what === 'out' ? 'Sign out of' : 'Remove'} ${a.name}?`; group.ariaLabel = title;
    const yes = btn(what === 'out' ? 'Sign out' : 'Remove', 'btn main', () => { asking = null; wrong = null; leaving = a.id; send({ t: `account_${what}`, account: a.id }); draw(); });
    group.append(el('b', '', title), el('p', '', text), el('div', 'acts', yes, btn('Cancel', 'btn', () => { asking = null; draw(); })));
    return group;
  }
  function one(a) {
    if (asking?.account === a.id) return sure(a, asking.what);
    const ask = (label, what) => btn(label, 'link', () => { asking = { account: a.id, what }; wrong = null; draw(); part.querySelector('[role=group] .main')?.focus(); });
    const group = el('div', a.use ? 'account now' : 'account'), away = leaving === a.id;
    group.append(el('div', 'who', el('div', '', el('b', '', a.name), el('small', '', a.email ? a.use && !a.out ? `${a.email}, in\u00a0use\u00a0now` : line(a) : a.use ? 'In use now. It was set on this computer, not here' : 'It was set on this computer, not here')),
      a.use && !a.out || away || adding?.account === a.id ? null : act(a)), ...(a.use && !a.out ? limits(a) : []));
    if (wrong?.account === a.id) group.append(el('p', 'oops', wrong.text));
    if (adding?.account === a.id) group.append(adding.node);
    else if (a.email) group.append(away ? el('small', '', 'Signing out…') : el('div', 'acts', a.out ? null : ask('Sign out', 'out'), ask('Remove', 'remove')));
    return group;
  }
  function fill() {
    if (leaving && !list.some(a => a.id === leaving && !a.out)) leaving = null;
    keepFocus(part, el('h2', '', 'Claude accounts'), el('p', '', 'Your own accounts and plans, such as work and personal. The one in use answers in every chat of this add-in.'), ...list.map(one),
      wrong?.account === 'new' ? el('p', 'oops', wrong.text) : null, adding?.account === 'new' ? adding.node : addLink('btn'),
      el('p', '', 'Your browser opens and you sign in on the website of Claude. With two plans on one email, choose the plan there. Skills and instructions are the same for each account. Connectors are not: they belong to the account.'));
  }
  const section = () => { fill(); return part; }, look = () => { asking = leaving = wrong = null; send({ t: 'account_look' }); };

  function draw() {
    ring(); if (box) now()?.email ? panel() : box.hidePopover();
    if (hit && card) drawCard();
    if (!$('settings').hidden) fill();
  }
  on.accounts = m => {
    list = m.items; const a = now();
    if (mine && a && a.id !== mine && ready) said(a); else mine = a?.id;  // another pane has switched, or this one was signed out
    draw();
  };
  on.hit = m => { hit = { ...m, done: Shelf.count() ? `${Shelf.count()} tasks are done, and what is in your workbook stays.` : 'What is in your workbook stays.' }; };

  /* ---------- on the sign-in screen: the account that it is about, and the others ---------- */
  const signedOut = () => now()?.email ? `${now().name} (${now().email}) is signed out. ` : '';
  const instead = () => others().filter(a => !a.out).map(a => btn(`Go on with ${called(a)}`, 'btn', e => { e.target.disabled = true; e.target.textContent = 'One moment…'; mine = a.id; send({ t: 'account_use', account: a.id }); }));
  setInterval(ring, 60000);  // a limit starts again
  return { section, look, after, leave, signedOut, instead, isHit: () => !!hit };
})();
