/* On /mock: the Claude accounts of the user. How much is used, going on with another one, adding, signing out and removing, with the server and a stand-in
   for the sign-in of Claude Code (fake_claude.py). Returns PASS or the differences. */
(async () => {
  const bad = []; let n = 0; const is = (what, a, b = true) => { n++; const x = JSON.stringify(a), y = JSON.stringify(b); if (x !== y) bad.push(`${what}:\n  got  ${x}\n  want ${y}`); };
  const nap = ms => new Promise(r => setTimeout(r, ms)), until = async f => { for (let i = 0; i < 400 && !f(); i++) await nap(20); return !!f(); };
  while (ready === null && performance.now() < 20000) await nap(50);
  tab('chat'); const sent = [], real = ws.send.bind(ws); ws.send = x => { const m = JSON.parse(x); sent.push(m); if (m.t !== 'prompt') real(x); };  // no Claude here: the test plays its answers
  const all = (s, at = document) => [...at.querySelectorAll(s)], seen = e => e.checkVisibility(), says = (s, at) => all(s, at).filter(seen).map(e => e.innerText.replace(/\s+/g, ' ').trim()), clock = t => t.replace(/\d\d:\d\d/g, 'TIME').replace(/\b(Mon|Tue|Wed|Thu|Fri|Sat|Sun)([a-z]*day)?\b/g, 'DAY');
  const press = (label, at = document) => { const b = all('button', at).filter(seen).find(x => x.textContent.trim() === label); if (!b) throw Error(`no button "${label}" in: ${says('button', at)}`); b.click(); return b; };
  const ring = () => [$('used').innerText.trim(), $('used').className, $('used').ariaLabel], panel = () => document.querySelector('.usage'), asked = t => sent.filter(m => m.t === t), moved = () => says('#log .moved'), card = () => document.querySelector('#log .limit');
  const go = async t => { const c = asked('prompt').length; input.value = t; input.oninput(); $('composer').requestSubmit(); await until(() => asked('prompt').length > c); return asked('prompt').at(-1); };
  const at = name => all('.account').find(a => a.querySelector('b').textContent.includes(name)), items = () => says('.account b');
  const hit = (account, kind, h = 2) => { on.hit({ account, kind, resets: h && Date.now() / 1000 + 3600 * h }); on.done({ session: 's' }); };
  const SEVEN = { five_hour: '5-hour limit', seven_day: 'Weekly limit' }, account = (id, name, more) => ({ id, name, short: name.split(',')[0], email: 'lan.nguyen@example.com', use: false, main: id === 'main', out: false, limits: [], ...more });
  const limit = (kind, percent, h = 2) => ({ kind, name: SEVEN[kind], percent, resets: Date.now() / 1000 + 3600 * h });

  // ---------- the ring and its panel
  is('before anything is known', ring(), ['', '', 'Team plan, Example Co: usage and accounts']);
  const open = async () => { $('used').focus(); $('used').click(); await nap(50); };
  await open(); await until(() => says('.usage .meter').length);
  is('asks for it when it is opened', asked('account_look').length, 1);
  is('the fullest of the two limits', ring(), ['62%', '', 'Team plan, Example Co: 62% of the weekly limit is used']);
  await until(() => /12% used/.test(panel().innerText));
  is('its limits', says('.usage .meter').map(clock), ['5-hour limit 37% used, resets TIME', 'Weekly limit 62% used, resets DAY TIME', 'Weekly limit, Sonnet 5% used, resets DAY TIME']);
  is('the others', says('.usage .more .who').map(clock), ['Pro plan, personal lan.nguyen@example.com, 12% used Switch', 'Max plan, personal lan@example.net, signed out Sign in']);
  is('for a screen reader', [panel().getAttribute('role'), panel().ariaLabel, document.activeElement.ariaLabel, says('.usage meter').length, document.querySelector('.usage meter').ariaLabel], ['dialog', 'Usage', 'Close', 3, '5-hour limit']);
  is('it fits', [panel().getBoundingClientRect().left >= 0, panel().getBoundingClientRect().right <= innerWidth, panel().getBoundingClientRect().top >= 0], [true, true, true]);
  press('', panel()); await until(() => !panel()); is('closed, back on the ring', [!!panel(), document.activeElement.id], [false, 'used']);

  // ---------- switching
  await open(); press('Switch', panel()); await until(() => /Pro/.test($('used').ariaLabel));
  is('an empty chat only gets a short note', [asked('account_use').at(-1).account, moved(), $('toast').textContent, ring()[0]], ['a2', [], 'Now on the Pro plan, personal', '12%']);
  await go('Update the November report'); on.text({ text: 'Loaded' });
  await open(); press('Switch', panel()); await until(() => /Team/.test($('used').ariaLabel));
  is('while Claude works: after this answer', [$('toast').textContent, moved(), busy], ['Claude finishes this answer first, then goes on with the Team plan', [], true]);
  on.done({ session: 's' }); is('and then it is in the chat', [moved(), busy], [['Now on the Team plan, Example Co'], false]);
  const told = on.accounts; on.accounts = () => {};  // from here on the test says what the accounts are
  const list = (use, more = {}) => told({ items: [account('main', 'Team plan, Example Co', { use: use === 'main', limits: [limit('five_hour', 100), limit('seven_day', 62, 80)], ...more.main }), account('a2', 'Pro plan, personal', { use: use === 'a2', limits: [limit('five_hour', 12), limit('seven_day', 8, 80)], ...more.a2 })] });
  list('a2'); is('another pane has switched', moved().at(-1), 'Now on the Pro plan, personal'); list('a2'); is('told once', moved().length, 2); list('main');

  // ---------- a limit is reached
  clearLog(); await go('Update the report'); on.tasks({ items: ['a', 'b', 'c', 'd', 'e'].map((text, i) => ({ text, state: i < 2 ? 'completed' : 'pending' })) }); hit('main', 'five_hour');
  is('the card', clock(says('.limit')[0]), 'Your Team plan has reached its 5-hour limit It resets at TIME. 2 of 5 tasks are done, and what is in your workbook stays. Continue with the Pro plan Not now This chat goes along, with everything Claude read from your workbooks.');
  is('it is read aloud, and Enter goes on', [card().role, document.activeElement.textContent, busy, says('#log .oops'), ring().slice(0, 2)], ['alert', 'Continue with the Pro plan', false, [], ['100%', 'full']]);
  finish(); is('one card', all('#log .limit').length, 1);
  const before = asked('prompt').length, uses = asked('account_use').length; press('Continue with the Pro plan'); await until(() => asked('prompt').length > before);
  const on2 = asked('prompt').at(-1); is('goes on by itself', [on2.go_on, on2.text, !!on2.context.active_sheet, asked('account_use').length - uses, says('#log .me'), moved(), !!card(), busy], [true, '', true, 1, ['Update the report'], ['Now on the Pro plan, personal'], false, true]);
  is('first the account, then the message', sent.findLastIndex(m => m.t === 'account_use') < sent.indexOf(on2)); on.done({ session: 's' }); list('a2');

  await go('x'); hit('a2', 'seven_day', 80); is('the only other one is full too', clock(says('.limit')[0]), 'Your Pro plan has reached its weekly limit It resets on DAY at TIME. What is in your workbook stays. Team plan, Example Co is full too. It resets at TIME. Add an account Not now With another account or plan of your own, this chat can go on now.');
  list('a2', { main: { limits: [{ ...limit('five_hour', 100), resets: Date.now() / 1000 - 5 }] } }); is('its limit has started again', says('.limit button'), ['Continue with the Team plan', 'Not now']);
  press('Not now'); is('not now', [!!card(), document.activeElement === input], [false, true]);
  await go('y'); hit('a2', 'seven_day_opus', 80); is('a limit of one model', clock(says('.limit .warn')[0]), 'Your Pro plan has reached its weekly limit for Opus It resets on DAY at TIME. What is in your workbook stays. Another model can still work: choose it below the message box.');
  await go('z'); is('the user goes on in another way', [!!card(), says('#log .me').length], [false, 4]); on.done({ session: 's' }); is('no card for that one', !!card(), false);
  await go('w'); hit('a2', null, 0); is('nothing known about it', says('.limit b'), ['Your Pro plan has reached its weekly limit']); $('btn-new').click(); is('a new chat', !!card(), false);
  list('main', { main: { name: 'API key or company service', email: '', limits: [] } }); is('no account of Claude: no ring', $('used').hidden, true);
  await go('v'); hit('main', 'five_hour', 0); is('and its card', says('.limit b'), ['Your Claude account has reached its 5-hour limit']); clearLog();

  // ---------- in Settings, with the server again
  on.accounts = told; send({ t: 'account_use', account: 'main' }); await until(() => /62%/.test($('used').innerText)); Settings.open(); await until(() => items().length === 3);
  is('each account', items(), ['Team plan, Example Co', 'Pro plan, personal', 'Max plan, personal']);
  is('the one in use has its limits, the others a line', [says('.meter', at('Team')).length, says('small', at('Pro')), says('button', at('Team')), says('button', at('Pro')), says('button', at('Max'))], [3, ['lan.nguyen@example.com, 12% used'], ['Sign out', 'Remove'], ['Switch', 'Sign out', 'Remove'], ['Sign in', 'Remove']]);
  press('Sign out', at('Team')); is('asks first', [says('b, p', at('Sign out of')), document.activeElement.textContent], [['Sign out of Team plan, Example Co?', 'Your chats stay, and go on with the Pro plan. Claude Code in your terminal and in VS Code uses this sign-in too, so you are signed out there as well.'], 'Sign out']);
  Settings.draw(); is('still there after new settings, with the cursor', [document.activeElement.textContent, !!at('Sign out of')], ['Sign out', true]);
  press('Cancel'); is('cancel', [items().length, asked('account_out').length], [3, 0]);
  press('Remove', at('Pro')); is('remove one that is not in use', says('p', at('Remove Pro')), ['It is signed out on this computer and leaves this list. Your chats stay. You can add it again later.']); press('Cancel');

  // adding one: the wrong code, then one that is there already, then a new one
  const add = async (code, label = 'Add an account') => { press(label, $('settings')); await until(() => all('.signin .link').find(b => b.textContent === 'Open the sign-in page')?.disabled === false); document.querySelector('.signin details').open = true; const c = document.querySelector('.signin input'); c.focus(); c.value = code; c.dispatchEvent(new KeyboardEvent('keydown', { key: 'Enter' })); };
  await add('nobody'); await until(() => says('#settings .oops').length); is('did not work', [says('#settings .oops').length, says('.signin').length, items().length], [1, 0, 3]);
  await add('pro'); await until(() => /already/.test($('toast').textContent)); is('in the list already', [$('toast').textContent, says('.signin').length, items().length, says('#settings .oops').length], ['Pro plan, personal is in your list already', 0, 3, 0]);
  await add('console'); await until(() => /^Added/.test($('toast').textContent)); is('a new one', [$('toast').textContent, items().at(-1), says('button', at('Example Lab')), /Team/.test($('used').ariaLabel)], ['Added: Console account, Example Lab', 'Console account, Example Lab', ['Switch', 'Sign out', 'Remove'], true]);
  press('Add an account', $('settings')); await nap(50); is('one sign-in at a time', all('.signin').length, 1); press('Cancel', $('settings')); await until(() => !says('.signin').length); is('stopped', [asked('stop_login').at(-1).quiet, items().length, ready], [true, 4, true]);
  press('Sign in', at('Max')); await until(() => says('.signin', at('Max')).length); is('signing in again, at that account', [says('.signin').length, says('button', at('Max'))], [1, ['Waiting for sign-in…', 'Cancel']]); press('Cancel', at('Max')); await nap(300);

  press('Remove', at('Example Lab')); press('Remove', at('Remove Console')); is('on its way out', says('small', at('Example Lab')).at(-1), 'Signing out…'); await until(() => items().length === 3); is('removed', items().length, 3);
  press('Sign out', at('Team')); press('Sign out', at('Sign out of')); await until(() => /Pro/.test($('used').ariaLabel) && !says('.account small').includes('Signing out…'));
  is('signed out: the next one goes on', [says('small', at('Team')), says('button', at('Team')), says('.account.now b'), ready], [['lan.nguyen@example.com, signed out'], ['Sign in', 'Remove'], ['Pro plan, personal'], true]);
  press('Sign out', at('Pro')); is('the last one', says('p', at('Sign out of')), ['Your chats stay. Then sign in again before you use Claude here.']); press('Sign out', at('Sign out of')); await until(() => ready === false);
  is('back to the sign-in screen, which says who', [$('settings').hidden, $('setup').hidden, /Pro plan, personal \(lan\.nguyen@example\.com\) is signed out/.test($('setup').innerText), says('#setup .acts button')], [true, false, true, says('#setup .acts button')]);
  // leaves it as it was, for the other tests
  const again = async (code, who) => { signIn(who ? { account: who } : {}); await until(() => all('#setup .link').find(b => b.textContent === 'Open the sign-in page')?.disabled === false); send({ t: 'code', code }); };
  $('toast').textContent = ''; await again('pro'); await until(() => ready); is('signed in again', [ready, $('chat').hidden, $('toast').textContent], [true, false, '']);
  Settings.open(); await until(() => at('Team')); await add('team', 'Sign in'); await until(() => /^Signed/.test($('toast').textContent)); is('signed in again from the list', $('toast').textContent, 'Signed in: Team plan, Example Co');
  press('Switch', at('Team')); await until(() => /Team/.test($('used').ariaLabel)); Settings.close();
  is('at rest', says('.account.now b', $('settings')), []); ws.send = real;
  return bad.length ? 'FAIL\n' + bad.join('\n') : `PASS ${n} checks`;
})()
