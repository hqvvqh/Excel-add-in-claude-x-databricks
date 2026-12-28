/* On /mock: what the server sends for a chat ends up on the screen. Returns PASS or the differences. */
(async () => {
  const bad = [], is = (n, ok, got) => { if (!ok) bad.push(`${n}: ${got}`); }, frame = () => new Promise(r => requestAnimationFrame(() => requestAnimationFrame(r)));
  const wait = ms => new Promise(r => setTimeout(r, ms)), replies = () => [...document.querySelectorAll('#log .reply')].map(x => x.innerText.trim());
  while (ready === null && performance.now() < 20000) await wait(50);

  // a chat from the past comes in one go
  on.transcript({ messages: [{ role: 'user', text: 'one?' }, { role: 'assistant', text: 'answer 1' }, { role: 'user', text: 'two?' }, { role: 'assistant', text: 'answer 2' }, { role: 'assistant', text: 'answer 3' }] });
  await frame(); is('every answer of an old chat', replies().join() === 'answer 1,answer 2,answer 3', JSON.stringify(replies()));
  clearLog();

  // two parts of an answer within one frame
  on.block({ kind: 'text' }); on.text({ text: 'first' }); on.text({ text: ' part' }); on.block({ kind: 'text' }); on.text({ text: 'second part' });
  await frame(); is('both parts of an answer', replies().join() === 'first part,second part', JSON.stringify(replies()));
  clearLog();

  on.text({ text: '## Sales\nSee `Data!A1:B2` and **bold**.\n\n| Region | Net |\n|---|---|\n| North | 1,200 |\n| South | −8.2% |\n\n1. one\n2. two\n\n<img src=x onerror=alert(1)>' });
  await frame(); const r = document.querySelector('#log .reply');
  is('markdown', r.querySelector('h3')?.innerText === 'Sales' && r.querySelector('.ref')?.dataset.ref === 'Data!A1:B2' && r.querySelector('td.n')?.innerText === '1,200' && r.querySelectorAll('ol li').length === 2, r.innerHTML);
  is('text of an answer is never code', !r.querySelector('img'), r.innerHTML);
  clearLog();

  // code in an answer has a Copy button, as soon as it is complete. It stays the same button while the rest of the answer comes in
  const copied = [], write = navigator.clipboard.writeText, sql = "SELECT a.ITEMID,\n  '<b>' AS x\nFROM main.sales.orders", copyBtn = () => document.querySelector('#log .copy'); navigator.clipboard.writeText = async t => { copied.push(t); };
  on.text({ text: 'Here it is:\n```sql\n' + sql }); await frame(); is('no Copy before the end', !copyBtn() && document.querySelector('#log pre').textContent === sql, document.querySelector('#log .reply').innerHTML);
  on.text({ text: '\n```\nIt gives' }); await frame(); const first = copyBtn(); on.text({ text: ' all orders.' }); await frame();
  is('the same button while the answer goes on', first && first === copyBtn() && document.querySelector('#log .reply').innerText.endsWith('It gives all orders.'), document.querySelector('#log .reply').innerHTML);
  first.click(); await wait(20); is('Copy', copied.join() === sql && !!first.querySelector('[href="#i-check"]'), JSON.stringify(copied));
  navigator.clipboard.writeText = () => Promise.reject(new Error('no')); $('toast').textContent = ''; first.click(); await wait(20); is('Copy fails', $('toast').textContent.startsWith('Could not copy'), $('toast').textContent);
  navigator.clipboard.writeText = write; clearLog();

  on.text({ text: 'The gap is **Lamps**, far under budget (`November!E12`). See also `Data!B2`, and `sum(x)`.' }); await frame();
  const text = document.querySelector('#log .reply'), ref = text.querySelector('.ref'), top = n => { const range = document.createRange(); range.selectNodeContents(n); return Math.round(range.getBoundingClientRect().top); };
  const torn = []; for (let w = 160; w < 420; w += 4) { text.style.width = w + 'px'; if (new Set([ref.previousSibling, ref.firstChild, ref.nextSibling].map(top)).size > 1) torn.push(w); }
  is('a bracket stays on the line of its cell', !torn.length && text.innerText === 'The gap is Lamps, far under budget (November!E12). See also Data!B2, and sum(x).', `torn at ${torn} px: ${text.innerText}`);
  clearLog();

  busy = true; on.tool({ id: 'a', name: 'Skill', input: { skill: 'team:monthly-report' } }); on.tool({ id: 'b', name: 'Read', input: { file_path: 'C:\\notes\\tables.md' } });
  const steps = [...document.querySelectorAll('.steps li')].map(x => x.textContent).join(); is('steps in plain words', steps === 'Using the skill “monthly-report”,Reading tables.md', steps); finish(); clearLog();

  const command = 'python report.py\n' + 'x'.repeat(5000) + '\nlast line';
  const answer = permit({ title: 'Run this command on your computer?', note: '', code: command, yes: 'Run', same: 'this script' }), card = document.querySelector('#log .card');
  is('the whole command is on the card', card.querySelector('.code').innerText === command && getComputedStyle(card.querySelector('.code')).overflowY === 'auto', card.querySelector('.code').innerText.length);
  card.querySelector('.acts .btn:nth-child(2)').click(); is('no means no', (await answer).allow === false, 'allowed'); clearLog();

  // two questions at once: the first one is on the screen, and the card says what is missing
  for (let i = 0; i < 30; i++) addMine(`line ${i}`);
  const ask = (n, count) => ({ question: `Question ${n}?`, options: Array.from({ length: count }, (_, i) => ({ label: `${n}-${i}`, description: 'What this choice means, in one or two lines of text for the pane' })) });
  const both = askQuestions([ask('A', 5), ask('B', 5)]), two = document.querySelector('#log .card'), todo = () => two.querySelector('.acts small').textContent, box = $('log').getBoundingClientRect(), firstTop = () => two.querySelector('b').getBoundingClientRect().top;
  await frame(); is('the first question is on the screen', firstTop() >= box.top && firstTop() < box.bottom, `${firstTop()} in ${box.top}-${box.bottom}`);
  is('two questions left', todo() === '2 questions left' && two.querySelector('.btn.main').disabled, todo());
  two.querySelectorAll('.opt')[6].click(); is('one question left', todo() === '1 question left' && two.querySelector('.btn.main').disabled, todo());
  two.querySelectorAll('.opt')[0].click(); is('nothing left', todo() === '' && !two.querySelector('.btn.main').disabled, todo());
  two.querySelector('.btn.main').click(); const chosen = JSON.stringify(await both); is('both answers', chosen === '{"Question B?":"B-1","Question A?":"A-0"}', chosen); clearLog();
  askQuestions([ask('C', 2)]); is('one question needs no count', !document.querySelector('#log .card .acts small').textContent, 'a count'); [...cards].forEach(c => c()); clearLog();

  // Claude Code is there but nobody has signed in: with a Claude plan, or with a Console account
  const sent = [], real = ws.send, setup = document.querySelector('#setup'); ws.send = x => sent.push(JSON.parse(x)); showSetup({ installed: true, version: '2', loggedIn: false });
  for (const b of [...setup.querySelectorAll('button')]) b.click();
  ws.send = real; const logins = JSON.stringify(sent.filter(m => m.t === 'login')); is('two ways to sign in to Claude', logins === '[{"t":"login"},{"t":"login","console":true}]' && !setup.hidden, logins);

  // while the pane waits for the browser: a link and a place for the code. A reason when it fails, and the way back to the chat
  ws.send = x => sent.push(JSON.parse(x)); const says = () => setup.innerText, press1 = label => [...setup.querySelectorAll('button')].find(b => b.textContent === label).click();
  showSetup({ installed: true, version: '2', loggedIn: false }); press1('Sign in'); is('waiting for the browser', says().includes('Waiting for sign-in') && says().includes('Cancel'), says());
  setup.querySelector('details').open = true; const page = [...setup.querySelectorAll('details button')][0], opened = [], open = window.open; is('no link yet', page.disabled, 'enabled');
  window.open = u => opened.push(u); on.setup({ link: 'https://claude.example/oauth/a' }); page.click(); window.open = open; is('the link', opened[0] === 'https://claude.example/oauth/a', opened);
  setup.querySelector('input').value = 'abc#1'; press1('Continue'); is('the code', sent.at(-1).t === 'code' && sent.at(-1).code === 'abc#1', JSON.stringify(sent.at(-1)));
  on.setup({ error: 'Login failed: no' }); is('why it failed', setup.querySelector('.oops').textContent === 'Login failed: no' && !!setup.querySelector('.btn.main:enabled'), says());
  press1('Sign in'); press1('Cancel'); is('cancel', sent.at(-1).t === 'stop_login', JSON.stringify(sent.at(-1)));
  showSetup({ installed: false, loggedIn: false }); press1('Install Claude Code'); is('installing', sent.at(-1).t === 'install' && /Getting ready · 0:00/.test(says()), says());
  on.setup({ mb: 120 }); is('how far the download is', /120 MB downloaded · 0:0/.test(says()), says()); on.setup({ error: 'No connection' }); is('why it was not installed', says().includes('No connection') && !!setup.querySelector('.btn.main:enabled'), says());
  showError('Please sign in again'); [...document.querySelectorAll('#log .oops button')].at(-1).click(); is('sign in again from the chat', !setup.hidden && sent.at(-1).t === 'login', says()); clearLog(); ws.send = real;
  showSetup({ installed: true, version: '2', loggedIn: false });

  // the menu of the ribbon button. Before Claude Code is ready, Settings shows the steps to get there
  const shown = () => ['chat', 'data', 'setup', 'settings', 'history', 'connect'].filter(n => !$(n).hidden).join(), press = async (event, want, what) => { Mock.press(event); await wait(20); is(what, shown() === want, shown()); };
  await press('settings', 'setup', 'Settings before the sign-in'); await press('tables', 'data', 'Auto tables before the sign-in');
  ready = null; tab('chat'); Mock.press('settings'); await wait(20); is('nothing yet', $('settings').hidden, shown());
  on.status = showSetup; showSetup({ installed: true, version: '2', loggedIn: true }); is('Settings as soon as the pane is ready', shown() === 'chat,settings', shown());
  const words = document.querySelector('#settings textarea'); words.value = 'half a sentence'; await press('settings', 'chat,settings', 'Settings twice'); is('typed text stays', document.querySelector('#settings textarea').value === 'half a sentence', document.querySelector('#settings textarea').value);
  await press('tables', 'data', 'Auto tables from Settings'); Dbx.open(null); await press('settings', 'data,settings', 'Settings from the connection screen'); $('settings').hidden = true;
  $('history').hidden = false; await press('tables', 'data', 'Auto tables from the old chats'); tab('chat');
  return bad.length ? bad.join('\n') : 'PASS';
})()
