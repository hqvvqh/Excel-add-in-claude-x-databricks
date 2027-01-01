/* On /mock: the tasks of Claude, messages while it works, and the memory of the computer. Returns PASS or the differences. */
(async () => {
  const bad = []; let n = 0; const is = (what, a, b = true) => { n++; const x = JSON.stringify(a), y = JSON.stringify(b); if (x !== y) bad.push(`${what}:\n  got  ${x}\n  want ${y}`); };
  const nap = ms => new Promise(r => setTimeout(r, ms)), until = async f => { for (let i = 0; i < 100 && !f(); i++) await nap(20); return !!f(); };
  while (ready === null && performance.now() < 20000) await nap(50);
  tab('chat'); const sent = [], real = ws.send; ws.send = x => sent.push(JSON.parse(x));
  const all = s => [...document.querySelectorAll(s)], says = s => all(s).filter(e => e.offsetParent).map(e => e.innerText.trim()), prompts = () => sent.filter(m => m.t === 'prompt'), type = t => { input.value = t; input.oninput(); }, enter = () => input.dispatchEvent(new KeyboardEvent('keydown', { key: 'Enter', bubbles: true, cancelable: true }));
  const go = async t => { const c = prompts().length; type(t); enter(); await until(() => prompts().length > c); return prompts().at(-1); }, buttons = () => ['stop', 'send'].filter(i => !$(i).hidden).join(), mine = () => says('#log .me'), press = (row, label) => all('.wait')[row].querySelector(`[aria-label^="${label}"]`).click();

  // ---------- messages while Claude works
  is('at rest', [buttons(), $('send').disabled, input.placeholder], ['send', true, 'Ask a question or give a task…']);
  const one = await go('first'); is('Claude works', [busy, buttons(), input.placeholder, /^[0-9a-f-]{36}$/.test(one.id), one.context.active_sheet], [true, 'stop', 'Add something while Claude works…', true, 'Data']);
  on.read({ ids: [one.id] }); is('the first one is there once', mine(), ['first']);
  type('second'); is('something to send', [buttons(), $('stop').classList.contains('quiet')], ['stop,send', true]);
  const two = await go('second'), three = await go('third'); is('in this order, each with its cells', prompts().map(m => [m.text, !!m.context.active_sheet]), [['first', true], ['second', true], ['third', true]]);
  is('they wait above the box', [says('.wait p'), says('.wait small'), mine(), input.value], [['second', 'third'], Array(2).fill('Waiting. Claude reads it after this step'), ['first'], '']);
  const card = UI.approve({ title: 'Overwrite?' }); await nap(20); is('a card goes first', says('.wait small')[0], 'Waiting. Claude reads it after you answer the card'); document.querySelector('#log .card .link').click(); is('yes to all', [await card, await UI.approve({ title: 'And this?' })], [true, true]);
  on.tool({ id: 'a', name: 'excel_read', input: { range: 'A1' } }); on.tool_end({ id: 'a' }); on.read({ ids: [two.id] });
  is('read: now it is in the chat', [mine(), says('.wait p'), says('.steps summary')], [['first', 'second'], ['third'], ['1 step done', 'Thinking…']]);
  const asks = UI.approve({ title: 'Overwrite?' }); await nap(20); is('yes to all was for the request before', !!document.querySelector('#log .card')); [...cards].forEach(c => c()); await asks;

  // what it is waiting for
  const now = () => says('.steps summary').at(-1), wait = (why, want) => { on.waits({ why }); is(`waits: ${why}`, now(), want); };
  wait('start', 'Starting Claude…'); wait('busy', 'Claude is busy. Trying again…'); wait('offline', 'Claude cannot be reached. Trying again…'); wait(undefined, 'Thinking…');
  on.block({ kind: 'tool_use' }); is('a long step is being written', now(), 'Preparing the next step…'); on.block({ kind: 'thinking' }); is('thinks again', now(), 'Thinking…');
  on.tool({ id: 'q', name: 'excel_read', input: { range: 'B2' } }); on.block({ kind: 'tool_use' }); is('a step that runs stays', now(), 'Reading B2…');
  on.tool({ id: 's', name: 'excel_copy_sheets', input: { workbook: 'C:\\Files\\Budget 2027.xlsx', sheets: ['Plan'] } }); is('sheets of a file', now(), 'Copying sheet Plan from Budget 2027.xlsx…'); on.tool_end({ id: 's' }); on.tool_end({ id: 'q' }); is('after both', now(), 'Thinking…');

  // change or remove one that waits
  type('half'); press(0, 'Edit'); is('asks for it', [await until(() => sent.at(-1).t === 'take_back'), sent.at(-1).id === three.id, all('.wait .icon').every(b => b.disabled)], [true, true, true]);
  on.back({ ids: [three.id] }); is('back in the box, before what was typed', [input.value, says('.wait').length, document.activeElement === input], ['third\nhalf', 0, true]);
  const four = await go('fourth'); press(0, 'Remove'); await until(() => sent.at(-1).t === 'take_back'); on.back({ ids: [four.id] }); is('gone', [input.value, $('shelf').hidden, mine().length], ['', true, 2]);
  const five = await go('fifth'); press(0, 'Remove'); on.read({ ids: [five.id] }); is('too late: Claude reads it already', [mine().at(-1), $('shelf').hidden], ['fifth', true]);

  // with a file, a skill and a range
  await Attach.add([new File(['x'], 'costs.csv')]); skill = { name: 'team:report', label: 'report', text: '' }; Skills.chip(); await go('for May');
  is('with a skill and a file', [says('.wait p')[0], says('.wait small')[0], prompts().at(-1).skill, prompts().at(-1).files.length], ['/report\nfor May\n1 file', 'Waiting. Claude starts it after this answer', 'team:report', 1]);
  const six = prompts().at(-1); on.back({ ids: [six.id] }); is('all of it comes back', [input.value, skill?.label, says('#files .thumb')], ['for May', 'report', ['costs.csv']]); skill = null; Skills.chip(); Attach.take(); type('');

  // Stop gives back what Claude has not read. After an answer the next message gets its own
  const seven = await go('seven'); $('stop').click(); is('stop', sent.at(-1).t, 'stop'); on.back({ ids: [seven.id] }); on.done({ session: 's' }); is('stopped', [busy, input.value, buttons(), says('.wait').length], [false, 'seven', 'send', 0]); type('');
  clearLog(); await go('a'); const b = await go('b'); on.text({ text: 'answer a' }); on.next(); is('the next one starts by itself', [busy, says('.steps summary')], [true, ['Thinking…']]); on.read({ ids: [b.id] }); on.text({ text: 'answer b' }); await nap(40);
  is('each answer below its message', [...$('log').children].filter(e => e.id !== 'empty' && !e.matches('.steps')).map(e => e.innerText.trim()), ['a', 'answer a', 'b', 'answer b']);
  const late = await go('late'); on.done({ session: 's' }); is('sent just when the answer was complete', [busy, says('.wait p')], [true, ['late']]); on.read({ ids: [late.id] }); on.done({ session: 's' }); is('that one has its answer too', [busy, mine().at(-1)], [false, 'late']);
  await go('x'); await go('kept'); sent.length = 0; const close = ws.onclose; putBack(Shelf.lost()); finish(); is('the assistant is gone', [busy, input.value, !!close], [false, 'kept', true]); type('');
  $('log').append(el('p')); $('btn-new').click(); is('a new chat after that', [says('#log .me').length, $('shelf').hidden], [0, true]);

  // ---------- the list of tasks
  const T = ['Load', 'Add a column', 'Compare', 'Draw'], list = (k, more = []) => [...T, ...more].map((text, i) => ({ text, state: i < k ? 'completed' : i === k ? 'in_progress' : 'pending' }));
  const tasks = () => [says('#shelf .tasks b')[0], says('#shelf .tasks button > span')[0], all('#shelf li').map(l => `${l.querySelector('.mark').ariaLabel}: ${l.lastChild.innerText}`)];
  await go('report'); on.tasks({ items: list(1) }); is('the list', tasks(), ['Tasks', '1 of 4 done', ['Done: Load', 'Working on it: Add a column', 'To do: Compare', 'To do: Draw']]);
  const face = () => document.querySelector('#shelf .tasks button'); face().focus(); face().click(); is('one line', [tasks(), face().ariaExpanded, document.activeElement === face()], [['Add a column', '1 of 4 done', []], 'false', true]);
  on.tasks({ items: list(2) }); is('and it goes on', [tasks()[0], document.activeElement === face()], ['Compare', true]); face().click();
  await go('and one more'); is('both on the box', [all('#shelf li').length, says('.wait p')], [4, ['and one more']]); on.back({ ids: [prompts().at(-1).id] }); type('');
  on.tasks({ items: list(4) }); const kept = () => says('#log .tasks'); is('all done: to the chat', [$('shelf').hidden, kept()], [true, ['All 4 tasks done']]);
  document.querySelector('#log .tasks button').click(); is('what they were', all('#log .tasks li').filter(l => l.offsetParent).length, 4);
  on.tasks({ items: list(4, ['Check']) }); is('Claude adds one', [kept(), tasks()[1]], [[], '4 of 5 done']); on.done({ session: 's' }); is('not all of them', [$('shelf').hidden, kept()], [true, ['4 of 5 tasks done']]);
  await go('again'); on.done({ session: 's' }); is('an answer without a list', kept().length, 1);
  await go('long'); on.tasks({ items: Array.from({ length: 30 }, (_, i) => ({ text: `Task ${i}`, state: i < 25 ? 'completed' : i === 25 ? 'in_progress' : 'pending' })) });
  const at = document.querySelector('#shelf .in_progress').getBoundingClientRect(), box = $('shelf').getBoundingClientRect(); is('a long list shows where Claude is', [at.top >= box.top && at.bottom <= box.bottom, box.height < innerHeight / 2, $('composer').getBoundingClientRect().bottom <= innerHeight], [true, true, true]); on.done({ session: 's' }); clearLog();

  // ---------- work in the background
  const told = [], tell0 = Excel.notify; Excel.notify = (...a) => told.push(a[0]);
  const runs = () => all('#shelf .run').map(r => r.innerText.split('\n').map(x => x.trim()).filter(Boolean)), NOTE = 'Runs in the background. Claude goes on when it is done.', ago = s => Date.now() - s * 1000, step = (...x) => { on.tool({ id: x[0], name: 'Bash', input: { description: x[1] } }); return stepItems.get(x[0]); };
  const work = (more = {}) => ({ id: 'w1', tool: 'bg', text: 'Reading the sales files', start: ago(more.at ? 252.5 : 60), last: '', at: null, ...more }), link = t => all('#shelf .run .link').find(b => b.offsetParent && b.innerText === t), last = () => says('#log .steps li').at(-1);
  await go('read all stores'); on.tasks({ items: list(0) }); const li = step('bg', 'Reading the sales files'); on.background({ items: [work({ start: Date.now() })] }); on.tool_end({ id: 'bg' });
  is('the step says so', li.textContent, 'Reading the sales files in the background'); on.background({ items: [work({ start: ago(72.5) })] }); is('nothing printed yet', runs(), [['Reading the sales files', '1:12', NOTE, 'Stop']]);
  UI.changed({ text: 'x', ref: 'A1', undo() {} }); document.querySelector('#log .change')?.remove(); allowTurn = planned = true; since = ago(60); on.done({ session: 's' });
  is('the answer is complete, the work is not', [busy, buttons(), input.placeholder, allowTurn, tasks()[1], kept(), told], [false, 'send', 'You can go on asking meanwhile…', false, '0 of 4 done', [], []]);
  on.background({ items: [work({ last: 'Store 12 of 31 read', at: ago(5.2) })] }); is('the newest line', runs(), [['Reading the sales files', '4:12', '“Store 12 of 31 read” · 5 seconds ago', NOTE, 'Stop']]);
  const row = document.querySelector('#shelf .run'); $('btn-new').click(); is('no new chat meanwhile', [$('toast').textContent, says('#log .me').length], ['Claude is still working in the background. Wait for it, or stop it first', 1]);
  type('and what is the total?'); enter(); await until(() => busy); is('a question meanwhile', [allowTurn, mine().at(-1), runs().length, input.placeholder], [false, 'and what is the total?', 1, 'Add something while Claude works…']); since = ago(60); on.done({ session: 's' }); is('has its answer', [busy, tasks()[1], told], [false, '0 of 4 done', []]);
  on.background({ items: [work({ last: 'Store 24 of 31 read', start: ago(580), at: ago(199) })] });
  is('no news', [runs(), row === document.querySelector('#shelf .run'), row.matches('.quiet'), row.querySelector('[role=status]').textContent], [[['Reading the sales files', '9:40', 'No news for 3 minutes. Last: “Store 24 of 31 read”', 'It is still open, but it may be stuck.', 'Ask Claude to check', 'Stop']], true, true, 'It is still open, but it may be stuck.']);
  const asked = prompts().length; link('Ask Claude to check').click(); await until(() => prompts().length > asked); is('Claude looks', [prompts().at(-1).text, link('Ask Claude to check'), busy], ['Please check “Reading the sales files” in the background. Is it still working, or is it stuck?', undefined, true]); allowTurn = true; on.done({ session: 's' });
  on.background({ items: [], ended: [{ id: 'w1', tool: 'bg', state: 'completed', start: ago(485) }] }); is('done', [runs(), li.textContent, tasks()[1]], [[], 'Reading the sales files done after 8:05', '0 of 4 done']);
  on.goes_on(); is('Claude goes on by itself, with what was allowed', [busy, buttons(), says('.steps summary').at(-1), allowTurn, says('#log .me').length], [true, 'stop', 'Thinking…', true, 3]);
  const slow = step('s1', 'Making the short version'); steps.from = slow.from = ago(24.5); showTime(); is('every step has a clock', says('.steps summary').at(-1).replace(/\s+/g, ' '), 'Making the short version… 0:24');
  step('s2', 'Something brief'); on.tool_end({ id: 's2' }); is('the one that still runs', [says('.steps summary').at(-1).replace(/\s+/g, ' '), stepItems.get('s2').innerText || stepItems.get('s2').textContent], ['Making the short version… 0:24', 'Something brief']);
  on.tool_end({ id: 's1' }); is('how long it took', [slow.textContent, says('.steps summary').at(-1)], ['Making the short version 0:24', 'Thinking…']);
  on.tasks({ items: list(4) }); on.text({ text: 'All 31 stores are in.' }); since = ago(700); on.done({ session: 's' }); is('now it is done', [busy, $('shelf').hidden, kept(), told], [false, true, ['All 4 tasks done'], ['Claude is done']]);

  await go('two of them'); step('b1', 'One'); step('b2', 'Two'); on.background({ items: [work({ id: 'x', tool: 'b1' }), work({ id: 'y', tool: 'b2' })] }); on.tool_end({ id: 'b1' }); on.tool_end({ id: 'b2' }); on.tasks({ items: list(1) }); on.done({ session: 's' }); told.length = 0;
  is('a row for each', runs().map(r => r[0]), ['One', 'Two']); link('Stop').click(); is('stop one', [sent.at(-1), says('#shelf .run .link')], [{ t: 'stop_work', id: 'x' }, ['Stopping…', 'Stop']]);
  on.background({ items: [work({ id: 'y', tool: 'b2' })], ended: [{ id: 'x', tool: 'b1', state: 'stopped', start: ago(60) }] }); is('the other goes on', [runs().map(r => r[0]), stepItems.get('b1').textContent, tasks()[1]], [['Two'], 'One stopped after 1:00', '1 of 4 done']);
  on.background({ items: [], ended: [{ id: 'y', tool: 'b2', state: 'stopped', start: ago(60) }] }); is('all stopped: Claude does not go on', [busy, $('shelf').hidden, kept().at(-1), told], [false, true, '1 of 4 tasks done', []]);
  await go('fails'); step('b3', 'Three'); on.background({ items: [work({ tool: 'b3' })] }); on.tool_end({ id: 'b3' }); on.done({ session: 's' }); on.background({ items: [], ended: [{ id: 'w1', tool: 'b3', state: 'failed', start: ago(9) }] }); is('it failed', [stepItems.get('b3').textContent, stepItems.get('b3').matches('.bad')], ['Three failed after 0:09', true]); on.goes_on(); on.done({ session: 's' });
  await go('gone'); on.background({ items: [work()] }); on.done({ session: 's' }); putBack(Shelf.lost()); is('the assistant is gone', [runs(), $('shelf').hidden, input.placeholder], [[], true, 'Ask a question or give a task…']); $('toast').classList.remove('on'); Excel.notify = tell0; clearLog(); type('');

  // ---------- the memory of the computer
  const PC = { level: '', percent: 61, used: 9.8, total: 16, processor: 34, programs: [{ name: 'Google Chrome', gb: 5.2 }, { name: 'Excel', gb: 3.4 }, { name: 'Claude, 3 chats', gb: 1.1 }, { name: 'Teams', gb: .8 }], idle: 2, most: { percent: 96, at: '10:42' } }, pc = more => on.computer({ ...PC, ...more }), strip = () => $('computer').hidden ? '' : $('computer').innerText.replace(/\s+/g, ' ').trim();
  pc(); is('all is well', strip(), ''); pc({ level: 'high', percent: 88 }); is('high', [strip(), $('computer').role], ['Memory is 88% full. Excel may get slow. Details', 'status']);
  pc({ level: 'high', percent: 89 }); is('new number, read aloud once', [strip(), $('computer').role], ['Memory is 89% full. Excel may get slow. Details', null]); tab('data'); is('also on the other tabs', [strip() !== '', $('computer').offsetParent !== null], [true, true]); tab('chat');
  $('computer').querySelector('.icon').click(); is('closed', strip(), ''); pc({ level: 'high', percent: 90 }); is('stays closed', strip(), '');
  pc({ level: 'full', percent: 96 }); is('full', [strip(), $('computer').role], ['Memory is 96% full. Excel can freeze. Save this workbook, then close what you do not need. Google Chrome 5.2 GB Excel 3.4 GB Claude, 3 chats 1.1 GB Close 2 idle chats Hide', 'alert']);
  $('computer').querySelector('.btn.main').click(); is('closes them', sent.at(-1), { t: 'close_idle' }); on.closed_idle({ count: 2 }); pc({ level: 'full', percent: 95 }); is('what happened', strip(), '2 idle chats closed. They open again when you write in them.');
  pc({ idle: 1, level: '' }); is('it stays for a moment', strip() !== '');
  Settings.open(); is('Settings asks', sent.some(m => m.t === 'computer')); pc({ idle: 1 }); const part = () => all('#settings section').find(s => s.innerText.startsWith('This computer')), text = () => part().innerText.replace(/\s+/g, ' ');
  is('in Settings', [text().includes('Memory 9.8 of 16 GB Processor 34%'), text().includes('Teams 0.8 GB Highest today: memory 96% at 10:42. Close 1 idle chat Tell me when'), part().querySelector('meter').value], [true, true, 61]);
  const tick = () => part().querySelector('input'); tick().focus(); tick().click(); is('switched off', [sent.at(-1), document.activeElement === tick()], [{ t: 'prefs', set: { memory_full: false } }, true]); pc({ percent: 70 }); is('the cursor stays', [document.activeElement === tick(), tick().checked, part().querySelector('meter').value], [true, false, 70]);
  Settings.close(); await nap(8100); pc({ level: 'full', percent: 97 }); is('nothing when switched off', strip(), ''); prefs.memory_full = true; pc({ level: 'full', percent: 97 }); is('and back', strip().startsWith('Memory is 97%')); pc(); is('over', strip(), '');
  ws.send = real; return bad.length ? bad.join('\n') : `PASS ${n} checks`;
})()
