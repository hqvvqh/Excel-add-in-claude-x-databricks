/* On /mock: "Plan first" (the card with the plan), and the messages of Windows for who works in another window. Returns PASS or the differences. */
(async () => {
  const bad = []; let n = 0; const is = (what, a, b = true) => { n++; const x = JSON.stringify(a), y = JSON.stringify(b); if (x !== y) bad.push(`${what}:\n  got  ${x}\n  want ${y}`); };
  const nap = ms => new Promise(r => setTimeout(r, ms)), until = async f => { for (let i = 0; i < 100 && !f(); i++) await nap(20); return !!f(); };
  while (ready === null && performance.now() < 20000) await nap(50);
  tab('chat'); const sent = [], real = ws.send; ws.send = x => sent.push(JSON.parse(x));
  const says = s => [...document.querySelectorAll(s)].filter(e => e.offsetParent).map(e => e.innerText.trim()), prompts = () => sent.filter(m => m.t === 'prompt');
  const go = async t => { const c = prompts().length; input.value = t; input.oninput(); submit(t); await until(() => prompts().length > c); const m = prompts().at(-1); if (m) on.read({ ids: [m.id] }); return m; };
  const card = () => document.querySelector('#log .card.plan'), press = t => [...card().querySelectorAll('button')].find(b => b.textContent === t).click(), over = () => [...document.querySelectorAll('#log .plan.over')].at(-1)?.lastChild.innerText.trim();
  const PLAN = { title: 'Report for November', steps: ['Load November into `Data!A2:F40`', 'Add a column to **Summary**', 'Draw the chart again'], note: 'Column `Summary!H4:H28` is overwritten.' };
  const plan = async () => { const p = UI.plan(PLAN); let got; p.then(v => { got = v; }); await nap(30); return () => got; };

  // ---------- the choice below the message box
is('three ways', [...$('edits').options].map(o => [o.value, o.querySelector('i').textContent]), [['ask', 'Ask before edits'], ['accept', 'Accept all edits'], ['plan', 'Plan first']]);

  // ---------- the card
  await go('make the report'); let got = await plan();
  is('the plan', [says('.card.plan b')[0], says('.card.plan li'), card().querySelectorAll('li .ref, li button').length > 0], ['Report for November', ['Load November into Data!A2:F40', 'Add a column to Summary', 'Draw the chart again'], true]);
  is('what to do now', [document.activeElement.textContent, input.placeholder], ['Start', 'Press Start, or say what to change…']);
  press('Start'); await nap(20); is('start', [got(), over(), !!card(), says('.steps summary').at(-1)], [{ go: true }, 'Started', false, 'Starting…']);
  is('no question for each edit', await UI.approve({ title: 'Overwrite 3 cells?', safe: true }), true); const hard = UI.approve({ title: 'Delete a sheet?' }); await nap(20); is('but for what Undo cannot bring back', says('#log .card b'), ['Delete a sheet?']); document.querySelector('#log .card .btn:not(.main)').click(); is('no', await hard, false);
  on.done({ session: 's' }); is('at rest', input.placeholder, 'Ask a question or give a task…');

  await go('again'); got = await plan(); press('Start, but ask before each edit'); await nap(20); is('with questions', [got(), over()], [{ go: true }, 'Started']); const ask = UI.approve({ title: 'Overwrite?', safe: true }); await nap(20); is('asks', says('#log .card b'), ['Overwrite?']); document.querySelector('#log .card .btn.main').click(); await ask;
  got = await plan(); press('No'); await nap(20); is('no', [got(), over()], [{}, 'Not started']);

  // another wish instead of a yes: the message goes to Claude, and its number to the plan that waits
  got = await plan(); input.value = 'without the chart'; input.oninput(); is('while the user types', input.placeholder.length > 0); const m = await go('without the chart'); await nap(20); is('changed', [got(), over(), m.text], [{ change: m.id }, 'You asked for something else', 'without the chart']);
  got = await plan(); is('the next plan', !!card()); const other = await go('and in thousands'); await nap(20); is('changed again', got(), { change: other.id });
  got = await plan(); $('stop').click(); await nap(20); is('stop', [got(), over(), sent.at(-1).t], [{}, 'Not started', 'stop']); on.done({ session: 's' });
  await go('next'); is('a yes counts for one request', await Promise.race([UI.approve({ title: 'Overwrite?', safe: true }), nap(60).then(() => 'asks')]), 'asks'); [...cards].forEach(c => c());

  // the keyboard stays where the user types
  input.value = 'typing'; input.focus(); got = await plan(); is('the keyboard stays', document.activeElement === input); press('No'); input.value = ''; input.oninput(); on.done({ session: 's' });

  // ---------- a message of Windows
  const told = [], notify = Excel.notify; Excel.notify = (a, b) => told.push([a, b]); const now = Date.now, wait = s => { const t = now() + s * 1000; Date.now = () => t; };
  await tellFile(); await nap(100); await go('short'); on.done({ session: 's' }); is('an answer at once', told, []);
  await go('long'); on.block({ kind: 'text' }); on.text({ text: 'The report is ready. Sales grew **8%**.\n\nMore below.' }); wait(20); on.done({ session: 's' }); Date.now = now; is('a long one', told.splice(0), [['Claude is done', 'Sales pack Nov-26.xlsx\nThe report is ready. Sales grew 8%.']]);
  await go('long'); got = await plan(); is('a plan waits', told.splice(0), [['Claude needs your answer', 'Sales pack Nov-26.xlsx\nPlan: Report for November']]); press('Start'); const q = UI.approve({ title: 'Delete the sheet?' }); await nap(20); is('a question', told.splice(0).map(x => x[0]), ['Claude needs your answer']); [...cards].forEach(c => c()); await q;
  wait(20); $('stop').click(); on.done({ session: 's' }); Date.now = now; is('the user pressed Stop', told, []);
  await go('goes wrong'); wait(20); on.error({ text: 'The connection was lost' }); if (busy) on.done({ session: 's' }); Date.now = now; is('an error', told.splice(0).map(x => x[0]), ['Claude could not finish']);
  prefs.notify = false; await go('off'); wait(20); on.done({ session: 's' }); Date.now = now; is('switched off', told, []); prefs.notify = true;
  Settings.open(); const tick = [...document.querySelectorAll('#settings label')].find(l => l.innerText.startsWith('Tell me when Claude is done')); is('in Settings', tick.innerText.split('\n').filter(Boolean), ['Tell me when Claude is done or needs an answer', 'Only while you work in another window.']); tick.querySelector('input').click(); is('saved', sent.at(-1), { t: 'prefs', set: { notify: false } }); prefs.notify = true; Settings.close();
  Excel.notify = notify; ws.send = real; return bad.length ? bad.join('\n') : `PASS ${n} checks`;
})()
