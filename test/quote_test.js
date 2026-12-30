/* On /mock: ranges in a message, each with its own request: from the box at the cells and from the chip. Returns PASS or the differences. */
(async () => {
  const bad = []; let n = 0; const is = (what, a, b = true) => { n++; const x = JSON.stringify(a), y = JSON.stringify(b); if (x !== y) bad.push(`${what}:\n  got  ${x}\n  want ${y}`); };
  const nap = ms => new Promise(r => setTimeout(r, ms)), until = async f => { for (let i = 0; i < 100 && !f(); i++) await nap(20); return !!f(); };
  while (ready === null && performance.now() < 20000) await nap(50);
  const sent = [], real = ws.send; ws.send = x => sent.push(JSON.parse(x)); const prompts = () => sent.filter(m => m.t === 'prompt');
  const all = s => [...document.querySelectorAll(s)], shown = () => all('#quotes .quote').map(q => [q.querySelector('i').textContent, q.querySelector('.ref').textContent, q.querySelector('textarea').value]), asks = i => all('#quotes textarea')[i];
  const box = async (areas, text, more) => { const c = quotes.length, p = prompts().length; Mock.press('quote', { sheet: 'Data', areas, text, ...more }); await until(() => quotes.length > c || prompts().length > p); await nap(20); }, key = (e, k, o) => e.dispatchEvent(new KeyboardEvent('keydown', { key: k, bubbles: true, cancelable: true, ...o }));

  // from the box at the cells: range and request together, and the user can go on in the cells
  tab('data'); await box(['C2:C5'], 'Colour what is below 100'); is('a card with its request', [shown(), $('chat').hidden, document.activeElement === asks(0), $('send').disabled, input.placeholder], [[['1', 'Data!C2:C5', 'Colour what is below 100']], false, false, false, 'Anything else? (optional)']);
  is('what is in the cells', document.querySelector('.quote .place span').textContent, '1,200 · 900');
  await box(['A2:A5'], ''); is('a range without a request', [shown()[1], input.placeholder], [['2', 'Data!A2:A5', ''], 'Anything else, for all of them? (optional)']);
  Mock.press('quote', { sheet: 'Data', areas: ['A2:A5'], text: 'Which months?' }); await until(() => quotes[1].ask); is('the request comes later', shown(), [['1', 'Data!C2:C5', 'Colour what is below 100'], ['2', 'Data!A2:A5', 'Which months?']]);
  await box(['A2:A5'], 'And how many?'); is('a second request for the same cells', shown()[2], ['3', 'Data!A2:A5', 'And how many?']);

  // typing in one while another range comes in, and taking one out
  asks(0).focus(); asks(0).setSelectionRange(3, 3); await box(['E2'], 'Explain'); is('the cursor stays', [document.activeElement === asks(0), asks(0).selectionStart, shown().length], [true, 3, 4]);
  all('.quote .icon')[2].click(); is('numbered again', shown().map(q => q[0] + q[1]), ['1Data!C2:C5', '2Data!A2:A5', '3Data!E2']);
  asks(1).value = '  Which months are here?  '; asks(1).oninput(); input.value = 'Three lines at the end'; input.oninput();
  asks(0).focus(); key(asks(0), 'Enter'); is('Enter goes to the message', [document.activeElement === input, prompts().length], [true, 0]); quotes[2].ask = asks(2).value = ''; asks(0).focus(); key(asks(0), 'Enter'); is('or to a range without a request', document.activeElement === asks(2)); asks(2).value = 'Explain'; asks(2).oninput();

  // what Claude gets, and what stays in the chat
  key(input, 'Enter'); await until(() => prompts().length); const p = prompts()[0];
  is('numbers in the text', p.text, '1. Data!C2:C5: Colour what is below 100\n2. Data!A2:A5: Which months are here?\n3. Data!E2: Explain\n\nThree lines at the end');
  is('and in the cells', p.context.quotes.map(q => [q.number, q.ref, q.values?.length, Object.keys(q).filter(k => /ask|card|preview/.test(k))]), [[1, 'Data!C2:C5', 4, []], [2, 'Data!A2:A5', 4, []], [3, 'Data!E2', 1, []]]);
  is('pairs in the chat', [...all('#log .me').at(-1).children].map(e => e.innerText.replace(/\s*\n\s*/g, ' | ')), ['1 | Data!C2:C5 | 1,200 · 900 | Colour what is below 100', '2 | Data!A2:A5 | 2026-10 · 2026-10 | Which months are here?', '3 | Data!E2 | 120 | Explain', 'Three lines at the end']);
  is('the box is empty', [quotes.length, all('.quote').length, input.value], [0, 0, '']);

  // sent from the box at once, while Claude works: it waits like every message, and comes back whole
  await box(['C2:C3'], 'Sum?', { send: true }); is('it waits', [all('.wait p').map(e => e.innerText), prompts().at(-1).text], [['Data!C2:C3: Sum?'], '1. Data!C2:C3: Sum?']);
  on.back({ ids: [prompts().at(-1).id] }); is('back, still together', [shown(), input.value], [[['1', 'Data!C2:C3', 'Sum?']], '']); all('.quote .icon')[0].click();
  showError('No connection'); on.done({ session: 's' }); all('#log .oops button').at(-1).click(); await until(() => prompts().length === 3); is('Retry sends the ranges again', [prompts()[2].text === p.text, prompts()[2].context.quotes.length, quotes.length], [true, 3, 0]); on.done({ session: 's' }); clearLog();

  // more areas at once: one request. Cells that are gone say so
  await box(['A2:A3', 'C2:C3'], 'Compare these'); is('two areas', shown().map(q => q.slice(1)), [['Data!A2:A3', 'Compare these'], ['Data!C2:C3', '']]); submit(''); await until(() => prompts().length === 4);
  is('one of them carries the request', prompts()[3].text, '1. Data!A2:A3: Compare these\n2. Data!C2:C3 (no request of its own)'); on.done({ session: 's' }); clearLog();
  $('toast').textContent = ''; Mock.press('quote', { sheet: 'Gone', areas: ['A1'], text: 'x' }); await until(() => $('toast').textContent); is('a sheet that is gone', [$('toast').textContent, quotes.length, input.value], ['These cells are no longer in the workbook', 0, 'x']); input.value = ''; sync();

  // the chip: the selected cells, and the request is typed in the card
  $('ctx').click(); await until(() => quotes.length); is('the chip', [shown(), document.activeElement === asks(0), $('send').disabled], [[['1', 'Data!A1:C3', '']], true, true]); $('ctx').click(); await nap(60); is('not twice', quotes.length, 1);
  input.value = 'What is this?'; input.oninput(); submit(input.value); await until(() => prompts().length === 5); is('a question about it, as before', [prompts()[4].text, prompts()[4].context.quotes[0].ref], ['What is this?', 'Data!A1:C3']); on.done({ session: 's' }); clearLog();
  ws.send = real; return bad.length ? bad.join('\n') : `PASS ${n} checks`;
})()
