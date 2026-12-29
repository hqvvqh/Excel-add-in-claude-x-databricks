/* On /mock: the menu of skills, at the start of a message and in the middle of one. Returns PASS or the differences. */
(async () => {
  const bad = [], is = (n, a, b = true) => { const x = JSON.stringify(a), y = JSON.stringify(b); if (x !== y) bad.push(`${n}:\n  got  ${x}\n  want ${y}`); };
  const nap = ms => new Promise(r => setTimeout(r, ms));
  while (ready === null && performance.now() < 20000) await nap(50);
  tab('chat'); const sent = [], real = ws.send; ws.send = x => sent.push(JSON.parse(x));
  const s = (name, text) => ({ name, label: name.split(':').pop(), source: 'This computer', text });
  on.caps({ models: [], skills: [s('monthly-report', 'Builds the report of the month'), s('sales', 'Net sales by day (ngày)'), s('team:costs', 'Unit cost'), s('old:costs', 'Unit cost of last year')] });
  // type as a person does: at the cursor, which "|" marks in the text that is there
  const type = (text, there = '|') => { const p = there.indexOf('|'); input.focus(); input.value = there.replace('|', ''); input.setSelectionRange(p, p); for (const c of text) { input.setRangeText(c, input.selectionStart, input.selectionEnd, 'end'); input.dispatchEvent(new Event('input')); } };
  const key = k => { const e = new KeyboardEvent('keydown', { key: k, bubbles: true, cancelable: true }); input.dispatchEvent(e); };
  const menu = () => $('skills').hidden ? null : [...$('skills').querySelectorAll('.skill b, .none')].map(b => b.textContent);
  const now = () => [input.value.slice(0, input.selectionStart) + '|' + input.value.slice(input.selectionStart), skill && skill.name];
  const none = () => { while (skill) $('skill').querySelector('button').click(); input.value = ''; input.dispatchEvent(new Event('input')); };

  // at the start: the skill is shown above the text
  type('/'); is('all skills', menu().length, 4); type('/ngay'); is('found by what it does', menu(), ['sales']); key('Enter'); is('chosen', [now(), menu()], [['|', 'sales'], null]); none();
  type('/zz'); is('no such skill', menu(), ['No skill with this name']); key('Escape'); is('Escape clears it', [now(), menu()], [['|', null], null]);
  type('/mon', '|sales of November'); key('Tab'); is('before a text that is there', now(), ['|sales of November', 'monthly-report']); none();

  // in the middle: the name goes where the cursor is
  type('Look at A1 then /'); is('all skills in the middle', menu()?.length, 4); type('mon', input.value + '|'); is('found by name', menu(), ['monthly-report']);
  key('Enter'); is('name in the text', [now(), menu(), sent.length], [['Look at A1 then /monthly-report |', null], null, 0]);
  type('and /sal', input.value + '|'); key('Enter'); is('a second one', now(), ['Look at A1 then /monthly-report and /sales |', null]);
  type('/sal', 'use | for this'); key('Enter'); is('between words', now(), ['use /sales| for this', null]);
  type('first line\n/sal'); key('Enter'); is('on a new line', now()[0], 'first line\n/sales |');
  type('take /cos'); is('same short name', menu(), ['costs', 'costs']); key('ArrowDown'); key('Enter'); is('its full name', now()[0], 'take /old:costs |');
  type('/sal'); key('Enter'); type('and /mon'); key('Enter'); is('after a chosen skill', now(), ['and /monthly-report |', 'sales']); none();

  // a "/" that is not a skill
  for (const t of ['29/12', 'bills /ngày', 'and/or', 'a / b', 'C:/sales', 'km /zz']) { type(t); is(`no menu: ${t}`, menu(), null); }
  type('open /sal'); key('Escape'); is('Escape keeps the text', [now()[0], menu()], ['open /sal|', null]); type('e', input.value + '|'); is('and stays closed', menu(), null); type('open it /sal'); is('opens for another one', menu(), ['sales']); none();

  // the button
  $('btn-skill').click(); is('button', [now()[0], menu().length], ['/|', 4]); $('btn-skill').click(); is('button again', [now()[0], menu()], ['|', null]);
  type('', 'compare| both'); $('btn-skill').click(); is('button keeps the text', [now()[0], menu()?.length], ['compare /| both', 4]); key('Enter'); is('and puts the name in', now()[0], 'compare /monthly-report| both');

  // what Claude gets
  key('Enter'); for (let i = 0; i < 100 && !sent.length; i++) await nap(50);
  is('sent', sent.map(m => [m.t, m.text, m.skill]), [['prompt', 'compare /monthly-report both', null]]); finish(); clearLog();
  ws.send = real; return bad.length ? bad.join('\n') : 'PASS';
})()
