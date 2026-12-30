/* Everything around the chat that needs no answer from Claude: quote, skills, model, settings, memory, history, period. Real server, any workbook.
   Leaves the settings as they were. Result in window.tourResult */
window.tourResult = null;
(async () => {
  const wait = ms => new Promise(r => setTimeout(r, ms)), until = async (f, ms = 8000) => { const t = performance.now(); while (!f() && performance.now() - t < ms) await wait(30); return !!f(); };
  let fails = 0, n = 0; const log = [], is = (what, ok, got) => { n++; if (!ok) { fails++; log.push(`FAIL ${what}: ${JSON.stringify(got)}`); } }, say = t => log.push(t);
  const key = (k, o = {}) => input.dispatchEvent(new KeyboardEvent('keydown', { key: k, bubbles: true, cancelable: true, ...o })), type = t => { input.value = t; input.dispatchEvent(new Event('input', { bubbles: true })); };
  const was = structuredClone(prefs), sheet = await Excel.run(async c => { const w = c.workbook.worksheets.getFirst(); w.load('name'); await c.sync(); return w.name; });
  $('btn-new').click(); await wait(200);

  // quote
  const ref = a => `'${sheet.replace(/'/g, "''")}'!${a}`;
  await XL.go(ref('B2:D6')); await until(() => $('ctx').innerText.includes('B2:D6')); is('selection chip', $('ctx').innerText.includes('B2:D6'), $('ctx').innerText);
  $('ctx').click(); await until(() => quotes.length === 1); is('one quote', quotes.length === 1 && quotes[0].ref.endsWith('B2:D6'), quotes); $('ctx').click(); await wait(500); is('not twice', quotes.length === 1, quotes.length);
  await XL.go(ref('F3')); await wait(400); $('ctx').click(); await until(() => quotes.length === 2); is('two quotes', document.querySelectorAll('#quotes .quote').length === 2, quotes.length); is('hint', input.placeholder.startsWith('Anything else'), input.placeholder);
  document.querySelectorAll('#quotes .quote .icon')[1].click(); document.querySelectorAll('#quotes .quote .icon')[0].click(); is('quotes removed', quotes.length === 0 && !$('quotes').children.length, quotes.length);

  // skills
  await until(() => caps.skills.length, 30000); is('skills are known', caps.skills.length > 0, caps.skills.length); const by = {}; for (const s of caps.skills) by[s.source] = (by[s.source] || 0) + 1; say(`skills: ${JSON.stringify(by)}`);
  if (caps.skills.length) {  // an Enter without a match would send the text to Claude, so look for a skill that is there
    const word = (caps.skills.find(s => /databricks/i.test(s.label)) || caps.skills[0]).label.split(/\W/)[0];
    $('btn-skill').click(); await wait(80); is('menu opens', !$('skills').hidden && $('skills').querySelectorAll('.skill').length === caps.skills.length, $('skills').children.length); type('/' + word); await wait(50);
    const found = [...$('skills').querySelectorAll('.skill b')].map(b => b.innerText); is('menu filters', found[0]?.toLowerCase().includes(word.toLowerCase()), found.slice(0, 4)); if (!found.length) return `${fails} of ${n} FAILED, stopped at the skills\n${log.join('\n')}`;
    if (found.length > 1) { key('ArrowDown'); is('arrow key', $('skills').querySelectorAll('.skill')[1]?.ariaSelected === 'true', 'second is not marked'); key('ArrowUp'); }
    key('Enter'); is('skill chosen', !$('skill').hidden && skill?.label === found[0] && !$('send').disabled, skill); key('Backspace'); is('skill removed', $('skill').hidden && !skill, skill);
    type('/zzzz'); await wait(50); is('no such skill', $('skills').innerText.includes('No skill with this name'), $('skills').innerText); key('Escape'); is('Escape closes', $('skills').hidden && input.value === '', input.value);
  }

  // model
  const options = [...$('model').options].map(o => o.value); is('models are known', options.length > 2, options); say(`models: ${options.join(', ')}`);
  const choose = v => { $('model').value = v; $('model').dispatchEvent(new Event('change', { bubbles: true })); }; choose(options.find(o => o !== 'default')); await wait(400); is('model kept', prefs.model === options.find(o => o !== 'default'), prefs.model); choose('default'); await wait(300); is('model back', prefs.model === null, prefs.model);

  // settings: instructions, memory, thinking, permissions, connectors
  $('btn-settings').click(); await wait(300); const page = $('settings'); is('settings open', !page.hidden && page.querySelectorAll('section').length >= 7, page.querySelectorAll('section').length);
  const box = page.querySelector('textarea'); box.value = 'Test instruction'; box.oninput(); await until(() => prefs.instructions === 'Test instruction'); is('instructions saved', page.innerText.includes('Saved. Used from your next message'), page.innerText.slice(0, 200)); const b2 = page.querySelector('textarea'); b2.value = was.instructions; b2.oninput(); await until(() => prefs.instructions === was.instructions);
  document.activeElement?.blur(); const add = page.querySelector('.addrow input'); add.value = 'zz test memory'; [...page.querySelectorAll('.addrow button')][0].click(); await until(() => prefs.memory.some(m => m.text === 'zz test memory')); is('memory added', page.innerText.includes('zz test memory'), prefs.memory);
  [...page.querySelectorAll('.fact .icon')].find(b => b.ariaLabel === 'Delete: zz test memory')?.click(); await until(() => !prefs.memory.some(m => m.text === 'zz test memory')); is('memory removed', !page.innerText.includes('zz test memory'), prefs.memory);
  const opt = t => [...page.querySelectorAll('.opt')].find(b => b.innerText.startsWith(t)); opt('Let Claude decide').click(); await wait(150); is('Let Claude decide', prefs.mode === 'auto' && opt('Let Claude decide').ariaPressed === 'true', prefs.mode); opt('Ask me every time').click(); await wait(150); is('Ask me every time', prefs.mode === 'default', prefs.mode);
  const tick = () => [...page.querySelectorAll('.tick')].find(l => l.innerText.startsWith('Use the connectors')).querySelector('input'); tick().click(); await wait(150); is('connectors on', prefs.connectors === !was.connectors, prefs.connectors); tick().click(); await wait(150); is('connectors back', prefs.connectors === was.connectors, prefs.connectors);
  document.dispatchEvent(new KeyboardEvent('keydown', { key: 'Escape', bubbles: true })); is('Escape closes settings', page.hidden, page.hidden);

  // history
  $('btn-history').click(); await until(() => $('history-list').querySelector('.past'), 4000); const past = [...$('history-list').querySelectorAll('.past')]; say(`history: ${past.length} chats`);
  if (past.length) { past[0].click(); await until(() => log2().length > 1); is('old chat is shown', log2().length > 1 && $('history').hidden, log2().length); $('btn-new').click(); await wait(200); is('new chat is empty', log2().length === 0 && !$('empty').hidden, log2().length); }
  else { $('close-history').click(); is('history closes', $('history').hidden, 'open'); }
  function log2() { return [...$('log').querySelectorAll('.me, .reply')]; }

  // the shared period in Auto tables
  if (XL.store().params.some(p => p.name === 'from_date')) {
    tab('data'); await Auto.show(); await wait(200); const before = structuredClone(XL.store().params); say(`period: ${$('auto-top').innerText.replace(/\s+/g, ' ')}`);
    await XL.saveParam({ name: 'from_date', type: 'date', value: '2026-10-01' }); await XL.saveParam({ name: 'to_date', type: 'date', value: '2026-10-31' }); await Auto.show(); await wait(150); is('period is shown', $('auto-top').innerText.includes('01/10/2026') || /Oct|10\/2026/.test($('auto-top').innerText), $('auto-top').innerText);
    for (const p of before) await XL.saveParam(p); await Auto.show(); is('period back', JSON.stringify(XL.store().params) === JSON.stringify(before), XL.store().params); tab('chat');
  }
  is('settings as before', JSON.stringify(prefs) === JSON.stringify(was), [prefs, was]);
  return `${fails ? `${fails} of ${n} FAILED` : `PASS ${n} checks`}\n${log.join('\n')}`;
})().then(r => { window.tourResult = r; }, e => { window.tourResult = 'CRASH ' + (e.stack || e); }); 'started'
