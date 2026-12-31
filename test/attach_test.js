/* On /mock: pictures and files in a message, and what is chosen below the message box. Returns PASS or the differences. */
(async () => {
  const bad = [], is = (n, a, b = true) => { const x = JSON.stringify(a), y = JSON.stringify(b); if (x !== y) bad.push(`${n}:\n  got  ${x}\n  want ${y}`); };
  const nap = ms => new Promise(r => setTimeout(r, ms)), until = async f => { for (let i = 0; i < 100 && !f(); i++) await nap(50); };
  while (ready === null && performance.now() < 20000) await nap(50);
  tab('chat'); const sent = [], real = ws.send; ws.send = x => sent.push(JSON.parse(x));

  // which model, how much effort, and whether to ask before edits
  const names = id => [...$(id).options].map(o => o.querySelector('span').textContent), pick = (id, v) => { $(id).value = v; $(id).dispatchEvent(new Event('change')); };
  on.caps({ skills: [], models: [{ value: 'default', name: 'Default', note: 'Opus', efforts: ['low', 'high', 'max'] }, { value: 'small', name: 'Haiku', note: 'Fast', efforts: [] }] });
  is('efforts of the model', [names('effort'), $('effort').hidden, $('effort').value], [['Standard', 'Low', 'High', 'Maximum'], false, '']);
  pick('effort', 'high'); pick('model', 'small'); is('a model without efforts', $('effort').hidden); pick('model', 'default'); is('the effort comes back', [$('effort').hidden, $('effort').value], [false, 'high']); pick('effort', '');
  is('the choices are shown', ['edits', 'model', 'effort'].map(i => $(i).querySelector('selectedcontent').innerText.trim()), ['Ask before edits', 'Default', 'Standard']);
  is('what is kept of the model', sent.filter(m => m.t === 'prefs').map(m => m.set), [{ effort: 'high' }, { model: 'small' }, { model: null }, { effort: null }]);
  // Code mode: the switch below the models, on at first
  const line = () => { const o = $('model').querySelector('[value=code-mode]') || [...$('model').options].at(-1); return [o.ariaLabel, o.querySelector('small').textContent, $('model').value, $('model').querySelector('selectedcontent').innerText.trim(), $('toast').textContent]; }, about = 'Better with a lot of data', was = $('toast').textContent;
  is('Code mode is on', line(), ['Code mode: on', about, 'default', 'Default', was]);
  pick('model', 'code-mode'); is('off, and the model stays', line(), ['Code mode: off', about, 'default', 'Default', 'Code mode is off']);
  session = 's1'; pick('model', 'code-mode'); is('a chat that has begun', line().at(-1), 'Code mode starts with your next new chat'); session = null;
  on.code({ old: true }); is('this chat has none', line()[1], 'From your next new chat'); on.code({ why: 'Needs Git for Windows on this computer' }); is('why not', line().slice(0, 2), ['Code mode: off', 'Needs Git for Windows on this computer']);
  pick('model', 'code-mode'); is('off: no reason', line()[1], about); pick('model', 'code-mode'); on.code({}); is('on again', line(), ['Code mode: on', about, 'default', 'Default', 'Code mode is on']);
  const web = () => { const o = [...$('model').options].at(-2); return [o.ariaLabel, o.querySelector('small').textContent]; };
  is('no browser at first', web(), ['Browser: off', 'Work on websites in Chrome']); pick('model', 'browser'); is('the browser is on, without Code mode', [...web(), ...line()], ['Browser: on', 'On for this chat', 'Code mode: off', 'Off while the browser is on', 'default', 'Default', 'Claude can use your browser in this chat']);
  pick('model', 'code-mode'); is('first the browser', line().at(-1), 'Switch the browser off first'); on.code({ browser: false }); is('a new chat has none', [web()[0], line()[0]], ['Browser: off', 'Code mode: on']);
  is('the server knows', sent.filter(m => m.t === 'browser').map(m => m.on), [true]);
  is('Code mode is kept', sent.splice(0).filter(m => m.set && 'code' in m.set).map(m => m.set.code), [false, true, false, true]);
  is('asks at first', [names('edits'), $('edits').value], [['Ask before edits', 'Accept all edits', 'Plan first'], 'ask']); pick('edits', 'accept');
  is('what is kept', sent.filter(m => m.t === 'prefs').map(m => m.set), [{ edits: 'accept' }]);
  const card = () => document.querySelector('#log .card'), ask = async safe => { const a = UI.approve({ title: 'Overwrite?', safe }); await nap(10); const c = !!card(); [...cards].forEach(x => x()); return [c, await a]; };
  is('outside a turn it still asks', await ask(true), [true, false]); busy = true;
  is('accept all: no card when Undo can bring it back', await ask(true), [false, true]); is('accept all: a card for what is gone for good', await ask(false), [true, false]);
  pick('edits', 'ask'); is('ask: always a card', await ask(true), [true, false]); finish(); clearLog(); sent.length = 0;

  // pictures: large ones become smaller, all of them get a small view
  const draw = (w, h, type = 'image/png') => new Promise(ok => { const c = Object.assign(document.createElement('canvas'), { width: w, height: h }); c.getContext('2d').fillRect(0, 0, w / 2, h); c.toBlob(b => ok(new File([b], 'image.' + type.split('/')[1], { type })), type); });
  const paste = (files, text) => { const d = new DataTransfer(); files.forEach(f => d.items.add(f)); if (text) d.setData('text/plain', text); const e = new ClipboardEvent('paste', { clipboardData: d, bubbles: true, cancelable: true }); input.dispatchEvent(e); return e.defaultPrevented; };
  const thumbs = () => document.querySelectorAll('#files .thumb:not(.loading)'), image = i => thumbs()[i].querySelector('img');
  is('nothing to send', $('send').disabled); is('cells from Excel stay text', [paste([await draw(9, 9)], 'a\tb'), thumbs().length], [false, 0]);
  is('a picture is taken', paste([await draw(3000, 1500)])); is('not to be sent while it loads', $('send').disabled); await until(() => thumbs().length); await until(() => image(0).naturalWidth);
  is('made smaller', [image(0).naturalWidth, image(0).naturalHeight, image(0).alt, $('send').disabled], [2000, 1000, 'image.png', false]);
  await Attach.add([new File(['a,b\n1,2'], 'Costs Nov “26”.csv', { type: 'text/csv' }), await draw(40, 30, 'image/jpeg')]); await until(() => image(2).naturalWidth);
  is('a file has its name', [thumbs().length, thumbs()[1].textContent, image(2).naturalWidth], [3, 'Costs Nov “26”.csv', 40]);
  thumbs()[2].querySelector('button').click(); is('taken away', thumbs().length, 2);
  await submit(''); const p = sent.find(m => m.t === 'prompt'); is('sent without text', [p?.text, p?.files.length, p?.files.every(f => /^[0-9a-f]{16}\/./.test(f)), thumbs().length], ['', 2, true, 0]);
  is('in the chat', [...document.querySelectorAll('#log .me .thumb')].map(t => t.querySelector('img')?.alt || t.textContent), ['image.png', 'Costs Nov “26”.csv']);
  is('the file is the same', await fetch('/attached/' + p.files[1].split('/').map(encodeURIComponent).join('/')).then(r => [r.status, r.headers.get('content-type').startsWith('image')]), [404, false]);  // only pictures are shown again
  showError('No connection'); finish(); [...document.querySelectorAll('#log .oops button')].find(b => b.textContent === 'Retry').click(); await nap(50); is('Retry sends them again', sent.filter(m => m.t === 'prompt').map(m => m.files.length), [2, 2]); finish(); clearLog();

  // an old chat shows them again. A picture that is gone by now has its name
  on.transcript({ messages: [{ role: 'user', text: 'See this', files: [{ name: 'image.png', id: p.files[0] }, { name: 'old.png', id: '0123456789abcdef/old.png' }] }] }); await until(() => document.querySelector('#log .thumb span'));
  is('in an old chat', [...document.querySelectorAll('#log .me .thumb')].map(t => t.querySelector('img')?.alt || t.textContent), ['image.png', 'old.png']); clearLog();

  // limits, and a drop anywhere
  const said = async files => { $('toast').textContent = ''; await Attach.add(files); return $('toast').textContent; };
  is('not a picture', await said([new File(['x'], 'broken.png', { type: 'image/png' })]), 'broken.png cannot be opened as a picture');
  is('too large', await said([new File([new Uint8Array(31e6)], 'film.mp4')]), 'film.mp4 is larger than 30 MB'); is('at most 10', [await said(Array.from({ length: 12 }, (_, i) => new File(['x'], i + '.txt'))), thumbs().length], ['A message can hold 10 files', 10]); Attach.take();
  const d = new DataTransfer(); d.items.add(new File(['x'], 'drop.txt')); const drop = new DragEvent('drop', { dataTransfer: d, bubbles: true, cancelable: true }); $('log').dispatchEvent(drop); await until(() => thumbs().length); is('dropped', [drop.defaultPrevented, thumbs()[0]?.textContent], [true, 'drop.txt']); Attach.take();
  is('only with the token of the page', (await fetch('/attach?name=a.png', { method: 'POST', body: 'x' })).status, 403);
  ws.send = real; return bad.length ? bad.join('\n') : 'PASS';
})()
