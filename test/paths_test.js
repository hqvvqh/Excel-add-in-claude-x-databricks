/* On /mock: files in the text of a message, as an icon and a name. Returns PASS or the differences. */
(async () => {
  const bad = [], is = (n, a, b = true) => { const x = JSON.stringify(a), y = JSON.stringify(b); if (x !== y) bad.push(`${n}:\n  got  ${x}\n  want ${y}`); };
  const nap = ms => new Promise(r => setTimeout(r, ms)), plain = s => s.replaceAll('\u2007\u2007', '#').replaceAll('\u00a0', ' ');  // #: the place of the icon
  tab('chat'); const sent = [], missing = ['C:\\x\\gone.xlsx'], real = ws.send;
  ws.send = x => { const m = JSON.parse(x); sent.push(m); if (m.op === 'exists') setTimeout(() => on.reply({ rid: m.rid, value: !missing.includes(m.path) }), 5); };
  const paste = text => { const d = new DataTransfer(); d.setData('text/plain', text); const e = new ClipboardEvent('paste', { clipboardData: d, bubbles: true, cancelable: true }); input.dispatchEvent(e); if (!e.defaultPrevented) type(text); return e.defaultPrevented; };
  const type = text => document.execCommand('insertText', false, text), key = k => { if (input.dispatchEvent(new KeyboardEvent('keydown', { key: k, bubbles: true, cancelable: true }))) document.execCommand(k === 'Delete' ? 'forwardDelete' : 'delete'); };
  const box = () => plain(input.value), fresh = text => { input.focus(); input.select(); document.execCommand('delete'); if (text) type(text); }, at = async (a, b = a, d) => { input.setSelectionRange(a, b, d); await nap(30); return [input.selectionStart, input.selectionEnd]; };
  const A = 'C:\\Users\\lan\\Desktop\\Bank guarantee.xlsx', B = 'D:\\Reports\\Nov\\Budget.xlsx', C = 'D:\\Reports\\Oct\\Budget.xlsx';

  // what the user sees, and what Claude reads
  fresh('compare '); is('a path is taken', paste(`"${A}"`)); type('with '); paste(B); type('please');
  is('names', box(), 'compare #Bank guarantee.xlsx with #Budget.xlsx please'); is('paths', Paths.full(input.value), `compare "${A}" with "${B}" please`);
  is('the same text with icons behind it', [$('typed').className, input.spellcheck, plain($('echo').textContent), $('echo').querySelectorAll('.fname .sign').length, $('echo').querySelector('.fname').title], ['on', false, box() + '\u200b', 2, A]);
  const r0 = $('echo').querySelectorAll('.fname')[1].getBoundingClientRect(), over = (x, y) => { input.dispatchEvent(new MouseEvent('mousemove', { clientX: x, clientY: y, bubbles: true })); return input.title; };
  is('the mouse on a name, and next to it', [over(r0.x + 20, r0.y + 8), over(r0.right + 8, r0.y + 8)], [B, '']);
  fresh(); paste(`"${B}"\r\n"${C}"`); is('two files with one name', [box(), Paths.full(input.value)], ['#Budget.xlsx, #Oct\\Budget.xlsx ', `"${B}", "${C}" `]);
  fresh(); paste('\\\\server\\share\\Plan 2027.pptx'); paste('C:\\Reports\\2026\\'); is('a server, and a folder', [box(), Paths.full(input.value)], ['#Plan 2027.pptx #2026 ', '"\\\\server\\share\\Plan 2027.pptx" "C:\\Reports\\2026\\" ']);
  fresh('in'); paste(A); document.execCommand('delete'); type('now'); is('words that touch it', Paths.full(input.value), `in "${A}" now`);
  for (const text of ['Open C:\\x\\a.xlsx or read_excel("C:\\x\\b.xlsx") or "C:\\x\\c.xlsx"', 'a\tb\r\n1\t2', 'C:\\', '"Net sales"', 'https://example.com/a.xlsx']) { fresh(); is(`stays text: ${text}`, [paste(text), $('typed').className, input.spellcheck, $('echo').textContent], [false, '', true, '']); }
  fresh('see '); paste('"C:\\x\\gone.xlsx"'); type('now'); await nap(30); is('no such file: the path again', [box(), input.selectionStart], ['see "C:\\x\\gone.xlsx" now', 24]);

  // a name is one thing
  fresh('ab '); paste(A); type('cd'); const from = 3, to = 24;
  await at(to); key('Backspace'); is('Backspace', box(), 'ab  cd'); document.execCommand('undo'); is('undo', box(), 'ab #Bank guarantee.xlsx cd');
  await at(from); key('Delete'); is('Delete', box(), 'ab  cd'); document.execCommand('undo');
  const ctrl = (k, p) => { input.setSelectionRange(p, p); input.dispatchEvent(new KeyboardEvent('keydown', { key: k, ctrlKey: true, bubbles: true })); return [input.selectionStart, input.selectionEnd]; };
  is('Ctrl+Backspace after the space, and on a word that touches it', [ctrl('Backspace', to + 1), (fresh('ab '), paste(A), document.execCommand('delete'), type('with '), ctrl('Backspace', to + 5))], [[from, to + 1], [to, to + 5]]);
  is('Ctrl+Delete', [ctrl('Delete', from - 1), ctrl('Delete', 0)], [[from - 1, to], [0, 0]]); fresh('ab '); paste(A); type('cd');
  const press = k => input.dispatchEvent(new KeyboardEvent('keydown', { key: k, bubbles: true })), click = () => input.dispatchEvent(new PointerEvent('pointerdown', { bubbles: true }));
  press('ArrowRight'); await at(from); is('to the right', await at(from + 1), [to, to]); is('to the left', await at(to - 1), [from, from]);
  is('with Shift', await at(from, from + 1, 'forward'), [from, to]); is('and back', await at(from, to - 1, 'forward'), [from, from]); is('from the right', [await at(to), await at(to - 1, to, 'backward')], [[to, to], [from, to]]);
  click(); is('a click', [await at(from + 4), await at(to - 4), await at(from + 2)], [[from, from], [to, to], [from, from]]);
  const copied = (type, node) => { const d = new DataTransfer(), e = new ClipboardEvent(type, { clipboardData: d, bubbles: true, cancelable: true }); node.dispatchEvent(e); return d.getData('text/plain'); };
  input.select(); is('cut: the path', [copied('cut', input), box()], [`ab "${A}" cd`, '']); paste(`ab "${A}" cd`); is('and back in the box', box(), 'ab #Bank guarantee.xlsx cd');

  // sent, waiting, back in the box, and an old chat
  const last = () => [...document.querySelectorAll('#log .me')].at(-1); sent.length = 0; fresh('copy '); paste(A); $('composer').requestSubmit(); await nap(50);
  is('sent with the path', sent.filter(m => m.t === 'prompt').map(m => m.text), [`copy "${A}"`]); is('in the chat', [plain(last().textContent), last().querySelector('.fname').title, input.value, $('typed').className], ['copy #Bank guarantee.xlsx', A, '', '']);
  const r = document.createRange(); r.selectNodeContents(last()); getSelection().removeAllRanges(); getSelection().addRange(r); is('copied from the chat', copied('copy', last()), `copy "${A}"`); getSelection().removeAllRanges();
  fresh('then '); paste(B); $('composer').requestSubmit(); await nap(50); const row = document.querySelector('.wait p'); is('while it waits', [plain(row.textContent), row.querySelectorAll('.sign').length], ['then #Budget.xlsx', 1]);
  const id = sent.findLast(m => m.t === 'prompt').id; putBack(Shelf.back([id])); is('back in the box', [box(), Paths.full(input.value)], ['then #Budget.xlsx', `then "${B}"`]); finish(); clearLog(); fresh();
  on.transcript({ messages: [{ role: 'user', text: `Read "${C}" and "C:\\x\\Terms.docx".`, files: [] }] }); is('an old chat', plain(last().textContent), 'Read #Oct\\Budget.xlsx and #Terms.docx.'); clearLog();

  // every kind has its own icon, also the files that are attached
  const look = (n, folder) => { const s = Paths.sign(n, folder); return s.style.color + s.innerHTML; }, kinds = ['a.xlsx', 'a.csv', 'a.docx', 'a.pptx', 'a.pdf', 'a.png', 'a.txt'];
  is('kinds', new Set([...kinds.map(n => look(n)), look('2026', true)]).size, 8); is('one look for a kind', [look('B.XLSM') === look('a.xls'), look('a.sql') === look('a.txt'), look('LICENSE') === look('a.txt')], [true, true, true]);
  Attach.put([{ name: 'Prices.xlsx', id: '0/1' }]); is('attached', [$('files').querySelector('.sign').style.color, $('files').textContent], [Paths.sign('a.xlsx').style.color, 'Prices.xlsx']); Attach.take();
  ws.send = real; return bad.length ? bad.join('\n') : 'PASS';
})()
