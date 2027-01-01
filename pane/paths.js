/* Files in the text of a message. Explorer copies the path of a file with Ctrl+Shift+C; here the user sees an icon and the name instead, in the message box and in the chat.
   Only what is shown is different: the text of a message always has the full path in quotes, and that is what Claude reads. Uses helpers from app.js. */
const Paths = (() => {
  const GAP = '\u2007\u2007';  // two spaces that never break: the place of the icon
  const PATH = String.raw`(?:[A-Za-z]:|\\\\[^\\/:*?"<>|\r\n]+)(?:\\[^\\/:*?"<>|\r\n]+)+\\?`;
  const QUOTED = new RegExp(`(?<!\\S)"(${PATH})"(?![^\\s,.;:!?)])`, 'g'), ALONE = new RegExp(`^(?:"(${PATH})"|(${PATH}))$`);
  const names = new Map(), gone = new Set();  // what stands in the message box -> the path. Paths where there is no file

  /* ---------- icons: our own, for the message box, the chat and attached files ---------- */
  const X = 'M3.3 8.5l3.4 3.3M6.7 8.5l-3.4 3.3', W = 'M2.7 8.5l1.1 3.3L5 9.4l1.2 2.4 1.1-3.3', P = 'M4 12V8.5h1.3a1.05 1.05 0 010 2.1H4';  // letters as lines: no text that is copied along
  const PDF = 'M1.6 12V8.6h1.1a.95.95 0 010 1.9H1.6M4.7 8.6V12h.8c1 0 1.6-.7 1.6-1.7s-.6-1.7-1.6-1.7zM8.7 12V8.6h2M8.7 10.3h1.6', CSV = 'M3.5 9.2c-.3-.4-.7-.6-1.1-.6-.7 0-1.2.7-1.2 1.7s.5 1.7 1.2 1.7c.4 0 .8-.2 1.1-.6M7 9c-.3-.3-.6-.4-1-.4-.6 0-1 .3-1 .8 0 1.2 2.1.6 2.1 1.8 0 .5-.5.8-1.1.8-.4 0-.8-.1-1.1-.4M8.4 8.6L9.6 12l1.2-3.4';
  const label = (d, wide) => `<rect x="${wide ? 0 : 1}" y="6.7" width="${wide ? 12 : 8}" height="7" rx="1.4" fill="currentColor" stroke="none"/><path d="${d}" stroke="#fff"/>`;
  const PAGE = '<path d="M4.2 1h5.6L14 5.2v8.6c0 .7-.5 1.2-1.2 1.2H4.2C3.5 15 3 14.5 3 13.8V2.2C3 1.5 3.5 1 4.2 1z" fill="#fff"/><path d="M9.8 1v3c0 .7.5 1.2 1.2 1.2h3"/>';
  const FOLDER = ['#C48A1E', '<path d="M1.5 4.2c0-.7.5-1.2 1.2-1.2h3.2l1.5 1.6h5.9c.7 0 1.2.5 1.2 1.2v6.2c0 .7-.5 1.2-1.2 1.2H2.7c-.7 0-1.2-.5-1.2-1.2z" fill="currentColor"/>'];
  const KINDS = [[/\.(xls[xmb]?|xlt[xm]?)$/i, '#1E7B4A', label(X)], [/\.(csv|tsv)$/i, '#1E7B4A', label(CSV, true)], [/\.(doc|dot)[xm]?$/i, '#2B5EA8', label(W)], [/\.(ppt|pot|pps)[xm]?$/i, '#C4532D', label(P)], [/\.pdf$/i, '#B3322B', label(PDF, true)],
    [/\.(png|jpe?g|gif|webp|bmp|svg|tiff?|heic)$/i, '#7A5BA6', '<path d="M5 12.6l2.5-3.3 1.7 2 1-1.2 1.9 2.5z" fill="currentColor"/>'], [/\.\w{1,8}$/, '#6E6C65', '<path d="M5.6 8.4h5.8M5.6 10.4h5.8M5.6 12.4h3.6"/>']];
  function sign(name, folder) {
    const s = document.createElementNS('http://www.w3.org/2000/svg', 'svg'), kind = KINDS.find(([is]) => is.test(name)), [color, lines] = kind ? [kind[1], PAGE + kind[2]] : folder ? FOLDER : [KINDS.at(-1)[1], PAGE + KINDS.at(-1)[2]];
    s.setAttribute('viewBox', '0 0 16 16'); s.setAttribute('class', 'sign'); s.ariaHidden = 'true'; s.style.color = color; s.innerHTML = lines;
    return s;
  }

  /* ---------- path <-> name ---------- */
  /* Two files with the same name: the second one has its folder in front */
  function name(path) {
    const parts = path.split('\\').filter(Boolean);
    for (let n = 1; ; n++) {
      const s = GAP + parts.slice(-n).join('\\').replaceAll(' ', '\u00a0'), other = names.get(s);
      if (!other) names.set(s, path);
      if (!other || other.toLowerCase() === path.toLowerCase() || n >= parts.length) return s;
    }
  }
  const find = () => new RegExp([...names.keys()].sort((a, b) => b.length - a.length).map(s => s.replace(/[.*+?^${}()|[\]\\]/g, '\\$&')).join('|') || '(?!)', 'g');
  const marks = () => [...input.value.matchAll(find())].map(m => ({ from: m.index, to: m.index + m[0].length, path: names.get(m[0]) }));
  const full = text => text.replace(find(), (s, at, all) => `${/\S$/.test(all.slice(0, at)) ? ' ' : ''}"${names.get(s)}"${/^[^\s,.;:!?)]/.test(all.slice(at + s.length)) ? ' ' : ''}`);
  const short = text => text.replace(QUOTED, (s, path) => gone.has(path) ? s : name(path));

  /* ---------- what the user sees ---------- */
  function draw(text) {
    const out = []; let at = 0;
    for (const m of text.matchAll(find())) {
      const n = el('span', 'fname', sign(m[0], true), m[0]); n.title = names.get(m[0]);
      out.push(text.slice(at, m.index), n); at = m.index + m[0].length;
    }
    return [...out, text.slice(at)];
  }
  const show = text => draw(short(text));
  /* A message box holds text only. So as soon as a name is in it, its letters are see-through, and the same text with the icons lies exactly behind it */
  const echo = $('echo');
  function box() {
    const on = marks().length > 0;
    $('typed').classList.toggle('on', on); input.spellcheck = !on;  // no red lines under the name of a file
    echo.replaceChildren(...on ? [...draw(input.value), '\u200b'] : []);  // the last one: an empty line at the end counts too
    echo.style.width = input.clientWidth + 'px'; echo.scrollTop = input.scrollTop;  // without the scroll bar
  }
  input.addEventListener('scroll', () => { echo.scrollTop = input.scrollTop; });
  input.addEventListener('mousemove', e => {  // the names lie behind the box, so the box says where a file is
    const over = [...echo.children].find(n => [...n.getClientRects()].some(r => e.clientX >= r.left && e.clientX < r.right && e.clientY >= r.top && e.clientY < r.bottom));
    if (input.title !== (over?.title || '')) input.title = over?.title || '';
  });

  /* ---------- in the message box ---------- */
  input.addEventListener('paste', e => {
    const text = e.clipboardData.getData('text/plain'), found = text.trim().split(/\r?\n/).map(l => ALONE.exec(l.trim())).map(m => m?.[1] || m?.[2]), only = found.every(Boolean);
    // a path in a longer text stays as it is, unless it was cut from this box
    const put = only ? found.map(name).join(', ') + ' ' : text.replace(QUOTED, (s, path) => [...names.values()].includes(path) && !gone.has(path) ? name(path) : s);
    if (put === text) return;
    e.preventDefault(); document.execCommand('insertText', false, put);  // so that Ctrl+Z works
    if (only) for (const path of new Set(found)) call('exists', { path }).then(yes => yes || back(path), () => {});
  });
  /* There is no such file: the user sees the path again */
  function back(path) {
    gone.add(path);
    for (const m of marks().reverse()) if (m.path === path) input.setRangeText(`"${path}"`, m.from, m.to, 'preserve');
    sync();
  }
  /* A name is one thing: Backspace and Delete take all of it, and the cursor does not stop in it */
  input.addEventListener('keydown', e => {
    outside();  // keys can come faster than selectionchange
    const at = input.selectionStart, left = e.key === 'Backspace';
    if (!left && e.key !== 'Delete' || at !== input.selectionEnd) return;
    const all = marks(), m = left ? all.findLast(m => m.to <= at) : all.find(m => m.from >= at);
    if (!m) return;
    const between = left ? input.value.slice(m.to, at) : input.value.slice(at, m.from), word = e.ctrlKey && (left ? /^\S+\s*$/ : /^\s*\S+$/).test(between);
    if (!between || e.ctrlKey && !between.trim()) input.setSelectionRange(left ? m.from : at, left ? at : m.to);
    else if (word) input.setSelectionRange(left ? m.to : at, left ? at : m.from);  // with Ctrl: the word that touches the name, and not a part of the name too
  });
  let was = 0, mouse = false;  // where the cursor was, and what moved it last
  document.addEventListener('pointerdown', () => { mouse = true; }); document.addEventListener('keydown', () => { mouse = false; }, true);
  function outside() {
    if (document.activeElement !== input) return;
    const { selectionStart: a, selectionEnd: b, selectionDirection: d } = input, all = marks(), in_ = p => all.find(m => p > m.from && p < m.to);
    const [moving, other] = d === 'backward' ? [a, b] : [b, a], m = in_(moving), o = in_(other);
    const moves = !m ? moving : !mouse && was === m.from ? m.to : !mouse && was === m.to ? m.from : moving - m.from < m.to - moving ? m.from : m.to;  // over the name, or to the nearest side after a click
    const stays = a === b ? moves : !o ? other : d === 'backward' ? o.to : o.from;
    was = moves;
    const from = Math.min(moves, stays), to = Math.max(moves, stays);
    if (from !== a || to !== b) input.setSelectionRange(from, to, moves < stays ? 'backward' : 'forward');
  }
  document.addEventListener('selectionchange', outside);
  /* Elsewhere the path is worth more than the name */
  for (const type of ['copy', 'cut']) document.addEventListener(type, e => {
    const own = e.target === input, text = own ? input.value.slice(input.selectionStart, input.selectionEnd) : String(getSelection()), all = full(text);
    if (all === text) return;
    e.preventDefault(); e.clipboardData.setData('text/plain', all);
    if (own && type === 'cut') document.execCommand('delete');
  });
  return { sign, full, short, show, box };
})();
