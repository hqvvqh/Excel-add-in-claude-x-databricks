/* How this computer is doing: a line above the message box when its memory runs full, and a part of Settings. The server looks every few seconds (server/computer.py). Uses helpers from app.js. */
const Computer = (() => {
  const strip = $('computer'), part = el('section', ''), gb = n => `${n.toFixed(1)} GB`;
  let now = null, hid = '', shown = '', freed = 0, timer;  // hid: the level at which the user closed the line. freed: the clock of the line that says what was closed

  const rows = n => el('div', 'use', ...now.programs.slice(0, n).map(p => el('div', '', el('span', '', p.name), el('span', '', gb(p.gb)))));
  const closeIdle = cls => now.idle ? btn(`Close ${now.idle} idle chat${now.idle > 1 ? 's' : ''}`, cls, e => { e.target.disabled = true; send({ t: 'close_idle' }); }) : null;

  /* New numbers, and the cursor stays on the button where it was */
  function swap(box, ...kids) {
    const all = () => [...box.querySelectorAll('button, input')], at = all().indexOf(document.activeElement);
    box.replaceChildren(...kids.filter(Boolean)); if (at >= 0) all()[at]?.focus();
  }
  function draw() {
    const level = !now || prefs?.memory_full === false ? '' : now.level;
    if (!level) hid = '';
    if (freed) return;
    const show = level && level !== hid && !(level === 'high' && hid === 'full') ? level : '';
    strip.hidden = !show; strip.className = show;
    strip.role = show && show !== shown ? (show === 'full' ? 'alert' : 'status') : null;  // read aloud once, not at every new number
    shown = show;
    if (!show) return strip.replaceChildren();
    const hide = () => { hid = level; draw(); input.focus(); };
    if (show === 'high') {
      const x = btn('', 'icon', hide); x.title = x.ariaLabel = 'Hide'; x.append(icon('x'));
      swap(strip, icon('pc'), el('span', '', `Memory is ${now.percent}% full. Excel may get slow. `, btn('Details', 'link', () => { Settings.open(); part.scrollIntoView(); })), x);
    } else swap(strip, icon('warn'), el('div', '', el('b', '', `Memory is ${now.percent}% full. Excel can freeze.`), el('p', '', 'Save this workbook, then close what you do not need.')),
      rows(3), el('div', 'acts', closeIdle('btn main'), btn('Hide', 'btn', hide)));
  }

  /* ---------- in Settings ---------- */
  const meter = (name, percent, text) => { const m = el('meter'); m.max = 100; m.high = 85; m.value = percent; m.ariaLabel = name; return el('div', 'meter', el('span', '', name), el('small', '', text), m); };
  function fill() {
    part.hidden = !now; if (!now) return;
    const say = el('input'); say.type = 'checkbox'; say.checked = prefs?.memory_full !== false; say.onchange = () => { setPrefs({ memory_full: say.checked }); draw(); };
    const top = now.most?.percent ? el('small', '', `Highest today: memory ${now.most.percent}% at ${now.most.at}.`) : null;
    swap(part, el('h2', '', 'This computer'), meter('Memory', now.percent, `${now.used.toFixed(1)} of ${now.total} GB`), meter('Processor', now.processor, `${now.processor}%`), rows(5), top, closeIdle('btn'),
      el('label', 'tick', say, el('span', '', 'Tell me when memory is nearly full')));
  }
  /* The part of Settings, up to date for as long as that is open */
  function section() {
    clearInterval(timer);
    const ask = () => { if ($('settings').hidden) clearInterval(timer); else send({ t: 'computer' }); };
    timer = setInterval(ask, 3000); ask(); fill(); return part;
  }

  on.computer = m => { now = m; draw(); if (!$('settings').hidden) fill(); };
  on.closed_idle = m => {
    clearTimeout(freed); strip.hidden = false; strip.className = 'good'; strip.role = 'status'; shown = '';
    strip.replaceChildren(icon('check'), el('span', '', m.count ? `${m.count} idle chat${m.count > 1 ? 's' : ''} closed. ${m.count > 1 ? 'They open' : 'It opens'} again when you write in ${m.count > 1 ? 'them' : 'it'}.` : 'There was no idle chat to close.'));
    freed = setTimeout(() => { freed = 0; draw(); }, 8000); send({ t: 'computer' });
  };
  /* Loading data is what fills the memory, so the line is also there on the tabs with auto tables */
  const move = to => (to === 'chat' ? $('composer') : $('data')).before(strip);
  return { section, move };
})();
