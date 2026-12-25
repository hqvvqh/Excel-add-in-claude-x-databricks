/* Dropdowns and calendars in the pane's own style, instead of the Windows ones. Uses el / btn / icon from app.js. */
const Pick = (() => {
  const MONTHS = 'January February March April May June July August September October November December'.split(' ');
  const two = n => String(n).padStart(2, '0');
  const iso = d => `${d.getFullYear()}-${two(d.getMonth() + 1)}-${two(d.getDate())}`;
  const dmy = s => String(s).replace(/^(\d{4})-(\d\d)-(\d\d)$/, '$3/$2/$1');
  const monthName = ym => `${MONTHS[ym.slice(5, 7) - 1]} ${ym.slice(0, 4)}`;
  const moveMonth = (ym, n) => iso(new Date(+ym.slice(0, 4), ym.slice(5, 7) - 1 + n, 1)).slice(0, 7);

  /* options: [value, text, note?]. A normal <select>, so keyboard and screen readers work as usual */
  function list(options, value, fn) {
    const s = el('select', 'pick', ...options.map(([v, t, note]) => { const o = el('option', '', el('span', '', t), note ? el('small', '', note) : null); o.value = v; return o; }));
    s.value = value; s.onchange = () => fn(s.value);
    const face = el('button'); face.type = 'button'; face.append(document.createElement('selectedcontent')); s.prepend(face);
    return s;
  }

  function calendar(anchor, value, byMonth, fn) {
    const now = new Date(), today = iso(now).slice(0, byMonth ? 7 : 10);
    let page = (value || today).slice(0, 7);
    const box = el('div', 'cal'); box.popover = 'auto';
    const done = v => { box.hidePopover(); anchor.focus(); fn(v); };
    const turn = n => { page = moveMonth(page, byMonth ? n * 12 : n); draw(); };
    const cell = (text, v, name) => {
      const b = btn(text, v === value ? 'on' : v === today ? 'now' : v > today ? 'later' : '', () => done(v));
      b.ariaLabel = name; b.ariaPressed = String(v === value); return b;
    };
    function draw() {
      const y = page.slice(0, 4), arrow = (n, name) => { const b = btn('', `icon ${n < 0 ? 'back' : 'next'}`, () => { turn(n); box.querySelector(n < 0 ? '.back' : '.next').focus(); }); b.ariaLabel = name; b.append(icon('down')); return b; };
      const what = byMonth ? 'year' : 'month', cells = [];
      if (byMonth) MONTHS.forEach((m, i) => cells.push(cell(m.slice(0, 3), `${y}-${two(i + 1)}`, `${m} ${y}`)));
      else {
        for (const d of ['Mo', 'Tu', 'We', 'Th', 'Fr', 'Sa', 'Su']) cells.push(el('small', '', d));
        const first = new Date(+y, page.slice(5) - 1, 1), n = new Date(+y, +page.slice(5), 0).getDate();
        for (let i = 1; i <= n; i++) cells.push(cell(String(i), `${page}-${two(i)}`, `${i} ${monthName(page)}`));
        cells[7].style.gridColumnStart = (first.getDay() + 6) % 7 + 1;
      }
      const quick = byMonth ? [['Last month', moveMonth(today, -1)], ['This month', today]]
        : [['Yesterday', iso(new Date(now.getFullYear(), now.getMonth(), now.getDate() - 1))], ['Today', today]];
      box.replaceChildren(el('div', 'cal-head', arrow(-1, `Previous ${what}`), el('b', '', byMonth ? y : monthName(page)), arrow(1, `Next ${what}`)),
        el('div', `cal-grid ${byMonth ? 'months' : 'days'}`, ...cells),
        el('div', 'cal-foot', ...quick.map(([t, v]) => btn(t, 'link', () => done(v)))));
    }
    box.onkeydown = e => {
      const step = { ArrowRight: 1, ArrowLeft: -1, ArrowDown: byMonth ? 4 : 7, ArrowUp: byMonth ? -4 : -7 }[e.key];
      const days = [...box.querySelectorAll('.cal-grid button')], i = days.indexOf(document.activeElement);
      if (!step || i < 0) return;
      e.preventDefault();
      if (days[i + step]) return days[i + step].focus();
      turn(Math.sign(step));
      const next = [...box.querySelectorAll('.cal-grid button')];
      next[step > 0 ? Math.min(i + step - days.length, next.length - 1) : Math.max(next.length + i + step, 0)].focus();
    };
    box.ontoggle = e => { if (e.newState === 'closed') { box.remove(); anchor.style.anchorName = ''; } };
    draw(); document.body.append(box);
    anchor.style.anchorName = '--cal'; box.showPopover();
    (box.querySelector('.on') || box.querySelector('.now') || box.querySelector('.cal-grid button')).focus();
  }

  function date(value, fn) {
    const b = btn(value ? dmy(value) : 'Choose a date', 'pick date', () => calendar(b, value, false, fn));
    b.append(icon('cal')); return b;
  }
  /* ‹ November 2026 › : one click for the next or previous month, click the name for a year at a glance */
  function month(value, fn) {
    const side = (n, name) => { const b = btn('', `icon ${n < 0 ? 'back' : 'next'}`, () => fn(moveMonth(value, n))); b.ariaLabel = name; b.append(icon('down')); return b; };
    const b = btn(monthName(value), 'name', () => calendar(b, value, true, fn)); b.append(icon('cal'));
    return el('div', 'month', side(-1, 'Previous month'), b, side(1, 'Next month'));
  }
  return { list, date, month, dmy, iso };
})();
