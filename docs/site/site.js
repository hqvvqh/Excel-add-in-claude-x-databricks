/* The cells in the sky light up around the mouse */
const sky = document.querySelector('.sky').style;
addEventListener('pointermove', e => { sky.setProperty('--x', e.clientX + 'px'); sky.setProperty('--y', e.clientY + 'px'); }, { passive: true });

/* Excel, Claude and Databricks float freely around the title, never in the same way. Behind the text they are far away: small and faint. Now and then they meet at the top and become the add-in */
const orbit = document.querySelector('.orbit'), still = matchMedia('(prefers-reduced-motion: reduce)').matches;
if (orbit) {
  const [cells, ...spans] = orbit.querySelectorAll(':scope > :is(b, span)'), whole = orbit.querySelector('img'), texts = [...orbit.parentElement.children].filter(e => e !== orbit);
  const random = (from, to) => from + Math.random() * (to - from), soft = x => x * x * (3 - 2 * x), upTo1 = x => Math.min(1, Math.max(0, x));
  const logos = spans.map((el, i) => ({ el, i }));
  let phase = 'beside', t = 0, wait = 1.5, last = 0, seen = true, box, size, rects;
  const beside = l => (l.i - 1) * size * 1.14;
  const behind = (x, y) => soft(upTo1(Math.max(0, ...rects.map(([left, right, top, bottom]) => Math.min(x - left, right - x, y - top, bottom - y))) / (size * .5))); /* 0: beside the text, 1: behind it */
  const measure = () => {
    const o = orbit.getBoundingClientRect(), mid = o.left + o.width / 2; size = spans[0].offsetWidth; box = { w: o.width / 2 - size * .16, h: o.height };
    rects = texts.map(e => e.getBoundingClientRect()).filter(r => r.width).map(r => [r.left - mid - size * .45, r.right - mid + size * .45, r.top - o.top - size * .4, r.bottom - o.top + size * .4]);
  };

  /* A logo follows one curve after the other: from its place and speed to the next place and speed, in `time` seconds */
  const on = (c, at) => {
    const s = upTo1((at - c.start) / c.time), a = s * s * (3 - 2 * s), b = s * (1 - s) ** 2 * c.time, d = s * s * (s - 1) * c.time;
    return { x: c.x + (c.toX - c.x) * a + c.vx * b + c.toVx * d, y: c.y + (c.toY - c.y) * a + c.vy * b + c.toVy * d, z: c.z + (c.toZ - c.z) * a };
  };
  const plan = (l, home) => { /* tries some curves, and takes the one that stays most beside the text, in sight and away from the others */
    const from = l.curve ? { ...on(l.curve, t), vx: l.curve.toVx, vy: l.curve.toVy } : { x: beside(l), y: 0, z: 1, vx: 0, vy: 0 }; let least = Infinity, best;
    for (let n = 0; n < 40; n++) {
      const toX = home ? beside(l) : random(-box.w, box.w), toY = home ? 0 : random(0, box.h), far = Math.hypot(toX - from.x, toY - from.y), speed = random(70, 170) * Math.max(.35, Math.min(1, box.w / 670)), way = Math.atan2(toY - from.y, toX - from.x) + random(-1.4, 1.4);
      const c = { ...from, start: t, time: Math.max(1.6, far / speed), toX, toY, toZ: home ? 1 : random(.75, 1.2), toVx: home ? 0 : Math.cos(way) * speed, toVy: home ? 0 : Math.sin(way) * speed };
      let cost = random(0, 1.5) + (!home && far < size * 2 ? 4 : 0), was = from;
      for (let k = 1; k <= 10; k++) {
        const at = t + c.time * k / 10, p = on(c, at);
        cost += behind(p.x, p.y) + (Math.max(0, Math.abs(p.x) - box.w, -p.y, p.y - box.h) / size) * 6 + Math.max(0, Math.hypot(p.x - was.x, p.y - was.y) / c.time * 10 - 210) / 30;
        for (const o of logos) if (o !== l && o.curve) { const q = on(o.curve, at); cost += 5 * Math.max(0, 1.4 - Math.hypot(p.x - q.x, p.y - q.y) / size); }
        was = p;
      }
      if (cost < least) { least = cost; best = c; }
    }
    l.curve = best; l.home = home;
  };

  /* beside: next to each other, merge, one: the add-in, open: next to each other again, free: around the title and back */
  const next = { beside: ['merge', .8], merge: ['one', 3], one: ['open', .8], open: ['free'], free: ['beside', 1.5] };
  const go = () => {
    const [name, time] = next[phase]; phase = name; t = 0; wait = time || random(16, 26);
    for (const l of logos) l.curve = null;
    if (phase === 'free') logos.forEach(l => plan(l));
  };
  const draw = dt => {
    t += dt; const free = phase === 'free', done = upTo1(t / wait);
    if (free) for (const l of logos) if (t >= l.curve.start + l.curve.time && !l.home) plan(l, t > wait);
    const apart = phase === 'merge' ? 1 - soft(done) : phase === 'open' ? soft(done) : +(phase !== 'one'), one = phase === 'one' ? upTo1(t / .4) : phase === 'open' ? upTo1(1 - t / .4) : 0;
    for (const l of logos) {
      const { x, y, z } = free ? on(l.curve, t) : { x: beside(l) * apart, y: 0, z: 1 }, deep = free ? behind(x, y) : 0, scale = z * (1 - .3 * deep);
      l.el.style.transform = `translate(${x}px, ${y}px) scale(${scale})`; l.el.style.opacity = (1 - one) * (1 - .6 * deep); l.el.style.zIndex = Math.round(scale * 10);
    }
    whole.style.opacity = cells.style.opacity = one; whole.style.transform = `scale(${.7 + .4 * soft(one)})`; cells.style.transform = `scale(${phase === 'one' ? .4 + .6 * soft(upTo1(t / 1.2)) : 1})`;
    if (free ? logos.every(l => l.home && t >= l.curve.start + l.curve.time) : t > wait) go();
  };
  const step = now => { draw(Math.min(50, now - last) / 1000); last = now; if (seen) requestAnimationFrame(step); };
  new ResizeObserver(() => { measure(); if (phase === 'free') { phase = 'beside'; t = 0; wait = 1.5; } draw(0); }).observe(orbit.parentElement);
  if (!still) new IntersectionObserver(([e]) => { const was = seen; seen = e.isIntersecting; if (seen && (!was || !last)) requestAnimationFrame(now => { last = now; step(now); }); }).observe(orbit);
}

/* The home pages */
const film = document.querySelector('video'), reel = document.querySelector('.reel');
if (film) {
  if (still) { film.autoplay = false; film.pause(); }
  if (!/Windows/.test(navigator.userAgent)) document.querySelector('.other').hidden = false;
  document.querySelectorAll('.top button').forEach((b, i) => b.addEventListener('click', () => reel.scrollBy({ left: (i ? 1 : -1) * (reel.firstElementChild.offsetWidth + 28) })));
  /* A download starts, and the page goes on to what comes next: without Unblock, Windows stops the file */
  document.querySelector('.hero [data-get]').addEventListener('click', () => setTimeout(() => document.getElementById('install').scrollIntoView(), 400));
}
