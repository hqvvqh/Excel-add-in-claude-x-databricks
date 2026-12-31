/* The cells in the sky light up around the mouse */
const sky = document.querySelector('.sky').style;
addEventListener('pointermove', e => { sky.setProperty('--x', e.clientX + 'px'); sky.setProperty('--y', e.clientY + 'px'); }, { passive: true });

/* Excel, Claude and Databricks go around the title, meet at the top and become the add-in. One round takes 42 seconds, and the page starts where they meet */
const orbit = document.querySelector('.orbit'), still = matchMedia('(prefers-reduced-motion: reduce)').matches;
if (orbit) {
  const [cells, ...logos] = orbit.querySelectorAll(':scope > :is(b, span)'), whole = orbit.querySelector('img');
  const part = (t, from, to) => Math.min(1, Math.max(0, (t - from) / (to - from))), soft = x => x * x * (3 - 2 * x);
  const steady = x => x < .15 ? x * x / .255 : x > .85 ? 1 - (1 - x) ** 2 / .255 : (x - .075) / .85;
  let t = 36, last = 0, seen = true, box;
  const draw = () => {
    const beside = logos[0].offsetWidth * 1.14 / (box.width / 2), apart = soft(part(t, 2, 13)) - soft(part(t, 25, 36));
    const gap = beside * (soft(part(t, 0, 1)) - soft(part(t, 37.6, 38.4))) + (Math.PI * 2 / 3 - beside) * apart, one = part(t, 38.1, 38.5) - part(t, 41.6, 42);
    logos.forEach((logo, i) => {
      const at = Math.PI * 2 * steady(part(t, 1, 37)) + (i - 1) * gap - Math.PI / 2, low = Math.sin(at) + 1;
      logo.style.transform = `translate(${Math.cos(at) * box.width / 2}px, ${low * Math.min(1, apart * 5) * box.height / 2}px) scale(${1 + .08 * low})`; logo.style.zIndex = Math.round(low * 9);
      logo.style.opacity = 1 - one;
    });
    whole.style.opacity = one; whole.style.transform = `scale(${.7 + .4 * soft(one)})`;
    cells.style.opacity = one; cells.style.transform = `scale(${.4 + .6 * soft(part(t, 38.1, 39.4))})`;
  };
  const step = now => { t = (t + Math.min(50, now - last) / 1000) % 42; last = now; draw(); if (seen) requestAnimationFrame(step); };
  new ResizeObserver(() => { box = { width: orbit.clientWidth, height: orbit.clientHeight }; draw(); }).observe(orbit);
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
