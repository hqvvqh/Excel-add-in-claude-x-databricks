/* The cells in the sky light up around the mouse */
const sky = document.querySelector('.sky').style;
addEventListener('pointermove', e => { sky.setProperty('--x', e.clientX + 'px'); sky.setProperty('--y', e.clientY + 'px'); }, { passive: true });

/* The home pages */
const film = document.querySelector('video'), reel = document.querySelector('.reel');
if (film) {
  if (matchMedia('(prefers-reduced-motion: reduce)').matches) { film.autoplay = false; film.pause(); }
  if (!/Windows/.test(navigator.userAgent)) document.querySelector('.other').hidden = false;
  document.querySelectorAll('.top button').forEach((b, i) => b.addEventListener('click', () => reel.scrollBy({ left: (i ? 1 : -1) * (reel.firstElementChild.offsetWidth + 28) })));
  /* A download starts, and the page goes on to what comes next: without Unblock, Windows stops the file */
  document.querySelector('.hero [data-get]').addEventListener('click', () => setTimeout(() => document.getElementById('install').scrollIntoView(), 400));
}
