/* New versions of the add-in. The assistant finds, downloads and installs them. Here the user reads what is new, decides, and sees how far it is */
const Update = (() => {
  const page = $('update'), MB = n => (n / 1e6).toFixed(1);
  let now = {}, from = 0, clock, late = false;
  const running = () => !late && (now.state === 'downloading' || now.state === 'installing');
  const offer = () => now.latest && (!now.state || now.state === 'waiting');
  const ask = more => send({ t: 'version', ...more });
  const end = () => { page.hidden = true; send({ t: 'update_end' }); };
  const close = () => { page.hidden = true; if (now.state === 'failed') end(); };
  const open = () => { page.hidden = false; draw(); page.querySelector('.btn, .icon')?.focus(); };
  const stage = (n, state, title, text) => el('li', state, el('span', 'mark', state === 'done' ? icon('check') : n), el('div', '', el('b', '', title), text ? el('small', '', text) : null));

  function about() {
    const news = el('div', 'reply'); news.innerHTML = markdown(now.latest?.notes || '');
    return [el('p', '', `You have ${now.version}. Version ${now.latest.version} came out on ${new Date(now.latest.date).toLocaleDateString('en-GB', { day: 'numeric', month: 'long', year: 'numeric' })}.`), news];
  }
  function draw() {
    const x = btn('', 'icon', close), t = Math.floor((Date.now() - from) / 1000), v = now.latest?.version; x.ariaLabel = 'Close'; x.append(icon('x'));
    const show = (title, ...kids) => page.replaceChildren(el('div', 'data-head', el('h1', '', title), running() ? null : x), ...kids);
    if (running()) {
      const get = now.state === 'downloading', size = now.latest?.size, bar = el('i'); bar.style.width = `${get ? size ? 45 * now.got / size : 0 : 45 + 50 * (1 - Math.exp(-t / 10))}%`;  // nobody knows how long the installation takes: ever slower
      show(`Updating to ${now.to}`, el('div', 'track', bar), el('ol', 'setup', get ? stage('1', '', 'Downloading', size ? `${MB(now.got)} of ${MB(size)} MB` : '') : stage('1', 'done', 'Downloaded and checked'),
        stage('2', get ? 'wait' : '', 'Installing', get ? '' : `${Math.floor(t / 60)}:${String(t % 60).padStart(2, '0')}`)), el('small', '', 'You can go on working in Excel. This pane comes back by itself.'));
    } else if (now.state === 'waiting') {
      show('New version', ...about(), el('p', '', `It installs by itself when you close Excel. ${now.excel ? 'There is no hurry: close Excel when it suits you.' : 'Or do it now: it takes about half a minute.'} Your chats, settings and auto tables stay as they are.`),
        el('div', 'acts', ...now.excel ? [btn('OK', 'btn main', close)] : [btn('Update now', 'btn main', go), btn('Later', 'link', close)], prefs?.updates ? null : btn('Cancel this update', 'link', end)));
    } else if (now.state === 'failed') {
      show('New version', el('p', 'oops', `The update did not work. You still have version ${now.version}, and it works as before.`), el('p', '', now.error),
        el('div', 'acts', now.latest ? btn('Try again', 'btn main', go) : null, btn('Close', 'link', end)), now.log ? el('details', '', el('summary', '', 'Show details'), el('pre', '', now.log)) : null);
    } else if (v) {
      show('New version', ...about(),
        ...now.clone ? [el('p', '', 'This folder is a Git clone, so you update it yourself: close Excel, run git pull, then double-click Install.')]
          : [el('p', '', 'This takes about half a minute. Your chats, settings and auto tables stay as they are.'), el('div', 'acts', btn('Update now', 'btn main', go), btn('Later', 'link', close))]);
    } else page.hidden = true;
  }
  const go = () => { if (now.state !== 'waiting') { now = { ...now, state: 'downloading', to: now.latest.version, got: 0 }; draw(); } send({ t: 'update' }); };

  /* the line above the message box, and the dot on the button of the settings when there is something to decide */
  function hint() {
    const x = btn('', 'icon', () => setPrefs({ news_hidden: now.latest.version })); x.ariaLabel = 'Close'; x.append(icon('x'));
    $('btn-settings').classList.toggle('new', !!now.latest && !now.state);
    $('news').hidden = !offer() || !prefs || prefs.news_hidden === now.latest.version;
    if (!$('news').hidden) $('news').replaceChildren(el('span', '', el('b', '', `Version ${now.latest.version}`), now.state ? ' installs when you close Excel' : ' is ready'), btn(now.state ? 'What is new' : 'See what is new', 'link', open), x);
  }
  /* for the page with the settings */
  function row() {
    const tell = el('input'); tell.type = 'checkbox'; tell.checked = prefs.updates; tell.onchange = () => { setPrefs({ updates: tell.checked }); if (tell.checked) ask(); else if (now.state === 'waiting') end(); };
    return [`You have ${now.version}.${now.state === 'waiting' ? ` Version ${now.to} installs when you close Excel.` : offer() ? ` Version ${now.latest.version} is ready.` : now.said ? ` ${now.said}` : ''}`,
      el('div', 'acts', offer() ? btn('See what is new', 'btn', open) : btn('Look for a new version', 'btn', e => { e.target.disabled = true; ask({ again: true }); })),
      el('label', 'tick', tell, el('span', '', 'Update automatically', el('small', '', 'This add-in when you close Excel, and Claude Code, which brings the newest models.')))];
  }

  on.version = m => {
    const before = now.state; now = m;
    if (m.busy) toast(m.busy);
    if (m.state === 'done') {
      toast(`Updated to ${m.version}`); now = { ...m, state: null }; page.hidden = true; send({ t: 'update_end' });
    } else if (m.state === 'installing') {
      if (before !== 'installing') { from = Date.now(); late = false; }
      if (before && before !== 'installing') sessionStorage.setItem('update', JSON.stringify({ session, text: Paths.full(input.value) }));  // the page of the new version goes on with this chat
      clearInterval(clock); clock = setInterval(() => {
        if (Date.now() - from > 300000 && ws.readyState !== 1) { clearInterval(clock); late = true; page.hidden = true; $('offline').hidden = false; return; }  // nothing came back
        draw(); ask();
      }, 1000);
    } else clearInterval(clock);
    if (m.state && m.state !== before && m.state !== 'done' && (before || m.state !== 'waiting')) open(); else if (!page.hidden) draw();
    hint(); if (!$('settings').hidden && !document.activeElement?.matches('textarea, input:not([type=checkbox])')) Settings.draw();
  };
  /* on every connection. After an update: the same chat again */
  function hello() {
    ask();
    const kept = JSON.parse(sessionStorage.getItem('update') || 'null'); sessionStorage.removeItem('update');
    if (kept?.session && !session) { session = kept.session; send({ t: 'open', session }); }
    if (kept?.text) { input.value = Paths.short(kept.text); input.dispatchEvent(new Event('input')); }
  }
  setInterval(ask, 6 * 3600e3);  // for an Excel that stays open for days
  return { running, hello, hint, row, close };
})();
