/* "Connect to Databricks": the user picks one of two ways, then a SQL warehouse. Tokens stay in the server. Uses helpers from app.js. */
const Dbx = (() => {
  const WAYS = {
    team: ['Use your team’s connection', 'Your team has set it up on this computer. When needed, your browser opens so you can sign in.', 'Ready to use', 'team'],
    sso: ['Sign in with SSO', 'Your browser opens and you sign in with your work account, as on the Databricks website. You never type a password in Excel.', 'Recommended', 'person'],
    token: ['Connect directly', 'You paste an access token, a key that you create in Databricks. No browser needed. For when SSO is not possible, or when your IT gave you a token.', 'Access token', 'key'],
  };
  const TOKEN_HELP = ['In Databricks, click your name at the top right, then Settings.', 'Choose Developer. Next to Access tokens, click Manage.',
    'Click Generate new token. Give it a name and choose how long it lasts. If you are asked for a scope, choose BI Tools. Then click Generate.', 'Copy the token and paste it here. Databricks shows it only once. When it expires, create a new one.'];
  const page = document.getElementById('connect');
  let now = {}, back = 'tab-data';  // back: gets the focus when the screen closes
  const ready = () => !!now.way;
  const where = () => now.way === 'team' ? 'your team’s connection' : now.warehouse;
  const ask = (what, more) => call('databricks', { with: { do: what, ...more } });
  const stop = () => send({ t: 'stop_sign_in' });

  function set(m) { now = m; show(); if (!$('settings').hidden) Settings.draw(); showIdeas(); }

  /* ---------- in the Auto tables tab ---------- */
  const face = k => { const [title, text, tag, sign] = WAYS[k]; return [icon(sign), el('span', '', el('b', '', title), tag ? el('em', '', tag) : null, el('small', '', text))]; };
  function show() {
    const way = k => { const b = btn('', 'way', () => open(k)); b.append(...face(k)); return b; };
    $('dbx').replaceChildren(ready()
      ? el('p', 'linked', icon('db'), el('span', '', `Databricks: ${where()}`), btn('Change', 'link', () => open()))
      : el('section', 'card', el('b', '', 'Connect to Databricks'), el('span', '', 'Auto tables and auto ranges get their data from Databricks. There are two ways to connect. Choose one, you do this once.'), el('div', 'ways', way('sso'), way('token'))));
  }

  /* ---------- the screen ---------- */
  function open(way, from = 'tab-data') {
    back = from; page.hidden = false; page.scrollTop = 0;
    if (ready() && !way) return overview();
    choose(way || (now.team ? 'team' : 'sso'));
  }
  function close() { stop(); page.hidden = true; $(back).focus(); }
  function draw(title, ...kids) {
    const x = btn('', 'icon', close); x.ariaLabel = 'Close'; x.append(icon('x'));
    page.replaceChildren(el('div', 'data-head', el('h1', '', title), x), ...kids.filter(Boolean));
  }
  const status = () => { const s = el('div', 'status'); s.role = 'status'; return s; };
  const stepper = n => el('ol', 'stepper', ...['Choose how', 'Choose a SQL warehouse'].map((t, i) => { const li = el('li', '', t); if (i + 1 === n) li.setAttribute('aria-current', 'step'); return li; }));

  /* A field with its label, hint and error, which belong together for a screen reader too */
  let count = 0;
  function line(label, hint, more) {
    const id = `dbx-${++count}`, input = Object.assign(el('input'), { id, autocomplete: 'off', autocapitalize: 'none', spellcheck: false, ...more });
    const name = el('label', '', label), small = hint && el('small', '', hint), bad = el('small', 'bad');
    name.htmlFor = id; bad.id = `${id}-bad`; bad.hidden = true; if (small) small.id = `${id}-hint`;
    input.setAttribute('autocorrect', 'off'); input.setAttribute('aria-describedby', `${bad.id}${small ? ` ${small.id}` : ''}`);
    const box = el('div', 'field line', name, input, bad, small);
    box.input = input;
    box.wrong = text => { bad.textContent = text; bad.hidden = !text; input.ariaInvalid = String(!!text); };
    input.addEventListener('input', () => box.wrong(''));
    return box;
  }
  /* Show what went wrong at the field it is about, else above the button */
  function tell(e, fields, note) {
    const { title = e.message, text = '', detail = '', field } = e.info || {};
    if (fields[field]) fields[field].wrong([`${title}.`, text, detail && `(${detail})`].filter(Boolean).join(' '));
    else note.replaceChildren(el('div', 'problem', el('b', '', title), text ? el('span', '', text) : null, detail ? el('details', '', el('summary', '', 'Full message'), el('pre', '', detail)) : null));
    focusWrong();
  }
  const focusWrong = () => { const i = page.querySelector('[aria-invalid=true]'); i?.focus(); return !!i; };

  /* Connected: what is in use, and the ways to change it */
  function overview() {
    const team = now.way === 'team', note = status(), fact = (k, v) => [el('dt', '', k), el('dd', '', v)];
    const other = btn('Another SQL warehouse', 'btn', async () => {
      other.disabled = true; note.replaceChildren(el('p', 'going', 'Asking Databricks…'));
      try { pick(await ask('list')); } catch (e) { other.disabled = false; tell(e, {}, note); }
    });
    const done = btn('Done', 'btn main', close);
    draw('Databricks', el('p', 'linked', icon('check'), el('span', '', 'Connected')),
      el('dl', 'facts', ...fact('How', team ? 'Your team’s connection' : now.way === 'sso' ? 'Signed in with SSO' : 'With an access token'), ...(team ? [] : [...fact('Workspace', now.host), ...fact('SQL warehouse', now.warehouse)])),
      note, el('div', 'acts', done, team ? null : other, btn('Connect another way', 'btn', () => choose(now.way))),
      !team && btn('Disconnect', 'link', async () => { await ask('forget'); close(); toast('Disconnected. The sign-in was removed from this computer'); }));
    done.focus();
  }

  /* Step 1: the way, and what it needs */
  function choose(first) {
    const form = el('form'), note = status(), go = el('button', 'btn main'), cancel = btn('Cancel', 'btn', stop); form.noValidate = true;
    const ways = el('fieldset', 'ways', el('legend', '', 'How do you want to connect?'), ...Object.keys(WAYS).filter(k => k !== 'team' || now.team).map(k => {
      const r = el('input'); r.type = 'radio'; r.name = 'way'; r.value = k; r.checked = k === first; r.onchange = fit;
      return el('label', 'way', r, ...face(k));
    }));
    const host = line('Workspace address', 'Open Databricks in your browser and copy the address from the address bar. Any page will do.', { value: now.host || '', placeholder: 'https://adb-1234567890123456.7.azuredatabricks.net', inputMode: 'url' });
    const key = line('Access token', '', { type: 'password' });
    const eye = btn('Show', 'link eye', () => { const on = key.input.type === 'password'; key.input.type = on ? 'text' : 'password'; eye.ariaPressed = String(on); });
    eye.ariaLabel = 'Show the access token'; eye.ariaPressed = 'false'; key.append(eye);
    const help = el('details', 'help', el('summary', '', 'Where do I get an access token?'), el('ol', '', ...TOKEN_HELP.map(t => el('li', '', t))), el('p', '', 'There is no such button? Then your company does not allow tokens. Use “Sign in with SSO”.'));
    const way = () => form.elements.way.value;
    function fit() { const w = way(); host.hidden = w === 'team'; key.hidden = help.hidden = w !== 'token'; go.textContent = { team: 'Use this connection', sso: 'Sign in', token: 'Connect' }[w]; note.replaceChildren(); }
    function wait(on) {
      for (const x of form.querySelectorAll('input, .eye')) x.disabled = on;
      go.hidden = on; cancel.hidden = !on || way() !== 'sso';
      note.replaceChildren(...(on ? [el('p', 'going', way() === 'sso' ? 'Waiting for you to sign in. Finish it in the browser window that has opened, then come back here.' : 'Asking Databricks…')] : []));
      if (on && !cancel.hidden) cancel.focus();
    }
    form.onsubmit = async e => {
      e.preventDefault();
      const w = way(), values = { host: host.input.value.trim(), ...(w === 'token' && { token: key.input.value.trim() }) };
      if (w === 'team') { await ask('forget'); close(); return toast('Using your team’s connection'); }
      if (!values.host) host.wrong('Paste the address of your Databricks workspace here.');
      if (values.token === '') key.wrong('Paste your access token here.');
      if (focusWrong()) return;
      wait(true);
      try { const list = await ask(w, values); if (!page.hidden) pick(list); }
      catch (x) { wait(false); go.focus(); tell(x, { host, token: w === 'token' && key }, note); }
    };
    form.append(stepper(1), ways, host, key, help, note, el('div', 'acts', go, cancel)); cancel.hidden = true; fit();
    draw('Connect to Databricks', form);
    form.querySelector('input:checked').focus();
  }

  /* Step 2: the SQL warehouse. With only one there is nothing to choose */
  async function pick(list) {
    const form = el('form'), note = status(); form.noValidate = true;
    const save = async (path, name) => { await ask('save', { path, name }); close(); toast(`Connected to Databricks: ${where()}`); };
    if (list?.length === 1) return save(list[0].path, list[0].name);
    let chosen = list?.find(w => w.name === now.warehouse) || list?.[0];
    const menu = chosen && el('label', 'field', el('span', '', 'SQL warehouse'), Pick.list(list.map(w => [w.path, w.name, w.on ? 'running' : 'starts by itself']), chosen.path, v => { chosen = list.find(w => w.path === v); }));
    const path = line('HTTP path', 'In Databricks, open SQL Warehouses, click your warehouse, then Connection details. Copy the HTTP path from there.', { placeholder: '/sql/1.0/warehouses/1234567890abcdef' });
    const byHand = btn('My warehouse is not in the list', 'link', () => { menu.hidden = byHand.hidden = true; path.hidden = false; path.input.focus(); });
    path.hidden = !!menu; byHand.hidden = !menu;
    form.onsubmit = async e => {
      e.preventDefault();
      if (!path.hidden && !path.input.value.trim()) { path.wrong('Paste the HTTP path of your warehouse here.'); return focusWrong(); }
      try { await save(path.hidden ? chosen.path : path.input.value, path.hidden ? chosen.name : ''); } catch (x) { tell(x, { path }, note); }
    };
    form.append(stepper(2), el('p', '', menu ? 'A SQL warehouse is the engine in Databricks that runs your queries. Not sure which one? Ask a colleague which one your team uses.'
      : list ? 'You are signed in, but there is no SQL warehouse that you may use. Ask your Databricks administrator for access to one, or paste its HTTP path here.'
        : 'This token may run queries, but it may not list the SQL warehouses. That is normal for the scope BI Tools. Paste the HTTP path of your warehouse here.'),
    menu || '', path, byHand, note, el('div', 'acts', el('button', 'btn main', 'Connect'), btn('Back', 'btn', () => choose(now.way || 'sso'))));
    draw('Connect to Databricks', form);
    (form.querySelector('select') || path.input).focus();
  }

  return { set, show, ready, where, open, close };
})();
