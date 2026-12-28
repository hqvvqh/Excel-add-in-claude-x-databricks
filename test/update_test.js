/* On /mock: what the user sees of a new version, from the line above the message box to the end. Nothing is really updated. Returns PASS or the differences. */
(async () => {
  const bad = [], sent = [], check = (what, got, want = true) => { if (JSON.stringify(got) !== JSON.stringify(want)) bad.push(`${what}: ${JSON.stringify(got)}, not ${JSON.stringify(want)}`); };
  const nap = ms => new Promise(r => setTimeout(r, ms)), page = $('update'), line = $('news'), text = e => e.hidden ? '' : e.innerText.replace(/\s+/g, ' ').trim(), button = name => [...document.querySelectorAll('#update button, #news button, #settings button')].find(b => b.textContent === name);
  while (!prefs) await nap(50);
  await nap(500);  // the answer of the real assistant to the first question
  const real = ws.send; ws.send = x => { const m = JSON.parse(x); if (/^(version|update)/.test(m.t)) sent.push(m.t); else real.call(ws, x); };
  const old = { version: '2.3.0', clone: false, latest: null }, latest = { version: '2.10.0', date: '2027-01-05T08:00:00Z', size: 4e6, notes: '- **One**\n- Two <img src=x onerror=alert(1)>' }, now = { ...old, latest };

  on.version(old);
  check('nothing new', [text(line), $('btn-settings').classList.contains('new'), page.hidden], ['', false, true]);

  on.version({ ...now, state: 'waiting', to: '2.10.0', excel: false });
  check('a new version that installs by itself', text(line), 'Version 2.10.0 installs when you close Excel What is new');
  check('it does not open a page', page.hidden);
  button('What is new').click();
  check('what is new', text(page).startsWith('New version You have 2.3.0. Version 2.10.0 came out on 5 January 2027. One Two'));
  check('the text of a release is only text', page.querySelector('img'), null);
  sent.length = 0; button('Update now').click();
  check('Update now', sent, ['update']);
  input.value = 'half a question'; session = 'abc';
  on.version({ ...now, state: 'installing', to: '2.10.0' });
  check('installing', [text(page).startsWith('Updating to 2.10.0 Downloaded and checked 2 Installing 0:00'), !!button('Later')], [true, false]);
  check('the chat is kept for the new version', JSON.parse(sessionStorage.getItem('update')), { session: 'abc', text: 'half a question' });
  document.dispatchEvent(new KeyboardEvent('keydown', { key: 'Escape', bubbles: true }));
  check('Escape does not close it', page.hidden, false);
  sessionStorage.removeItem('update'); session = null; input.value = '';

  sent.length = 0; on.version({ ...old, version: '2.10.0', state: 'done', to: '2.10.0' });
  check('done', [$('toast').textContent, page.hidden, text(line), sent], ['Updated to 2.10.0', true, '', ['update_end']]);

  on.version({ ...now, state: 'waiting', to: '2.10.0', excel: true }); button('What is new').click();
  check('the .xll is new too', [!!button('Update now'), !!button('OK'), !!button('Cancel this update')], [false, true, false]);
  button('OK').click(); check('OK', page.hidden);
  line.querySelector('.icon').click(); await nap(200); check('closed', text(line), '');
  on.version({ ...now, latest: { ...latest, version: '2.11.0' }, state: 'waiting' }); check('but not for the next version', text(line).startsWith('Version 2.11.0'));

  on.version({ ...now, state: 'failed', error: 'No internet.', log: 'line 1' });
  check('failed', text(page), 'New version The update did not work. You still have version 2.3.0, and it works as before. No internet. Try again Close Show details');
  sent.length = 0; page.querySelector('.link').click(); check('Close', [page.hidden, sent], [true, ['update_end']]);

  setPrefs({ updates: false, news_hidden: null }); on.version(now); await nap(200);
  check('the user decides', [text(line), $('btn-settings').classList.contains('new')], ['Version 2.10.0 is ready See what is new', true]);
  button('See what is new').click(); button('Update now').click();
  check('downloading', text(page).startsWith('Updating to 2.10.0 1 Downloading 0.0 of 4.0 MB'));
  on.version({ ...now, busy: 'Claude is still working.' });
  check('refused', [$('toast').textContent, !!button('Update now')], ['Claude is still working.', true]);
  on.version({ ...now, clone: true }); check('a Git clone', [/git pull/.test(text(page)), !!button('Update now')], [true, false]);
  Update.close();

  $('btn-settings').click(); on.version({ ...old, said: 'This is the newest version.' });
  check('Settings', text($('settings')).startsWith('Settings Version You have 2.3.0. This is the newest version. Look for a new version Update automatically'));
  sent.length = 0; button('Look for a new version').click(); check('Look for a new version', sent, ['version']);
  setPrefs({ updates: true }); ws.send = real;
  return bad.length ? 'FAIL\n' + bad.join('\n') : 'PASS';
})()
