/* On /mock with the made-up Databricks: both ways to connect, as a user goes through them. Returns PASS or the differences. */
(async () => {
  const bad = [], is = (n, ok, got) => { if (!ok) bad.push(`${n}: ${got}`); }, wait = ms => new Promise(r => setTimeout(r, ms)), $q = s => document.querySelector(s);
  const page = $('connect'), text = () => page.innerText.replace(/\s+/g, ' '), until = async (n, f) => { for (let i = 0; i < 150; i++) { if (f()) return; await wait(20); } bad.push(`${n}: ${text().slice(0, 300)}`); };
  const press = label => [...page.querySelectorAll('button')].find(b => b.offsetParent && b.textContent === label).click(), fill = (label, v) => { const i = [...page.querySelectorAll('.line')].find(x => x.innerText.startsWith(label)).input; i.value = v; i.dispatchEvent(new Event('input')); };
  const way = v => page.querySelector(`[value=${v}]`).click(), HOST = 'https://adb-1234567890123456.7.azuredatabricks.net/sql/editor?o=1', seen = [];
  while (ready === null) await wait(50);
  ws.addEventListener('message', e => seen.push(e.data));

  // not connected: both ways are there to choose from, and every way in leads to them
  tab('data');
  is('two ways', $('dbx').querySelectorAll('.way').length === 2 && /Sign in with SSO.*Connect directly/s.test($('dbx').innerText), $('dbx').innerText);
  is('idea in Chat', /Connect to Databricks/.test($('ideas').textContent), $('ideas').textContent);
  $('btn-add').click(); is('Add table asks for a connection first', !page.hidden && $('form').hidden, 'form is open');
  is('SSO is chosen', page.querySelector('[value=sso]').checked && !/Access token$/m.test(page.querySelector('form').innerText.replace(/Connect directly\s*Access token/, '')), text());

  // mistakes
  press('Sign in'); is('empty address', /Paste the address/.test(text()) && document.activeElement.ariaInvalid === 'true', text());
  fill('Workspace address', 'https://example.com'); press('Sign in'); await until('wrong address', () => /not the address of a Databricks workspace/.test(text()));
  is('the wrong field has the focus', document.activeElement.value === 'https://example.com', document.activeElement.outerHTML.slice(0, 200));

  fill('Workspace address', 'https://acme.databricks.com'); press('Sign in'); await until('an address of all workspaces', () => /does not belong to one workspace.*Server hostname/.test(text()));

  // 1. SSO: wait for the browser, cancel, then sign in and choose a warehouse
  await fetch('/fake?says=nothing'); fill('Workspace address', HOST); press('Sign in');
  await until('waiting', () => /Waiting for you to sign in/.test(text())); is('cancel has the focus', document.activeElement.textContent === 'Cancel', document.activeElement.outerHTML.slice(0, 100));
  await wait(300); press('Cancel'); await until('cancelled', () => /Sign-in cancelled/.test(text()));
  await fetch('/fake?says=access_denied'); press('Sign in'); await until('refused', () => /did not sign you in.*not in this account/.test(text()));
  await fetch('/fake?says=yes'); press('Sign in'); await until('warehouses', () => page.querySelector('[aria-current]')?.innerText === 'Choose a SQL warehouse' && page.querySelector('select'));
  const names = [...page.querySelectorAll('option')].map(o => o.textContent).join(); is('running first', names === 'Financerunning,Data sciencestarts by itself,Sales reportingstarts by itself', names);
  press('Connect'); await until('connected', () => page.hidden && Dbx.ready());
  is('shown in the tab', /Databricks: Finance/.test($('dbx').innerText), $('dbx').innerText); is('no longer an idea', !/Connect to Databricks/.test($('ideas').textContent), $('ideas').textContent);

  // another warehouse with the same sign-in, by hand
  $('dbx').querySelector('button').click(); is('overview', /Signed in with SSO.*adb-1234567890123456/.test(text()), text());
  press('Another SQL warehouse'); await until('list again', () => page.querySelector('select')); press('My warehouse is not in the list');
  press('Connect'); is('no path', /Paste the HTTP path/.test(text()), text()); fill('HTTP path', 'my warehouse'); press('Connect'); await until('wrong path', () => /not an HTTP path/.test(text()));
  fill('HTTP path', 'sql/1.0/warehouses/9999aaaa'); press('Connect'); await until('by hand', () => page.hidden && Dbx.where() === '9999aaaa');

  // a query works
  await Auto.edit(); const q = $q('#form .sql'); q.value = "select '2026-11' as month, '0101' as store, 5 as net_sales"; q.oninput(); await $q('#form .check').test(); is('a query', !!$q('#form section.after'), $('form').innerText.slice(0, 300)); $('form').hidden = true;

  // disconnect, then 2. an access token
  Dbx.open(); press('Disconnect'); await until('disconnected', () => page.hidden && !Dbx.ready()); is('two ways again', $('dbx').querySelectorAll('.way').length === 2, $('dbx').innerText);
  $('dbx').querySelectorAll('.way')[1].click(); is('token is chosen', page.querySelector('[value=token]').checked && /Where do I get an access token/.test(text()), text());
  fill('Workspace address', HOST); press('Connect'); is('no token', /Paste your access token/.test(text()), text());
  fill('Access token', 'dapi-wrong'); press('Connect'); await until('wrong token', () => /did not accept this.*Invalid access token/.test(text())); is('at the token', document.activeElement.type === 'password', document.activeElement.outerHTML.slice(0, 200));
  await fetch('/fake?no_list=True'); fill('Access token', 'dapi-good'); press('Connect'); await until('token without the right to list', () => /may not list the SQL warehouses/.test(text()));
  fill('HTTP path', '/sql/1.0/warehouses/8888bbbb'); press('Connect'); await until('a token and an HTTP path', () => page.hidden && Dbx.where() === '8888bbbb'); Dbx.open(); press('Connect another way');
  await fetch('/fake?no_list=False'); way('token'); fill('Workspace address', HOST); fill('Access token', 'dapi-good'); press('Connect'); await until('warehouses with a token', () => page.querySelector('select')); press('Connect'); await until('connected with a token', () => page.hidden && Dbx.ready());
  is('the token never comes back to the page', !seen.some(m => m.includes('dapi-')) && !document.documentElement.outerHTML.includes('dapi-good'), 'found');
  $('btn-settings').click(); is('in Settings', /Databricks\s+Connected: Finance/.test($('settings').innerText), $('settings').innerText.slice(0, 200)); Settings.close();
  return bad.length ? bad.join('\n') : 'PASS';
})()
