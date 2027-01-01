/* The tests of the pane, in a browser without a window: node test/pane_test.js [file ...] */
const fs = require('fs'), path = require('path'), { demo, connect } = require('./demo.js');
const files = process.argv.slice(2), all = ['account_test.js', 'chat_test.js', 'attach_test.js', 'paths_test.js', 'busy_test.js', 'quote_test.js', 'plan_test.js', 'connect_test.js', 'files_test.js', 'form_test.js', 'range_test.js', 'run_test.js', 'skills_test.js', 'team_test.js', 'update_test.js'];
demo(async (browser, url) => {
  let failed = 0;
  for (const f of files.length ? files : all) {
    const page = await browser.newPage({ viewport: { width: 380, height: 820 } }), errors = [];
    page.on('pageerror', e => errors.push(e.stack));
    await page.goto(url + '/mock'); await page.waitForFunction(() => ready);
    await connect(page, !/connect_test/.test(f));
    const said = await page.evaluate(fs.readFileSync(path.join(__dirname, path.basename(f)), 'utf8')).catch(e => String(e)), ok = said.startsWith('PASS') && !errors.length;
    console.log(`${ok ? 'ok  ' : 'FAIL'} ${path.basename(f)}: ${[said, ...errors].join('\n')}`); failed += !ok;
    await page.close();
  }
  return failed;
}).then(failed => process.exit(failed ? 1 : 0), e => { console.error(e); process.exit(1); });
