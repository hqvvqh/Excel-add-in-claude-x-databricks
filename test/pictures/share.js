/* Makes the picture that Teams, Zalo or a mail shows with a link to the website:   node test/pictures/share.js
   Takes the title from the home pages and a picture of the guides, so run make.js first when the pane has changed. Needs playwright */
const fs = require('fs'), path = require('path'), { chromium } = require('playwright'), DOCS = path.join(__dirname, '../../docs');
const data = (f, type) => `data:${type};base64,${fs.readFileSync(path.join(DOCS, f)).toString('base64')}`;

(async () => {
  const browser = await chromium.launch(), page = await browser.newPage({ viewport: { width: 1200, height: 630 } });
  const css = fs.readFileSync(path.join(DOCS, 'site/site.css'), 'utf8').replace(/url\(([\w-]+\.woff2)\)/g, (_, f) => `url(${data('site/' + f, 'font/woff2')})`);
  for (const [lang, home] of [['en', 'index.html'], ['vi', 'vi/index.html']]) {
    const html = fs.readFileSync(path.join(DOCS, home), 'utf8'), part = tag => html.match(new RegExp(`<${tag}.*?</${tag[0] === 'h' ? 'h1' : 'p'}>`))[0];
    await page.setContent(`<style>${css}
      .sky i { animation: none; } .hero { height: 630px; align-content: start; padding: 44px 40px 0; overflow: hidden; } .hero .name { font-size: 30px; } .hero h1 { margin: 26px 0 24px; font-size: 66px; } .tag { font-size: 24px; padding: 10px 26px; }
      .hero > img { width: 920px; margin-top: 36px; border-radius: 26px; box-shadow: 0 24px 70px rgb(110 58 34 / .3); }</style>
      <div class="sky"><i></i><i></i><i></i><b></b></div>
      <section class="hero"><p class="name"><img src="${data('site/icon.png', 'image/png')}" width="46" alt="">Claude x Databricks</p>${part('h1')}${part('p class="tag"')}<img src="${data('images/quote.png', 'image/png')}" alt=""></section>`);
    await page.evaluate(() => Promise.all([document.fonts.ready, ...[...document.images].map(i => i.decode())]));
    await page.screenshot({ path: path.join(DOCS, `site/share.${lang}.png`) }); console.log(`share.${lang}.png`);
  }
  await browser.close();
})();
