/* Makes every file of the logo again:   node test/pictures/logo.js      Needs sharp:   npm install --no-save sharp
   The sheet of Excel in the orange of Claude, with the sign of Databricks in place of the X. 32 and 16 pixels have a drawing of their own, on whole pixels: the large one would blur there.
   After a change: build addin/ (the button in Excel), and make the pictures (make.js, share.js) and films (gif.js) again. */
const fs = require('fs'), path = require('path'), sharp = require('sharp'), file = f => path.join(__dirname, '../..', f);
const ORANGE = '#D97757';

const sheet = (x, y, w, h, r, line, column, rows) => {
  const l = x + line / 2, t = y + line / 2, W = w - line, H = h - line;
  return `<g fill="none" stroke="${ORANGE}" stroke-width="${line}"><rect x="${l}" y="${t}" width="${W}" height="${H}" rx="${r}" fill="#fff"/><path d="M${column} ${t}v${H}${rows.map(y => `M${l} ${y}h${W}`).join('')}"/></g>`;
};
const plate = (y, w, h, r) => `<rect y="${y}" width="${w}" height="${h}" rx="${r}" fill="${ORANGE}"/>`;
const sign = (d, line, more = '') => `<path d="${d}" fill="none" stroke="#fff" stroke-width="${line}" stroke-linejoin="round" stroke-linecap="round" ${more}/>`;
const LARGE = [24, sheet(6.5, 1, 17.5, 21.5, 1.2, 1.5, 17.25, [6.75, 11.75, 16.75]) + plate(4.5, 14.5, 14.5, 1.7)
  + sign('M20.1 5.3 12 .69 1.7 6.63 12 12.59 22.48 6.65V10.25L12 16.16 1.54 10.4V13.85L12 19.76 22.48 13.85V17.4L12 23.3 1.2 17.2', 1.4, 'transform="translate(2.1 6.6) scale(.429)"')];
const SMALL = [32, sheet(10, 2, 22, 28, 1, 2, 24, [12, 20]) + plate(6, 20, 20, 2) + sign('M17 12.5 10 9 3 12.5 10 16l7-3.5V16l-7 3.5L3 16v3.5L10 23l7-3.5', 1.15)];
const TINY = [16, sheet(5, 1, 11, 15, .5, 1, 12.5, [5.5, 11.5]) + plate(3, 10, 11, 1) + '<path fill="#fff" shape-rendering="crispEdges" d="M3 5h4v1h2v1H7v1H3V7H1V6h2zM1 8h2v1h4V8h2v1H7v1H3V9H1zM1 10h2v1h4v-1h2v1H7v1H3v-1H1z"/>'];

const png = async (size, [box, d] = size > 40 ? LARGE : size > 16 ? SMALL : TINY) =>
  sharp(Buffer.from(`<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 ${box} ${box}" width="${box}" height="${box}">${d}</svg>`), { density: 72 * size / box }).resize(size, size).png({ compressionLevel: 9 }).toBuffer();

async function ico(sizes) {
  const files = await Promise.all(sizes.map(s => png(s))), head = Buffer.alloc(6 + 16 * sizes.length); let at = head.length;
  head.writeUInt16LE(1, 2); head.writeUInt16LE(sizes.length, 4);
  sizes.forEach((s, i) => { const e = 6 + 16 * i; head[e] = head[e + 1] = s % 256; head.writeUInt16LE(1, e + 4); head.writeUInt16LE(32, e + 6); head.writeUInt32LE(files[i].length, e + 8); head.writeUInt32LE(at, e + 12); at += files[i].length; });
  return Buffer.concat([head, ...files]);
}

(async () => {
  for (const size of [16, 32, 64, 80]) fs.writeFileSync(file(`pane/icons/icon-${size}.png`), await png(size));
  fs.writeFileSync(file('pane/icons/app.ico'), await ico([16, 32, 48, 256]));
  fs.writeFileSync(file('docs/site/icon.png'), await png(192)); fs.writeFileSync(file('docs/site/icon-32.png'), await png(32)); fs.writeFileSync(file('docs/site/icon.ico'), await ico([16, 32, 48]));
})();
