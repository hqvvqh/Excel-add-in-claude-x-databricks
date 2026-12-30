/* HTML of the drawn windows, see windows.css */
const esc = s => String(s).replace(/[&<>"]/g, c => `&#${c.charCodeAt(0)};`), en = v => typeof v === 'number' ? v.toLocaleString('en-US') : v;
const svg = (box, d, more = '') => `<svg viewBox="0 0 ${box}" ${more}>${d}</svg>`, glyph = d => svg('16 16', `<path d="${d}"/>`, 'class="glyph"');
const CTL = `<div class="ctl">${svg('42 14', '<path d="M16 7h10"/>')}${svg('42 14', '<rect x="16.5" y="2.5" width="9" height="9" rx="1.5"/>')}${svg('42 14', '<path d="M16.5 2.5l9 9M25.5 2.5l-9 9"/>')}</div>`;
const X = `<div class="ctl">${svg('42 14', '<path d="M16.5 2.5l9 9M25.5 2.5l-9 9"/>')}</div>`;
const ICON = '<img src="/icons/icon-80.png" alt="">', TICK = '<span class="tick on">' + svg('10 10', '<path d="M2 5l2.3 2.5L8.2 2.8"/>') + '</span>', EMPTY = '<span class="tick"></span>';
const bar = (title, ctl = CTL, icon = '') => `<div class="bar">${icon}<b>${title}</b><i></i>${ctl}</div>`;
const mark = (n, html, side = 'left') => `<span class="mark" data-ring="${n}" data-side="${side}">${html}</span>`;  // make.js draws a ring around it, with the number of the step

/* ---------- Excel ---------- */
const DOWN = svg('8 8', '<path d="M1.500 2.800L4 5.300l2.500-2.500"/>', 'class="down"');
const GRID = svg('20 20', '<rect x="1" y="1" width="18" height="18" rx="3.5" fill="#107C41"/><path d="M4.5 7.5h11M4.5 12.5h11M8 4.5v11" stroke="#fff" stroke-width="1.4"/>', 'width="18" height="18"');
const group = (name, inner) => `<div class="group"><div>${inner}</div><small>${name}</small></div>`;
const RIBBON = [
  group('Clipboard', `<div class="big">${svg('26 26', '<rect x="5" y="4" width="14" height="18" rx="2" fill="#F6EBD9" stroke="#A98A55"/><rect x="9" y="2" width="6" height="4" rx="1" fill="#A98A55"/><rect x="11" y="10" width="11" height="13" rx="1" fill="#fff" stroke="#777"/>')}Paste${DOWN}</div><div class="rows"><div>${glyph('M4 2l6 9M12 2L6 11M4.5 11.5a1.7 1.7 0 100 3 1.7 1.7 0 000-3M11.500 11.5a1.7 1.700 0 100 3 1.7 1.7 0 000-3')}</div><div>${glyph('M5 5h8v9H5zM3 11V2h8')}</div></div>`),
  group('Font', `<div class="rows"><div><div class="box" style="width:104px">Aptos Narrow</div><div class="box" style="width:40px">11</div></div><div style="gap:14px;font-size:13px;padding-left:4px"><b>B</b><i style="font-family:Georgia">I</i><u>U</u>${glyph('M2 2h12v12H2zM8 2v12M2 8h12')}<span style="border-bottom:3px solid #FFD83B;line-height:13px">A</span><span style="border-bottom:3px solid #D33;line-height:13px">A</span></div></div>`),
  group('Alignment', `<div class="rows">${[0, 1].map(k => `<div>${['M2 3h12M2 7h8M2 11h12', 'M2 3h12M4 7h8M2 11h12', 'M2 3h12M6 7h8M2 11h12'].map(d => glyph(k ? d.replace('M2 11h12', 'M2 11h9') : d)).join('')}</div>`).join('')}</div>`),
  group('Number', `<div class="rows"><div><div class="box" style="width:88px">General</div></div><div style="gap:16px;font-size:13px;padding-left:6px"><span>$</span><span>%</span><span>,</span><span style="font-size:10px">.00</span></div></div>`),
  group('Styles', `<div class="rows" style="gap:1px">${['Conditional Formatting', 'Format as Table', 'Cell Styles'].map((t, i) => `<div style="height:18px">${svg('16 16', `<rect x="1.500" y="2.500" width="13" height="11" fill="${['#FBE3DF', '#DCE8F8', '#E3F1E6'][i]}" stroke="#888"/><path d="M1.500 6h13M6 2.500v11" stroke="#888"/>`, 'width="15" height="15"')}${t}</div>`).join('')}</div>`),
  group('Cells', `<div class="rows" style="gap:1px">${['Insert', 'Delete', 'Format'].map(t => `<div style="height:18px">${glyph('M2 3h12v10H2zM2 8h12')}${t}</div>`).join('')}</div>`),
];
const OURS = `<div class="group" data-ring=""><div><div class="big">${ICON}<span>Claude x<br>Databricks ${DOWN}</span></div></div><small>Claude</small></div>`;
const top = (title, ours = OURS.replace(' data-ring=""', ''), groups = RIBBON) => `${bar(`${esc(title)}&nbsp; - &nbsp;Excel`, CTL, GRID)}
  <div class="tabs">${['File', 'Home', 'Insert', 'Page Layout', 'Formulas', 'Data', 'Review', 'View', 'Help'].map(t => `<span${t === 'Home' ? ' class="on"' : ''}>${t}</span>`).join('')}</div>
  <div class="ribbon">${groups.join('')}${ours}</div>`;

const col = i => String.fromCharCode(65 + i), HEAD = 20, SIDE = 30, H = 20;
/* cells: { A1: value or [value, classes] }; sel: [first column, first row, last column, last row], all from 0 */
function sheet({ cols, rows, cells, sel, ring = '', inner = '' }) {
  const x = [SIDE]; for (const w of cols) x.push(x.at(-1) + w);
  const at = (l, t, w, h) => `left:${l}px;top:${t}px;width:${w}px;height:${h}px`, out = [];
  for (let i = 0; i <= cols.length; i++) out.push(`<div class="gx" style="left:${x[i] - 1}px;top:0;height:100%"></div>`);
  for (let r = 0; r <= rows; r++) out.push(`<div class="gy" style="top:${HEAD + r * H - 1}px;left:0;width:100%"></div>`);
  for (const [a, v] of Object.entries(cells)) {
    const c = a.charCodeAt(0) - 65, r = a.slice(1) - 1, [value, look = ''] = [].concat(v);
    out.push(`<div class="c ${typeof value === 'number' || /^[+−]?[\d.,]+%$/.test(value) ? 'n ' : ''}${look}" style="${at(x[c], HEAD + r * H, cols[c], H)}">${esc(en(value))}</div>`);
  }
  if (sel) out.push(`<div class="sel" ${ring} style="${at(x[sel[0]] - 1, HEAD + sel[1] * H - 1, x[sel[2] + 1] - x[sel[0]] + 1, (sel[3] - sel[1] + 1) * H + 1)}"></div>`);
  out.push(`<div class="hd" style="${at(0, 0, SIDE, HEAD)}"></div>`, ...cols.map((w, i) => `<div class="hd${sel && i >= sel[0] && i <= sel[2] ? ' on' : ''}" style="${at(x[i], 0, w, HEAD)}">${col(i)}</div>`),
    ...Array.from({ length: rows }, (_, r) => `<div class="hd${sel && r >= sel[1] && r <= sel[3] ? ' on' : ''}" style="${at(0, HEAD + r * H, SIDE, H)}">${r + 1}</div>`));
  return `<div class="sheet">${out.join('')}${inner}</div>`;
}
const pane = (src, w, alone = '') => `<div class="pane ${alone}"><div class="pane-title">Claude x Databricks<i></i>${svg('11 11', '<path d="M1.500 3.500l4 4 4-4"/>')}${svg('11 11', '<path d="M1.500 1.500l8 8M9.500 1.500l-8 8"/>')}</div><img src="${src}" width="${w}"></div>`;
const excel = ({ title, name, formula, width, height, tab, body, side = '', over = '' }) => `<div class="win" style="width:${width}px">${top(title)}
  <div class="fx"><div>${name}</div><div><i>fx</i></div><div>${esc(formula)}</div></div>
  <div class="middle" style="height:${height}px">${body}${side}</div>
  <div class="foot"><b>${tab}</b><span>+</span></div><div class="status"><span>Ready</span><span>100%</span></div>${over}</div>`;

/* The box of addin/Quote.cs at the cells */
const quoteBox = ({ name, count, text, style, more = '' }) => `<div class="ask" style="${style}" ${more}><header><b>${name}</b>${count}<i></i>${svg('9 9', '<path d="M1 1l7 7M8 1L1 8"/>')}</header><p>${text}</p><footer><u>Send now</u><b>Add to chat</b></footer></div>`;

/* PowerPoint with one slide. sheets: the titles of the slides before it, chart: from columns() */
const powerpoint = ({ title, slide, before, chart, lines, width, height }) => {
  const W2 = width - 118 - 48, H2 = Math.round(W2 * 9 / 16);
  return `<div class="win" style="width:${width}px">${bar(`${esc(title)}&nbsp; - &nbsp;PowerPoint`, CTL, svg('20 20', '<rect x="1" y="1" width="18" height="18" rx="3.5" fill="#C43E1C"/><path d="M7 15V5.500h3.600a2.900 2.900 0 010 5.800H7" stroke="#fff" stroke-width="1.700" fill="none"/>', 'width="18" height="18"'))}
    <div class="show" style="height:${height}px"><div class="thumbs">${[...before, slide].map((t, i) => `<div${i === before.length ? ' class="on"' : ''}><small>${i + 1}</small><span>${esc(t)}</span></div>`).join('')}</div>
    <div class="stage"><div class="slide" data-ring="" style="width:${W2}px;height:${H2}px"><h2>${esc(slide)}</h2><ul style="left:${Math.round(W2 * .69)}px;width:${Math.round(W2 * .27)}px">${lines.map(l => `<li>${esc(l)}</li>`).join('')}</ul>${chart(Math.round(W2 * .62), Math.round(H2 * .66), Math.round(W2 * .04), Math.round(H2 * .26))}</div></div></div></div>`;
};

/* A second workbook that is open next to it: only the cells */
const second = ({ title, tab, width, height, style, ...cells }) => `<div class="win" style="position:absolute;width:${width}px;${style}">${bar(`${esc(title)}&nbsp; - &nbsp;Excel`, CTL, GRID)}<div class="middle" style="height:${height}px">${sheet(cells)}</div><div class="foot"><b>${tab}</b><span>+</span></div></div>`;

/* Columns of two series side by side; the second one is what the first is measured against */
function columns({ title, names, series, note, width, height, left, top, max = 50000 }) {
  const L = 44, B = height - 26, T = 46, y = v => B - (B - T) * v / max, slot = (width - L - 14) / names.length, W = 24;
  const column = (x, v, fill) => { const t = y(v); return `<path d="M${x} ${B}V${t + 4}q0-4 4-4h${W - 8}q4 0 4 4V${B}z" fill="${fill}"/>`; };
  const FILL = ['#1F4E79', '#B4BDCB'];
  return `<div class="chart" style="left:${left}px;top:${top}px;width:${width}px;height:${height}px">${svg(`${width} ${height}`, `
    <text x="12" y="19" font-size="13.500" font-weight="700" fill="#242424">${esc(title)}</text>
    ${series.map((s, i) => `<rect x="${12 + i * 82}" y="29" width="9" height="9" rx="2" fill="${FILL[i]}"/><text x="${26 + i * 82}" y="37.500" fill="#4D4D4D">${s.name}</text>`).join('')}
    ${[0, 1, 2, 3, 4].map(i => i * max / 5).map(v => `<path d="M${L} ${y(v) + .5}H${width - 14}" stroke="${v ? '#E8E8E8' : '#A9A9A9'}"/><text x="${L - 7}" y="${y(v) + 4}" text-anchor="end" fill="#666">${v ? v / 1000 + 'K' : 0}</text>`).join('')}
    ${names.map((n, i) => { const m = L + slot * (i + .5); return `${column(m - W - 1, series[0].values[i], FILL[0])}${column(m + 1, series[1].values[i], FILL[1])}<text x="${m}" y="${B + 16}" text-anchor="middle" fill="#4D4D4D">${n}</text>${note[i] ? `<text x="${m}" y="${y(Math.max(series[0].values[i], series[1].values[i])) - 7}" text-anchor="middle" font-weight="700" font-size="12" fill="#A33A2C">${note[i]}</text>` : ''}`; }).join('')}`, `width="${width - 2}" height="${height - 2}"`)}</div>`;
}

/* ---------- Windows ---------- */
const FOLDER = svg('17 17', '<path d="M1.500 4.500a1 1 0 011-1h4l1.500 1.700h6.500a1 1 0 011 1v7a1 1 0 01-1 1h-12a1 1 0 01-1-1z" fill="#F7C64B" stroke="#C99A2A" stroke-width=".8"/>', 'width="17" height="17"');
const FILE = svg('17 17', '<path d="M3.500 1.500h7l3 3v11h-10z" fill="#fff" stroke="#8C8C8C"/><path d="M5.500 8h6M5.500 10.500h6" stroke="#B5B5B5"/>'), SCRIPT = svg('17 17', '<rect x="1.500" y="2.500" width="14" height="12" rx="1.500" fill="#fff" stroke="#6B7C93"/><path d="M1.500 5.500h14" stroke="#6B7C93"/><circle cx="8.500" cy="10" r="2.300" fill="none" stroke="#6B7C93" stroke-width="1.300"/>');
const files = (rows, on) => `<table class="files"><tr><th>Name</th><th>Type</th></tr>${rows.map(([icon, name, type]) => `<tr${name === on ? ' class="on"' : ''}><td><div${name === on ? ' data-ring="1" data-side="right"' : ''}>${icon}${name}</div></td><td style="color:#666">${type}</td></tr>`).join('')}</table>`;
const dialog = (title, width, body, style = '') => `<div class="win dialog" style="width:${width}px;${style}">${bar(title, X)}${body}</div>`;
const button = (t, main = '') => `<span class="button ${main}">${t}</span>`;

module.exports = { esc, mark, sheet, pane, excel, quoteBox, powerpoint, second, columns, top, bar, files, dialog, button, svg, FOLDER, FILE, SCRIPT, ICON, TICK, EMPTY, CTL, X, OURS, RIBBON };
