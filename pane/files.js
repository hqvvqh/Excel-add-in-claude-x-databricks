/* The other open workbooks, which Claude can read too: the link button in the message box, and its list. The server says which ones there are. Uses helpers from app.js. */
const Files = (() => {
  const chip = document.getElementById('linked'); let files = [], box = null;
  const can = () => files.filter(f => f.on);
  function set(list) {
    const at = box ? [...box.querySelectorAll('input')].indexOf(document.activeElement) : -1;
    files = list;
    const n = can().length;
    chip.hidden = !files.length; chip.classList.toggle('none', !n); chip.querySelector('span').textContent = n;
    chip.title = chip.ariaLabel = n ? `Claude can also read ${n === 1 ? can()[0].name : `${n} other open workbooks`}` : 'Claude cannot read your other open workbooks';
    if (box) files.length ? draw() : box.hidePopover();
    if (at >= 0) box?.querySelectorAll('input')[at]?.focus();
    if (!$('empty').hidden) showIdeas();
  }
  const draw = () => box.replaceChildren(el('b', '', 'Other open workbooks'), el('p', '', 'Claude can read these when you ask about them. It only changes this workbook.'),
    ...files.map(f => { const t = el('input'); t.type = 'checkbox'; t.checked = f.on; t.onchange = () => send({ t: 'file_on', name: f.name, on: t.checked }); return el('label', 'tick', t, el('span', '', f.name)); }),
    el('small', 'aside', 'Is one missing? Open this pane in that workbook too.'));
  chip.onclick = () => {
    box = el('div', 'cal files'); box.popover = 'auto'; draw(); document.body.append(box);
    box.ontoggle = e => { if (e.newState === 'closed') { box?.remove(); box = null; chip.style.anchorName = ''; } };
    chip.style.anchorName = '--cal'; box.showPopover(); box.querySelector('input').focus();
  };
  return { set, first: () => can()[0]?.name };
})();
