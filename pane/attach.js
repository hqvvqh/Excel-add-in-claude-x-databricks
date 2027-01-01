/* Pictures and files in the chat: paste, drop, or the paper clip. The assistant keeps them on this computer and gives them to Claude with the message. Uses helpers from app.js. */
const Attach = (() => {
  const MOST = 10, MAX = 30e6, EDGE = 2000, LIGHT = 3.5e6;  // files in a message, bytes, pixels, and bytes of a picture that Claude takes as it is
  const token = document.querySelector('meta[name=token]').content, clip = $('attach-file');
  let list = [], loading = 0;
  const isImage = f => /\.(png|jpe?g|gif|webp)$/i.test(f.name), url = f => '/attached/' + f.id.split('/').map(encodeURIComponent).join('/');

  /* Claude sees pictures at 2,000 pixels at most, so a photo or a large screenshot is made smaller first */
  async function shrink(file) {
    if (!/^image\/(png|jpeg|gif|webp|bmp)$/.test(file.type)) return file;
    const b = await createImageBitmap(file).catch(() => { throw new Error(`${file.name} cannot be opened as a picture`); }), k = Math.min(1, EDGE / Math.max(b.width, b.height));
    if (k === 1 && file.size <= LIGHT && file.type !== 'image/bmp') return isImage(file) ? file : new File([file], file.name + '.' + file.type.slice(6), { type: file.type });  // e.g. .jfif
    const c = Object.assign(document.createElement('canvas'), { width: Math.round(b.width * k), height: Math.round(b.height * k) }), g = c.getContext('2d');
    g.imageSmoothingQuality = 'high'; g.drawImage(b, 0, 0, c.width, c.height);
    const as = (type, q) => new Promise(ok => c.toBlob(ok, type, q)), name = file.name.replace(/\.\w+$/, '');
    const png = file.type === 'image/jpeg' ? null : await as('image/png');
    if (png && png.size <= LIGHT) return new File([png], name + '.png', { type: 'image/png' });
    g.globalCompositeOperation = 'destination-over'; g.fillStyle = '#fff'; g.fillRect(0, 0, c.width, c.height);  // JPEG has no transparency
    return new File([await as('image/jpeg', .88)], name + '.jpg', { type: 'image/jpeg' });
  }
  async function add(files) {
    if (!ready) return;
    tab('chat');
    for (const file of files) {
      if (list.length + loading >= MOST) { toast(`A message can hold ${MOST} files`); break; }
      loading++; show();
      try {
        const f = await shrink(file);
        if (f.size > MAX) throw new Error(`${file.name} is larger than 30 MB`);
        const r = await fetch('/attach?name=' + encodeURIComponent(f.name), { method: 'POST', headers: { 'x-token': token }, body: f }).catch(() => null);
        if (!r?.ok) throw new Error(`Could not attach ${file.name}`);  // e.g. a folder
        list.push(await r.json());
      } catch (e) { toast(e.message); }
      loading--; show();
    }
    input.focus();
  }
  /* What is in the message box: a small picture, or the name of the file */
  function show() {
    $('files').replaceChildren(...list.map(f => {
      const x = btn('', 'icon', () => { list = list.filter(y => y !== f); show(); input.focus(); }); x.ariaLabel = `Remove ${f.name}`; x.append(icon('x'));
      return el('div', isImage(f) ? 'thumb' : 'thumb named', face(f), x);
    }), ...(loading ? [el('div', 'thumb loading')] : []));
    sync();
  }
  const face = f => { if (!isImage(f)) return el('span', '', Paths.sign(f.name), f.name); const i = el('img'); i.src = url(f); i.alt = i.title = f.name; i.onerror = () => i.replaceWith(el('span', '', Paths.sign(f.name), f.name)); return i; };  // attached files go after 60 days
  /* What was sent, in the chat */
  const sent = files => files?.length ? el('div', 'sent', ...files.map(f => el('div', isImage(f) ? 'thumb' : 'thumb named', face(f)))) : null;
  const take = () => { const l = list; list = []; show(); return l; };

  $('btn-attach').onclick = () => clip.click();
  clip.onchange = () => { add([...clip.files]); clip.value = ''; };
  document.addEventListener('paste', e => {
    if (e.target.closest?.('aside, #data')) return;
    const files = [...e.clipboardData.files];
    if (!files.length || e.clipboardData.getData('text/plain')) return;  // cells from Excel come with a picture too, but there the text is wanted
    e.preventDefault(); add(files);
  });
  /* Dropped anywhere: otherwise the pane would open the file and the chat would be gone */
  const holds = e => e.dataTransfer?.types.includes('Files');
  document.addEventListener('dragover', e => { if (holds(e)) { e.preventDefault(); document.body.classList.add('drop'); } });
  document.addEventListener('dragleave', e => { if (!e.relatedTarget) document.body.classList.remove('drop'); });
  document.addEventListener('drop', e => { document.body.classList.remove('drop'); if (holds(e)) { e.preventDefault(); add([...e.dataTransfer.files]); } });
  return { add, take, sent, put: files => { list = files; show(); }, any: () => list.length > 0, loading: () => loading > 0 };
})();
