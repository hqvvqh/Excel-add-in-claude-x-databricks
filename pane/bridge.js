/* Excel for the page. The add-in does the work (addin/Steps.cs); this file gives it a shape that reads like Office.js:
     Excel.run(async ctx => { const r = ctx.workbook.worksheets.getItem('Data').getRange('A1:B9'); r.load('values'); await ctx.sync(); return r.values; })
   Nothing happens before sync(), and a property can only be read after load() and sync(). Rows and columns count from 0. */
const Excel = (() => {
  const host = window.chrome?.webview, waiting = new Map();
  let runs = 0, last = 0, listeners = {}, setup = '{}';
  const post = m => host.postMessage(typeof m === 'string' ? m : JSON.stringify(m));
  host?.addEventListener('message', ({ data }) => {
    const m = JSON.parse(data);
    if (m.event) return listeners[m.event]?.();
    waiting.get(m.id)?.(m); waiting.delete(m.id);
  });

  class Context {
    constructor() { this.run = ++runs; this.made = 0; this.steps = []; this.then = []; this.workbook = new Workbook(this, 0); }
    /* to: a number for what the step makes, on: the number of what it works on, then: gets the answer */
    step(name, to, on, args = [], then) { this.steps.push([name, to, on, ...args.map(a => a instanceof Thing ? a.id : a)]); this.then.push(then); }
    async sync() {
      const { steps, then } = this; this.steps = []; this.then = [];
      if (!steps.length) return;
      const { values, error } = await new Promise(ok => { waiting.set(++last, ok); post({ id: last, run: this.run, steps }); });
      values?.forEach((v, i) => then[i]?.(v));
      if (error) throw Object.assign(new Error(error.text), { code: error.code });
    }
  }
  async function run(work) {
    const ctx = new Context();
    try { const r = await work(ctx); await ctx.sync(); return r; } finally { post({ end: ctx.run }); }
  }

  class Thing {
    constructor(ctx, id, got = {}) { this.ctx = ctx; this.id = id; this.got = got; }
    do(step, ...args) { this.ctx.step(step, 0, this.id, args); }
    ask(step, ...args) { const out = {}; this.ctx.step(step, 0, this.id, args, v => { out.value = v; }); return out; }  // .value is there after sync()
    make(Kind, step, ...args) { const o = new Kind(this.ctx, ++this.ctx.made); this.ctx.step(step, o.id, this.id, args, there => { o.got.isNullObject = !there; }); return o; }
    load(names) { names = names.split(','); this.ctx.step(this.constructor.get, 0, this.id, names, v => v?.forEach((x, i) => { this.got[names[i]] = x; })); }
    read(name) { if (!(name in this.got)) throw new Error(`“${name}” was not loaded`); return this.got[name]; }
    get isNullObject() { return this.read('isNullObject'); }
  }
  /* The step that reads a kind of thing, its properties, and how to change some of them */
  const props = (Kind, get, names, set = {}) => {
    Kind.get = get;
    for (const n of names.split(',')) Object.defineProperty(Kind.prototype, n, { configurable: true, get() { return this.read(n); }, set: set[n] || (() => { throw new Error(`“${n}” cannot be changed`); }) });
  };
  /* The sheets, tables, names or charts of something. After load('items/name') and sync() they are in .items */
  class List {
    constructor(of, step, Kind) { this.of = of; this.step = step; this.Kind = Kind; }
    load(names) {
      names = names.split(',').map(n => n.replace('items/', ''));
      this.of.ctx.step(this.step, 0, this.of.id, names, rows => { this.items = (rows || []).map(([id, ...v]) => new this.Kind(this.of.ctx, id, Object.fromEntries(names.map((n, i) => [n, v[i]])))); });
    }
  }
  /* Cells that a search found: the first ones as ranges in .items, and how many there are in all */
  class Areas extends Thing {
    get cellCount() { return this.read('count'); }
    get items() { return this.read('areas').map(([rowIndex, columnIndex, rowCount, columnCount]) => ({ rowIndex, columnIndex, rowCount, columnCount })); }
  }
  const areas = (of, step, ...args) => { const a = new Areas(of.ctx, 0); of.ctx.step(step, 0, of.id, args, v => { a.got = { isNullObject: !v, ...v }; }); return a; };

  class Workbook extends Thing {
    constructor(...a) { super(...a); this.worksheets = new Sheets(this, 'sheets', Sheet); this.tables = new Tables(this, 'tables', Table); this.names = new List(this, 'names', Name); }
    getActiveChartOrNullObject() { return this.make(Chart, 'chart.active'); }
    getSelectedRanges() { return this.make(Range, 'selection'); }
    getActiveCell() { return this.make(Range, 'cell.active'); }
  }
  class Name extends Thing {}
  class Sheets extends List {
    getItem(name) { return this.of.make(Sheet, 'sheet', name); }
    getItemOrNullObject(name) { return this.of.make(Sheet, 'sheet', name, true); }
    getActiveWorksheet() { return this.of.make(Sheet, 'sheet', null); }
    getFirst() { return this.of.make(Sheet, 'sheet', 1); }
    add(name) { return this.of.make(Sheet, 'sheet.add', name); }
  }
  class Tables extends List {
    getItem(name) { return this.of.make(Table, 'table', name); }
    getItemOrNullObject(name) { return this.of.make(Table, 'table', name, true); }
    add(range, headers) { return this.of.make(Table, 'table.add', range, headers); }
  }
  class Charts extends List {
    getItem(name) { return this.of.make(Chart, 'chart', name); }
    getItemOrNullObject(name) { return this.of.make(Chart, 'chart', name, true); }
    add(type, source, by) { return this.of.make(Chart, 'chart.add', type, source, by); }
  }

  class Sheet extends Thing {
    constructor(...a) { super(...a); this.tables = new Tables(this, 'tables', Table); this.charts = new Charts(this, 'charts', Chart); }
    getRange(address = null) { return this.make(Range, 'range', address); }
    getRangeByIndexes(row, column, rows, columns) { return this.make(Range, 'range.at', row, column, rows, columns); }
    getUsedRange() { return this.make(Range, 'used'); }
    getUsedRangeOrNullObject() { return this.make(Range, 'filled'); }
    findAllOrNullObject(text) { return areas(this, 'find', text); }
    findErrorsOrNullObject(kind) { return areas(this, 'errors', kind); }  // 'Formulas' or 'Constants'
    freezeRows(n) { this.do('freeze', n); }
    activate() { this.do('activate'); }
    protect() { this.do('protect'); }
    unprotect() { this.do('unprotect'); }
    delete() { this.do('sheet.delete'); }
  }

  class Range extends Thing {
    getCell(row, column) { return this.make(Range, 'cell', row, column); }
    getRow(i) { return this.make(Range, 'row', i); }
    getColumn(i) { return this.make(Range, 'column', i); }
    getLastRow() { return this.make(Range, 'last.row'); }
    getOffsetRange(rows, columns) { return this.make(Range, 'offset', rows, columns); }
    getResizedRange(rows, columns) { return this.make(Range, 'resized', rows, columns); }  // so many more
    getRowsBelow(n) { return this.make(Range, 'below', n); }
    getColumnsAfter(n) { return this.make(Range, 'after', n); }
    getEntireColumn() { return this.make(Range, 'entire.column'); }
    getIntersection(range) { return this.make(Range, 'intersection', range); }
    getUsedRangeOrNullObject() { return this.make(Range, 'filled'); }
    getMergedAreasOrNullObject() { return areas(this, 'merged'); }
    getTables() { return new List(this, 'tables', Table); }
    get worksheet() { return this.make(Sheet, 'sheet.of'); }
    look(looks) { for (const [k, v] of Object.entries(looks)) this.do('range.look', k, v); }  // bold, italic, name, size, color, fill, align, wrap, numberFormat, columnWidth
    border(edge, style, color) { this.do('border', edge, style, color); }
    getLooks(names) { return this.ask('looks.get', ...names); }  // for setLooks, to undo
    setLooks(looks) { this.do('looks.set', looks); }
    autofitColumns() { this.do('autofit'); }
    clear(what) { this.do('clear', what === 'Contents'); }
    insert() { this.do('insert'); }  // the cells move down
    merge() { this.do('merge'); }
    select() { this.do('select'); }
    getImage() { return this.ask('picture'); }
  }

  class Table extends Thing {
    getRange() { return this.make(Range, 'table.range'); }
    getHeaderRowRange() { return this.make(Range, 'table.header'); }
    getDataBodyRange() { return this.make(Range, 'table.body'); }
    getTotalRange(column) { return this.make(Range, 'table.total', column); }
    get worksheet() { return this.make(Sheet, 'sheet.of'); }
    resize(range) { this.do('table.resize', range); }
    addColumn() { this.do('column.add'); }  // at the end, Excel gives it a name
    deleteColumn(name) { this.do('column.delete', name); }
    filter(column, criteria) { this.do('filter', column, criteria); }  // a name, or a place from 0
    clearFilters() { this.do('filter.clear'); }
    delete() { this.do('table.delete'); }
  }

  class Series extends Thing { set(o) { for (const [k, v] of Object.entries(o)) this.do('series.set', k, v); } }  // chartType, axisGroup, name, line, fill, labels, labelFormat
  class Chart extends Thing {
    constructor(...a) { super(...a); this.series = new List(this, 'series', Series); }
    set(o) { for (const [k, v] of Object.entries(o)) this.do('chart.set', k, v); }  // name, chartType, title, titleSize, titleBold, legend, legendPosition, gridlines, axisFormat, gapWidth
    setData(range, by) { this.do('chart.data', range, by); }
    setPosition(from, to) { this.do('chart.place', from, to); }
    getImage() { return this.ask('chart.picture'); }
    delete() { this.do('chart.delete'); }
  }

  const content = p => function (v) { this.do('range.set', p, v); };  // one value for every cell, or rows; null leaves a cell as it is
  const table = p => function (v) { this.do('table.set', p, v); };
  props(Workbook, 'book.get', 'name,protected,calculationMode', { calculationMode(v) { this.do('book.calculation', v); } });
  props(Sheet, 'sheet.get', 'name,visibility,protected');
  props(Range, 'range.get', 'address,rowIndex,columnIndex,rowCount,columnCount,cellCount,values,formulas,formulasR1C1,text,numberFormat,columnWidth',
    { values: content('values'), formulas: content('formulas'), formulasR1C1: content('formulasR1C1'), numberFormat(v) { this.look({ numberFormat: v }); } });
  props(Table, 'table.get', 'name,mark,style,showHeaders,showTotals,isDataFiltered,criteria', { name: table('name'), mark: table('mark'), showTotals: table('showTotals'), style: table('style') });
  props(Chart, 'chart.get', 'name,chartType');
  props(Series, '', 'name');
  props(Name, '', 'name,formula,visible');

  /* What the page keeps inside the workbook: read at the start, so that get() needs no waiting */
  const readSetup = () => run(async ctx => { const s = ctx.workbook.ask('setup.get'); await ctx.sync(); setup = s.value || '{}'; });
  const settings = {
    get: () => JSON.parse(setup),
    set: value => run(async ctx => { const s = JSON.stringify(value); ctx.workbook.do('setup.set', s); await ctx.sync(); setup = s; }),
  };
  /* on: what to do at 'selection', 'workbook' (another file, or a new name), 'quote', 'tables', 'settings' and 'busy'. False when this page is not in Excel */
  async function start(on) {
    if (!host) return false;
    await readSetup();
    listeners = { ...on, workbook: () => readSetup().then(on.workbook) };
    post('ready');
    return true;
  }
  return { run, start, settings, Range, Context, startServer: () => post('start') };
})();
