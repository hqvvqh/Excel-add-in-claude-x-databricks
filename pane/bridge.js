/* Excel for the page. The add-in does the work (addin/Steps.cs); this file gives it a shape that reads like Office.js:
     Excel.run(async ctx => { const r = ctx.workbook.worksheets.getItem('Data').getRange('A1:B9'); r.load('values'); await ctx.sync(); return r.values; })
   Nothing happens before sync(), and a property can only be read after load() and sync(). Rows and columns count from 0. */
const Excel = (() => {
  const host = window.chrome?.webview, waiting = new Map();
  let runs = 0, last = 0, listeners = {}, setup = '{}';
  const post = m => host.postMessage(typeof m === 'string' ? m : JSON.stringify(m));
  host?.addEventListener('message', ({ data }) => {
    const m = JSON.parse(data);
    if (m.event) return listeners[m.event]?.(m);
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
    constructor(...a) { super(...a); this.worksheets = new Sheets(this, 'sheets', Sheet); this.tables = new Tables(this, 'tables', Table); this.names = new List(this, 'names', Name); this.pivotTables = new Pivots(this, 'pivots', Pivot); }
    getActiveChartOrNullObject() { return this.make(Chart, 'chart.active'); }
    getSelectedRanges() { return this.make(Range, 'selection'); }
    getActiveCell() { return this.make(Range, 'cell.active'); }
    setName(name, formula) { this.do('name.set', name, formula); }
    deleteName(name) { this.do('name.delete', name); }
    getSheetsFrom(workbook, sheets) { return this.ask('sheets.from', workbook, sheets); }  // copies them to the end of this one. workbook: the name of an open one, or the path of a file. null: only which sheets it has
    getPresentations() { return this.ask('slides.get'); }  // the ones that are open in PowerPoint: [{name, titles}], the first is in front
    addSlide(want, item = null) { return this.ask('slides.add', want, item); }  // want: title, text, as, file, fresh, slide. item: a chart or cells
    getSlideImage(file, slide) { return this.ask('slides.picture', file, slide); }
    tryOut(inputs, cases, results) { return this.ask('try', inputs.map(x => x.id), cases, results.map(x => x.id)); }  // what the cells in results give when those in inputs hold the values of each case. Nothing changes
    removeSlide(file, id, shapes) { this.do('slides.remove', file, id, shapes); }  // shapes: only these, from a slide that was there already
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
  class Pivots extends List {
    getItem(name) { return this.of.make(Pivot, 'pivot', name); }
    getItemOrNullObject(name) { return this.of.make(Pivot, 'pivot', name, true); }
    add(cell, source, name) { return this.of.make(Pivot, 'pivot.add', cell, source, name); }  // source: a range, or the name of a table
  }
  class Shapes extends List {
    getItem(name) { return this.of.make(Shape, 'shape', name); }
    add(kind, content, place) { return this.of.make(Shape, 'shape.add', kind, content, place); }  // 'text', or 'picture' with a base64 content
    addSlicer(of, field, place) { return this.of.make(Shape, 'slicer.add', of, field, place); }  // of a table or a pivot table
  }
  class Charts extends List {
    getItem(name) { return this.of.make(Chart, 'chart', name); }
    getItemOrNullObject(name) { return this.of.make(Chart, 'chart', name, true); }
    add(type, source, by) { return this.of.make(Chart, 'chart.add', type, source, by); }
  }

  class Sheet extends Thing {
    constructor(...a) { super(...a); this.tables = new Tables(this, 'tables', Table); this.charts = new Charts(this, 'charts', Chart); this.pivotTables = new Pivots(this, 'pivots', Pivot); this.shapes = new Shapes(this, 'shapes', Shape); }
    getRange(address = null) { return this.make(Range, 'range', address); }
    getRangeByIndexes(row, column, rows, columns) { return this.make(Range, 'range.at', row, column, rows, columns); }
    getUsedRange() { return this.make(Range, 'used'); }
    getUsedRangeOrNullObject() { return this.make(Range, 'filled'); }
    findAllOrNullObject(text) { return areas(this, 'find', text); }
    findErrorsOrNullObject(kind) { return areas(this, 'errors', kind); }  // 'Formulas' or 'Constants'
    freezeRows(n) { this.do('freeze', n, 0); }
    freeze(rows, columns) { this.do('freeze', rows, columns); }
    copy(name) { return this.make(Sheet, 'sheet.copy', name); }  // comes right after this one
    showLevels(rows, columns) { this.do('outline', rows, columns); }  // of grouped rows and columns
    removeFilter() { this.do('autofilter.off'); }
    showAll() { this.do('showall'); }
    getPage() { return this.ask('page.get'); }
    setPage(o) { this.do('page.set', o); }
    getNotes() { return this.ask('notes'); }
    getLinks() { return this.ask('links'); }
    calculate(formulas, most) { return this.ask('evaluate', formulas, most); }  // without writing: for each one [rows, columns, the first values], or a text that says why not
    getScenarios() { return this.ask('scenarios'); }  // [{name, cells, values, comment}]
    addScenario(name, cells, values, comment = null) { this.do('scenario.add', name, cells, values, comment); }
    showScenario(name) { this.do('scenario.show', name); }
    deleteScenario(name) { this.do('scenario.delete', name); }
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
    look(looks) { for (const [k, v] of Object.entries(looks)) this.do('range.look', k, v); }  // bold, italic, underline, strike, name, size, color, fill, align, valign, indent, wrap, numberFormat, columnWidth, rowHeight, rowHidden, columnHidden
    border(edge, style, color, weight = null) { this.do('border', edge, style, color, weight); }
    getLooks(names) { return this.ask('looks.get', ...names); }  // for setLooks, to undo
    setLooks(looks) { this.do('looks.set', looks); }
    autofitColumns() { this.do('autofit'); }
    clear(what) { this.do('clear', what === 'Contents'); }
    getEntireRow() { return this.make(Range, 'entire.row'); }
    insert(right = false) { this.do('insert', right); }  // the cells move down, or to the right
    remove(left = false) { this.do('remove', left); }  // the cells below move up, or those on the right to the left
    group(on, rows) { this.do('group', on, rows); }
    merge() { this.do('merge'); }
    unmerge() { this.do('unmerge'); }
    clearFormats() { this.do('clear.formats'); }
    copyTo(range, what = 'All', transpose = false) { this.do('copy', range, what, transpose); }  // All, Values, Formulas, Formats, ColumnWidths, ValuesAndNumberFormats
    moveTo(range) { this.do('cut', range); }
    seekGoal(target, input) { return this.ask('goal', target, input); }  // what this formula needs in the cell input: [number, result]. Nothing changes
    sort(keys, headers) { this.do('sort', keys, headers); }  // [[column from 0, descending], …]
    filter(column, criteria) { this.do('range.filter', column, criteria); }
    getShownRows() { return this.ask('shown'); }  // how many rows a filter leaves
    removeDuplicates(columns, headers) { this.do('duplicates', columns, headers); }
    setNote(text) { this.do('note.set', text); }  // null takes it away, and a comment too
    setLink(o) { this.do('link.set', o); }  // address or place, text, tip
    clearLinks() { this.do('link.clear'); }
    getRules() { return this.ask('rules'); }  // conditional formatting
    addRule(o) { this.do('rule.add', o); }
    deleteRule(i) { this.do('rule.delete', i); }
    clearRules() { this.do('rules.clear'); }
    getValidation() { return this.ask('validation.get'); }  // null: none, or not the same in all cells
    setValidation(o) { this.do('validation.set', o); }
    getFormulas(most) { return this.ask('formulas', most); }  // a formula that is copied down or across is one block: [row, column, rows, columns, formula of the first cell, the same number for the same formula]
    makeDataTable(row, column) { this.do('data.table', row, column); }  // the input cells for the values in the top row and in the first column, or null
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
    sort(keys) { this.do('table.sort', keys); }
    setTotal(column, how) { this.do('total.set', column, how); }  // None, Sum, Average, Count, CountNumbers, Min, Max
    toRange() { this.do('table.unlist'); }
    delete() { this.do('table.delete'); }
  }

  class Pivot extends Thing {
    getRange() { return this.ctx.workbook.worksheets.getItem(this.cells.slice(0, this.cells.lastIndexOf('!')).replace(/^'|'$/g, '').replace(/''/g, "'")).getRange(this.cells.slice(this.cells.lastIndexOf('!') + 1)); }  // after load('cells')
    setFields(place, fields) { this.do('pivot.fields', place, fields); }  // 'rows', 'columns', 'filters': [{field, items}], 'values': [{field, function, name, format}]
    group(field, units) { return this.ask('pivot.group', field, units); }  // dates by days, months, quarters, years: [[years, name of its field], …], the largest first. null takes the groups away
    setCalculated(name, formula) { this.do('pivot.calculated', name, formula); }  // null takes it away
    sortBy(field, order, by = null) { this.do('pivot.sort', field, order, by); }  // ascending, descending, manual. by: one of the values
    set(o) { for (const [k, v] of Object.entries(o)) this.do('pivot.set', k, v); }  // name, source, layout, style, grandRows, grandColumns, subtotals, repeatLabels
    refresh() { this.do('pivot.refresh'); }
    delete() { this.do('pivot.delete'); }
  }
  class Shape extends Thing {
    set(o) { for (const [k, v] of Object.entries(o)) this.do('shape.set', k, v); }  // name, text, place, fill, border, color, size, bold
    delete() { this.do('shape.delete'); }
  }
  class Series extends Thing { set(o) { for (const [k, v] of Object.entries(o)) this.do('series.set', k, v); } }  // chartType, axisGroup, name, line, fill, labels, labelFormat, trendline
  class Chart extends Thing {
    constructor(...a) { super(...a); this.series = new List(this, 'series', Series); }
    set(o) { for (const [k, v] of Object.entries(o)) this.do('chart.set', k, v); }  // name, chartType, title, titleSize, titleBold, legend, legendPosition, gridlines, axisFormat, axisMin, axisMax, valueTitle, categoryTitle, gapWidth
    setData(range, by) { this.do('chart.data', range, by); }
    setPosition(from, to) { this.do('chart.place', from, to); }
    getImage() { return this.ask('chart.picture'); }
    delete() { this.do('chart.delete'); }
  }

  const content = p => function (v) { this.do('range.set', p, v); };  // one value for every cell, or rows; null leaves a cell as it is
  const table = p => function (v) { this.do('table.set', p, v); };
  props(Workbook, 'book.get', 'name,protected,calculationMode', { calculationMode(v) { this.do('book.calculation', v); } });
  const sheetSet = p => function (v) { this.do('sheet.set', p, v); };
  props(Sheet, 'sheet.get', 'name,visibility,protected,position,tabColor,gridlines,filter,isFiltered,circular', Object.fromEntries(['name', 'visibility', 'position', 'tabColor', 'gridlines'].map(p => [p, sheetSet(p)])));  // position counts from 1
  props(Range, 'range.get', 'address,rowIndex,columnIndex,rowCount,columnCount,cellCount,values,formulas,formulasR1C1,text,numberFormat,columnWidth',
    { values: content('values'), formulas: content('formulas'), formulasR1C1: content('formulasR1C1'), numberFormat(v) { this.look({ numberFormat: v }); } });
  props(Table, 'table.get', 'name,mark,style,showHeaders,showTotals,isDataFiltered,criteria', { name: table('name'), mark: table('mark'), showTotals: table('showTotals'), style: table('style') });
  props(Pivot, 'pivot.get', 'name,cells,source,fields,rows,columns,filters,values,calculated,groups,sort');
  props(Shape, 'shape.get', 'name,kind,cells,text');
  props(Chart, 'chart.get', 'name,chartType');
  props(Series, '', 'name');
  props(Name, '', 'name,formula,visible');

  /* What the page keeps inside the workbook. get() gives what was read last and needs no waiting. A colleague who has the same file open can have changed it since: read() looks again */
  const readSetup = () => run(async ctx => { const s = ctx.workbook.ask('setup.get'); await ctx.sync(); setup = s.value || '{}'; });
  const settings = {
    read: readSetup,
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
  /* A message of Windows for a user who works in another window. The add-in shows it only when this window of Excel is not in front */
  const notify = (title, text) => { if (host) post({ notify: title, text }); };
  return { run, start, settings, notify, Range, Context, startServer: () => post('start') };
})();
