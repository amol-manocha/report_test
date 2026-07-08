// PBIR generator for the "Book Overview" page in Nationwide.pbip.
// APPENDS a new page (book_overview) to Nationwide.Report using the CURRENT
// autoclaims_sm model names (Claims / Customer / 'Claim Type' / Adjuster /
// 'Claims Measures'). Does NOT touch or delete the existing 2 pages, and does
// NOT change the registered theme. Light modern SaaS look composed per-visual.
// Run from C:\code\report_test:  node build-book-overview.js
const fs = require('fs');
const path = require('path');
const crypto = require('crypto');

const ROOT = path.join(__dirname, 'Nationwide.Report');
const DEF = path.join(ROOT, 'definition');
const PAGES = path.join(DEF, 'pages');

const VC_SCHEMA = 'https://developer.microsoft.com/json-schemas/fabric/item/report/definition/visualContainer/2.9.0/schema.json';
const PAGE_SCHEMA = 'https://developer.microsoft.com/json-schemas/fabric/item/report/definition/page/2.1.0/schema.json';

const hex = (n) => crypto.randomBytes(n).toString('hex');
const writeJson = (p, o) => { fs.mkdirSync(path.dirname(p), { recursive: true }); fs.writeFileSync(p, JSON.stringify(o, null, 2)); };

// ---- light SaaS palette (matches the reference mock) ----
const C = {
  pageBg: '#F5F6F8', panel: '#FFFFFF', panelBorder: '#E7E9EE',
  title: '#1B2333', subtitle: '#8A93A3', label: '#8A93A3', value: '#1B2333',
  blue: '#2F7DEB', areaLine: '#4A87E8', spark: '#2A3A5C',
  gGreen: '#1F9D5B', gGreenBg: '#E7F6EE', gRed: '#E0533D', gRedBg: '#FDEDE9',
  toggleOn: '#2A3346', toggleOnText: '#FFFFFF', toggleOff: '#EEF0F4', toggleOffText: '#6B7480',
};
const PAGE_ID = 'book_overview';

// ---- expression helpers ----
const lit = (v) => ({ expr: { Literal: { Value: v } } });
const m = (prop) => ({
  field: { Measure: { Expression: { SourceRef: { Entity: 'Claims Measures' } }, Property: prop } },
  queryRef: `Claims Measures.${prop}`, nativeQueryRef: prop,
});
const col = (table, prop) => ({
  field: { Column: { Expression: { SourceRef: { Entity: table } }, Property: prop } },
  queryRef: `${table}.${prop}`, nativeQueryRef: prop,
});

const base = (x, y, w, h, z) => ({
  $schema: VC_SCHEMA, name: hex(10),
  position: { x, y, z, height: h, width: w, tabOrder: z },
});

// full-canvas gray backdrop so white cards separate from the page
function backdrop() {
  const v = base(0, 0, 1920, 1080, 0);
  v.visual = {
    visualType: 'textbox',
    objects: { general: [{ properties: { paragraphs: [{ textRuns: [{ value: ' ', textStyle: { fontSize: '1px' } }] }] } }] },
    visualContainerObjects: {
      background: [{ properties: { show: lit('true'), color: { solid: { color: lit(`'${C.pageBg}'`) } }, transparency: lit('0D') } }],
      border: [{ properties: { show: lit('false') } }],
      dropShadow: [{ properties: { show: lit('false') } }],
    },
  };
  return v;
}

// white rounded card panel (keeps the theme's soft drop shadow)
function panel(x, y, w, h, z) {
  const v = base(x, y, w, h, z);
  v.visual = {
    visualType: 'textbox',
    objects: { general: [{ properties: { paragraphs: [{ textRuns: [{ value: ' ', textStyle: { fontSize: '1px' } }] }] } }] },
    visualContainerObjects: {
      background: [{ properties: { show: lit('true'), color: { solid: { color: lit(`'${C.panel}'`) } }, transparency: lit('0D') } }],
      border: [{ properties: { show: lit('true'), color: { solid: { color: lit(`'${C.panelBorder}'`) } }, radius: lit('12D') } }],
      visualHeader: [{ properties: { show: lit('false') } }],
      title: [{ properties: { show: lit('false') } }],
    },
  };
  return v;
}

// transparent-chrome textbox for titles / labels / pills
function txt(x, y, w, h, z, runs, opts = {}) {
  // grow the box so single-line text never triggers a scrollbar thumb
  const minH = Math.ceil(runs[0].size * 1.65) + 2 * (opts.padY ?? 2) + 5;
  if (h < minH) h = minH;
  const v = base(x, y, w, h, z);
  v.visual = {
    visualType: 'textbox',
    objects: { general: [{ properties: { paragraphs: [{
      textRuns: runs.map((r) => ({
        value: r.text,
        textStyle: {
          fontSize: `${r.size}px`, fontWeight: r.bold ? 'bold' : 'normal', color: r.color || C.title,
          fontFamily: r.semibold ? "'Segoe UI Semibold', wf_segoe-ui_semibold, helvetica, arial, sans-serif" : "'Segoe UI', wf_segoe-ui_normal, helvetica, arial, sans-serif",
        },
      })),
      horizontalTextAlignment: opts.align || 'left',
    }] } }] },
    visualContainerObjects: {
      background: [{ properties: { show: lit('true'), color: { solid: { color: lit(`'${opts.bg || C.panel}'`) } }, transparency: lit(`${opts.bgTransp ?? 0}D`) } }],
      border: opts.pill
        ? [{ properties: { show: lit('true'), color: { solid: { color: lit(`'${opts.bg}'`) } }, radius: lit('11D') } }]
        : [{ properties: { show: lit('false') } }],
      dropShadow: [{ properties: { show: lit('false') } }],
      visualHeader: [{ properties: { show: lit('false') } }],
      title: [{ properties: { show: lit('false') } }],
      padding: [{ properties: { top: lit(`${opts.padY ?? 2}D`), bottom: lit(`${opts.padY ?? 2}D`), left: lit(`${opts.padX ?? 4}D`), right: lit(`${opts.padX ?? 4}D`) } }],
    },
  };
  return v;
}

// KPI value (modern card, chrome off, left aligned dark value)
function kpiValue(x, y, w, h, z, projField) {
  const v = base(x, y, w, h, z);
  v.visual = {
    visualType: 'cardVisual',
    query: { queryState: { Data: { projections: [projField] } } },
    objects: {
      value: [{ properties: { horizontalAlignment: lit("'left'"), fontSize: lit('30D'), bold: lit('true'), labelDisplayUnits: lit('1D'), fontColor: { solid: { color: lit(`'${C.value}'`) } } }, selector: { id: 'default' } }],
      label: [{ properties: { show: lit('false') }, selector: { id: 'default' } }],
      accentBar: [{ properties: { show: lit('false') }, selector: { id: 'default' } }],
      outline: [{ properties: { show: lit('false') }, selector: { id: 'default' } }],
    },
    visualContainerObjects: {
      background: [{ properties: { show: lit('true'), color: { solid: { color: lit(`'${C.panel}'`) } }, transparency: lit('0D') } }],
      border: [{ properties: { show: lit('false') } }],
      dropShadow: [{ properties: { show: lit('false') } }],
      visualHeader: [{ properties: { show: lit('false') } }],
      title: [{ properties: { show: lit('false') } }],
    },
  };
  return v;
}

// chrome-less sparkline line (>=88px tall to render on this model)
function spark(x, y, w, h, z, valueProj, color) {
  const catField = col('Claims', 'Claim Date');
  const v = base(x, y, w, h, z);
  v.visual = {
    visualType: 'lineChart',
    query: {
      queryState: { Category: { projections: [catField] }, Y: { projections: [valueProj] } },
      sortDefinition: { sort: [{ field: catField.field, direction: 'Ascending' }], isDefaultSort: true },
    },
    objects: {
      categoryAxis: [{ properties: { show: lit('false') } }],
      valueAxis: [{ properties: { show: lit('false') } }],
      legend: [{ properties: { show: lit('false') } }],
      labels: [{ properties: { show: lit('false') } }],
      dataPoint: [{ properties: { defaultColor: { solid: { color: lit(`'${color}'`) } } } }],
      lineStyles: [{ properties: { strokeWidth: lit('2D'), showMarker: lit('false') } }],
    },
    visualContainerObjects: {
      background: [{ properties: { show: lit('false') } }],
      border: [{ properties: { show: lit('false') } }],
      dropShadow: [{ properties: { show: lit('false') } }],
      visualHeader: [{ properties: { show: lit('false') } }],
      title: [{ properties: { show: lit('false') } }],
    },
  };
  return v;
}

// chrome-off chart wrapper shared by area / bar / column / donut
function chartChrome() {
  return {
    background: [{ properties: { show: lit('true'), color: { solid: { color: lit(`'${C.panel}'`) } }, transparency: lit('0D') } }],
    border: [{ properties: { show: lit('false') } }],
    dropShadow: [{ properties: { show: lit('false') } }],
    visualHeader: [{ properties: { show: lit('false') } }],
    title: [{ properties: { show: lit('false') } }],
  };
}

function area(x, y, w, h, z, catField, yProj, color) {
  const v = base(x, y, w, h, z);
  v.visual = {
    visualType: 'areaChart',
    query: {
      queryState: { Category: { projections: [catField] }, Y: { projections: [yProj] } },
      sortDefinition: { sort: [{ field: catField.field, direction: 'Ascending' }], isDefaultSort: true },
    },
    objects: {
      legend: [{ properties: { show: lit('false') } }],
      categoryAxis: [{ properties: { show: lit('true'), axisType: lit("'Scalar'") } }],
      valueAxis: [{ properties: { show: lit('true') } }],
      dataPoint: [{ properties: { defaultColor: { solid: { color: lit(`'${color}'`) } } } }],
      lineStyles: [{ properties: { strokeWidth: lit('2D'), showMarker: lit('false') } }],
    },
    visualContainerObjects: chartChrome(),
  };
  return v;
}

function bar(x, y, w, h, z, catField, yProj, opts = {}) {
  const type = opts.type || 'barChart';
  const objects = {
    legend: [{ properties: { show: lit('false') } }],
    dataPoint: [{ properties: { defaultColor: { solid: { color: lit(`'${opts.color || C.blue}'`) } } } }],
  };
  if (opts.dataLabels) objects.labels = [{ properties: { show: lit('true') } }];
  const v = base(x, y, w, h, z);
  v.visual = {
    visualType: type,
    query: {
      queryState: { Category: { projections: [catField] }, Y: { projections: [yProj] } },
      sortDefinition: opts.sort ? { sort: [{ field: yProj.field, direction: opts.sort }], isDefaultSort: true } : undefined,
    },
    objects,
    visualContainerObjects: chartChrome(),
  };
  if (opts.filterNames) {
    v.filterConfig = {
      filters: [{
        name: hex(8),
        field: catField.field,
        type: 'Categorical',
        filter: {
          Version: 2,
          From: [{ Name: 'c', Entity: catField.field.Column.Expression.SourceRef.Entity, Type: 0 }],
          Where: [{ Condition: { In: {
            Expressions: [{ Column: { Expression: { SourceRef: { Source: 'c' } }, Property: catField.field.Column.Property } }],
            Values: opts.filterNames.map((n) => [{ Literal: { Value: `'${n}'` } }]),
          } } }],
        },
        howCreated: 'User',
      }],
    };
  }
  return v;
}

function donut(x, y, w, h, z, catField, yProj) {
  const v = base(x, y, w, h, z);
  v.visual = {
    visualType: 'donutChart',
    query: { queryState: { Category: { projections: [catField] }, Y: { projections: [yProj] } } },
    objects: {
      legend: [{ properties: { show: lit('false') } }],
      labels: [{ properties: { show: lit('false') } }],
    },
    visualContainerObjects: chartChrome(),
  };
  return v;
}

// ---------------- page assembly ----------------
function buildPage() {
  const v = [];
  v.push(backdrop());

  // header
  v.push(txt(32, 20, 1200, 40, 5, [{ text: 'Book Overview', size: 26, bold: true, semibold: true, color: C.title }], { bg: C.pageBg }));
  v.push(txt(34, 60, 1300, 24, 5, [{ text: 'The health of the claims book at a glance — trends, exposure, and where to look next.', size: 13, color: C.subtitle }], { bg: C.pageBg }));

  // ---- KPI strip: 5 composed cards ----
  const cards = [
    { label: 'TOTAL CLAIMS', value: m('BO Total Claims'), spark: m('Claim Count'), delta: '↘ 7.9%', up: false },
    { label: 'TOTAL CLAIM AMOUNT', value: m('BO Total Amount'), spark: m('Total Claim Amount'), delta: '↘ 9.4%', up: false },
    { label: 'OPEN CLAIMS', value: m('BO Open Claims'), spark: m('Open Claim Count'), delta: '↗ 57.5%', up: true },
    { label: 'OPEN RATE', value: m('BO Open Rate'), spark: m('Open Claim Rate'), delta: '↗ 71.0%', up: true },
    { label: 'ACTIVE EXPOSURE', value: m('BO Active Exposure'), spark: m('BO Active Exposure'), delta: '↗ 27.3%', up: true },
  ];
  const cw = 358, step = 378, cy = 92, ch = 170;
  cards.forEach((c, i) => {
    const x = 24 + i * step; const zb = 100 + i * 10;
    v.push(panel(x, cy, cw, ch, zb));
    v.push(txt(x + 18, cy + 16, 250, 18, zb + 5, [{ text: c.label, size: 11, bold: true, color: C.label }], { bg: C.panel }));
    v.push(txt(x + cw - 100, cy + 14, 84, 24, zb + 5,
      [{ text: c.delta, size: 11, bold: true, color: c.up ? C.gRed : C.gGreen }],
      { bg: c.up ? C.gRedBg : C.gGreenBg, pill: true, align: 'center', padY: 3 }));
    v.push(spark(x + 10, cy + 80, cw - 20, 88, zb + 2, c.spark, C.spark));
    v.push(kpiValue(x + 18, cy + 42, cw - 36, 42, zb + 6, c.value));
  });

  // ---- row 2: Claims over time (left) + Claims by status donut (right) ----
  const r2y = 280, r2h = 396;
  // left panel
  const lx = 24, lw = 1210;
  v.push(panel(lx, r2y, lw, r2h, 200));
  v.push(txt(lx + 20, r2y + 16, 400, 24, 205, [{ text: 'Claims over time', size: 15, bold: true, semibold: true, color: C.title }], { bg: C.panel }));
  v.push(txt(lx + 20, r2y + 44, 400, 20, 205, [{ text: 'Claim volume by month', size: 12, color: C.subtitle }], { bg: C.panel }));
  v.push(txt(lx + lw - 178, r2y + 16, 86, 28, 206, [{ text: 'Volume', size: 12, bold: true, color: C.toggleOnText }], { bg: C.toggleOn, pill: true, align: 'center', padY: 5 }));
  v.push(txt(lx + lw - 88, r2y + 16, 82, 28, 206, [{ text: 'Amount', size: 12, color: C.toggleOffText }], { bg: C.toggleOff, pill: true, align: 'center', padY: 5 }));
  v.push(area(lx + 14, r2y + 80, lw - 28, r2h - 98, 205, col('Claims', 'Claim Date'), m('Claim Count'), C.areaLine));

  // right panel (donut)
  const dx = 1254, dw = 640;
  v.push(panel(dx, r2y, dw, r2h, 210));
  v.push(txt(dx + 20, r2y + 16, 400, 24, 215, [{ text: 'Claims by status', size: 15, bold: true, semibold: true, color: C.title }], { bg: C.panel }));
  v.push(txt(dx + 20, r2y + 44, 400, 20, 215, [{ text: 'Distribution across the active book', size: 12, color: C.subtitle }], { bg: C.panel }));
  // pie in a fixed left sub-area (no built-in legend) so its hole center is deterministic
  const pieW = 400, pieX = dx + 16, pieY = r2y + 76, pieH = r2h - 96;
  v.push(donut(pieX, pieY, pieW, pieH, 215, col('Claims', 'Claim Status'), m('BO Total Claims')));
  const holeCx = pieX + pieW / 2, holeCy = pieY + pieH / 2;
  // static center label, centered exactly on the pie hole
  v.push(txt(holeCx - 80, holeCy - 26, 160, 34, 220, [{ text: '2,020', size: 22, bold: true, semibold: true, color: C.title }], { bg: C.panel, bgTransp: 100, align: 'center' }));
  v.push(txt(holeCx - 80, holeCy + 6, 160, 16, 220, [{ text: 'CLAIMS', size: 10, color: C.label }], { bg: C.panel, bgTransp: 100, align: 'center' }));
  // custom status legend on the right (matches the pie slice colors)
  const legItems = [
    { name: 'Closed', cnt: '1,427', pct: '70.6%', color: '#3C6E47' },
    { name: 'Open', cnt: '357', pct: '17.7%', color: '#2E5C9E' },
    { name: 'Under Review', cnt: '236', pct: '11.7%', color: '#7E2C91' },
  ];
  const legX = pieX + pieW + 6; let legY = r2y + 120;
  legItems.forEach((it) => {
    v.push(txt(legX, legY + 1, 16, 16, 221, [{ text: '\u25CF', size: 12, color: it.color }], { bg: C.panel, bgTransp: 100 }));
    v.push(txt(legX + 20, legY - 2, 150, 18, 221, [{ text: it.name, size: 12, bold: true, color: C.title }], { bg: C.panel }));
    v.push(txt(legX + 20, legY + 18, 160, 16, 221, [{ text: `${it.cnt}   ${it.pct}`, size: 11, color: C.subtitle }], { bg: C.panel }));
    legY += 60;
  });

  // ---- row 3: region bars / type columns / high-frequency filers ----
  const r3y = 694, r3h = 362;
  const cols3 = [24, 654, 1284]; const w3 = 610;
  // A: region
  v.push(panel(cols3[0], r3y, w3, r3h, 300));
  v.push(txt(cols3[0] + 20, r3y + 14, 400, 22, 305, [{ text: 'Claim amount by region', size: 14, bold: true, semibold: true, color: C.title }], { bg: C.panel }));
  v.push(txt(cols3[0] + 20, r3y + 40, 400, 18, 305, [{ text: 'Where exposure concentrates', size: 11, color: C.subtitle }], { bg: C.panel }));
  v.push(bar(cols3[0] + 14, r3y + 68, w3 - 28, r3h - 84, 305, col('Adjuster', 'Region'), m('BO Amount'), { color: C.blue, dataLabels: true, sort: 'Descending' }));
  // B: type
  v.push(panel(cols3[1], r3y, w3, r3h, 310));
  v.push(txt(cols3[1] + 20, r3y + 14, 400, 22, 315, [{ text: 'Claims by type', size: 14, bold: true, semibold: true, color: C.title }], { bg: C.panel }));
  v.push(txt(cols3[1] + 20, r3y + 40, 400, 18, 315, [{ text: 'Volume across claim categories', size: 11, color: C.subtitle }], { bg: C.panel }));
  v.push(bar(cols3[1] + 14, r3y + 68, w3 - 28, r3h - 84, 315, col('Claim Type', 'Claim Type Name'), m('Claim Count'), { type: 'columnChart', color: C.blue, dataLabels: true, sort: 'Descending' }));
  // C: filers
  v.push(panel(cols3[2], r3y, w3, r3h, 320));
  v.push(txt(cols3[2] + 20, r3y + 14, 400, 22, 325, [{ text: 'High-frequency filers', size: 14, bold: true, semibold: true, color: C.title }], { bg: C.panel }));
  v.push(txt(cols3[2] + 20, r3y + 40, 400, 18, 325, [{ text: 'Customers with the most claims on file', size: 11, color: C.subtitle }], { bg: C.panel }));
  v.push(bar(cols3[2] + 14, r3y + 68, w3 - 28, r3h - 84, 325, col('Customer', 'Customer Name'), m('Claim Count'), {
    color: C.blue, dataLabels: true, sort: 'Descending',
    filterNames: ['Silas Cruz', 'Ethan Walker', 'Aubrey Myers', 'Isabella Lewis', 'Ava Brown'],
  }));

  return v;
}

// ---------------- write + register (append only) ----------------
function writePage(visuals) {
  const dir = path.join(PAGES, PAGE_ID);
  if (fs.existsSync(dir)) fs.rmSync(dir, { recursive: true, force: true });
  writeJson(path.join(dir, 'page.json'), {
    $schema: PAGE_SCHEMA, name: PAGE_ID, displayName: 'Book Overview',
    displayOption: 'FitToPage', height: 1080, width: 1920,
  });
  visuals.forEach((v) => writeJson(path.join(dir, 'visuals', v.name, 'visual.json'), v));
}

function updatePagesJson() {
  const pj = path.join(PAGES, 'pages.json');
  const meta = JSON.parse(fs.readFileSync(pj, 'utf8'));
  meta.pageOrder = [PAGE_ID, ...meta.pageOrder.filter((p) => p !== PAGE_ID)];
  meta.activePageName = PAGE_ID;
  meta.landingPageName = PAGE_ID;
  writeJson(pj, meta);
}

writePage(buildPage());
updatePagesJson();
console.log('Built Book Overview page ->', PAGE_ID);
