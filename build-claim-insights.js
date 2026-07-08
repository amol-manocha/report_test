// PBIR generator: adds a "Claim Insights" page to exec_insights.Report.
// A dark "System Performance Comparison"–style dashboard comparing the two
// highest-volume claim types (Collision = "System A", Glass Damage = "System B")
// against the live autoclaims_sm model (workspace Amol_dev).
// Metric mapping: Total Requests=Claim Count, Success Rate=Closed Claim Rate,
// Avg Response Time=Avg Days Open, Error Rate=Open Claim Rate.
// Uses hidden helper measures (CI *) already created on the model.
// Run from C:\code\report_test:  node build-claim-insights.js
const fs = require('fs');
const path = require('path');
const crypto = require('crypto');

const ROOT = path.join(__dirname, 'exec_insights.Report');
const DEF = path.join(ROOT, 'definition');
const PAGES = path.join(DEF, 'pages');
const PAGE_ID = 'claim_insights';
const PAGE_DIR = path.join(PAGES, PAGE_ID);
const VIS_DIR = path.join(PAGE_DIR, 'visuals');

const VC_SCHEMA = 'https://developer.microsoft.com/json-schemas/fabric/item/report/definition/visualContainer/2.10.0/schema.json';
const PAGE_SCHEMA = 'https://developer.microsoft.com/json-schemas/fabric/item/report/definition/page/2.1.0/schema.json';

const hex = (n) => crypto.randomBytes(n).toString('hex');
const writeJson = (p, o) => { fs.mkdirSync(path.dirname(p), { recursive: true }); fs.writeFileSync(p, JSON.stringify(o, null, 2)); };

// ---- dark comparison palette ----
const C = {
  pageBg: '#0A0E1A',
  panelBg: '#121A2C', panelBorder: '#243049',
  chip: '#1A2236', chipBorder: '#2A3650',
  textMain: '#E6EAF2', textMuted: '#8A93A8', textDim: '#5E6781',
  blue: '#3B82F6', blueVal: '#60A5FA',
  green: '#22C55E', greenVal: '#4ADE80',
  divider: '#1E2840',
  FONT: "'Segoe UI', wf_segoe-ui_normal, helvetica, arial, sans-serif",
  FONT_SB: "'Segoe UI Semibold', wf_segoe-ui_semibold, helvetica, arial, sans-serif",
};

// ---- expression helpers ----
const lit = (v) => ({ expr: { Literal: { Value: v } } });
const measureField = (prop, table = 'Claims Measures') => ({
  field: { Measure: { Expression: { SourceRef: { Entity: table } }, Property: prop } },
  queryRef: `${table}.${prop}`, nativeQueryRef: prop,
});
const columnField = (table, prop) => ({
  field: { Column: { Expression: { SourceRef: { Entity: table } }, Property: prop } },
  queryRef: `${table}.${prop}`, nativeQueryRef: prop,
});

const VISUALS = [];
const add = (v) => { VISUALS.push(v); return v; };
const base = (x, y, w, h, z) => ({ $schema: VC_SCHEMA, name: hex(10), position: { x, y, z, height: h, width: w, tabOrder: z } });

// Plain text box (one paragraph, multiple coloured runs). Optional bg / border.
function tb(x, y, w, h, z, runs, opts = {}) {
  const paras = [{
    textRuns: runs.map((r) => ({
      value: r.text,
      textStyle: {
        fontSize: `${r.size || 12}px`,
        fontWeight: r.bold ? 'bold' : 'normal',
        color: r.color || C.textMain,
        fontStyle: r.italic ? 'italic' : 'normal',
        fontFamily: r.semibold ? C.FONT_SB : C.FONT,
      },
    })),
    horizontalTextAlignment: opts.align || 'left',
  }];
  const vco = {
    background: [{ properties: { show: lit(opts.bg ? 'true' : 'false'), ...(opts.bg ? { color: { solid: { color: lit(`'${opts.bg}'`) } }, transparency: lit('0D') } : {}) } }],
    border: [{ properties: { show: lit(opts.border ? 'true' : 'false'), ...(opts.border ? { color: { solid: { color: lit(`'${opts.border}'`) } }, radius: lit(`${opts.radius ?? 8}D`) } : {}) } }],
    dropShadow: [{ properties: { show: lit('false') } }],
    padding: [{ properties: { top: lit(`${opts.pad ?? 0}D`), bottom: lit(`${opts.pad ?? 0}D`), left: lit(`${opts.padX ?? opts.pad ?? 0}D`), right: lit(`${opts.padX ?? opts.pad ?? 0}D`) } }],
  };
  return add({ ...base(x, y, w, h, z), visual: { visualType: 'textbox', objects: { general: [{ properties: { paragraphs: paras } }] }, visualContainerObjects: vco } });
}

// Solid rounded panel / chip (empty textbox used as a shape).
function rect(x, y, w, h, z, bg, border, radius = 12) {
  return tb(x, y, w, h, z, [{ text: ' ', size: 1, color: bg }], { bg, border, radius });
}

// KPI card: small muted label on top (container title), big coloured value below.
// Uses the CLASSIC `card` visual (not modern cardVisual) so the dark container
// background + outline actually render — the modern card forces a white inner surface
// from the theme that can't be overridden per-visual.
function kpi(x, y, w, h, z, label, prop, valColor) {
  return add({
    ...base(x, y, w, h, z),
    visual: {
      visualType: 'card',
      query: { queryState: { Values: { projections: [measureField(prop)] } } },
      objects: {
        labels: [{ properties: {
          color: { solid: { color: lit(`'${valColor}'`) } },
          fontSize: lit('26D'), bold: lit('true'), labelDisplayUnits: lit('0D'),
        } }],
        categoryLabels: [{ properties: { show: lit('false') } }],
        wordWrap: [{ properties: { show: lit('false') } }],
      },
      visualContainerObjects: {
        background: [{ properties: { show: lit('true'), color: { solid: { color: lit(`'${C.chip}'`) } }, transparency: lit('0D') } }],
        border: [{ properties: { show: lit('true'), color: { solid: { color: lit(`'${C.chipBorder}'`) } }, radius: lit('8D') } }],
        dropShadow: [{ properties: { show: lit('false') } }],
        title: [{ properties: {
          show: lit('true'), text: lit(`'${label}'`), fontSize: lit('10D'), bold: lit('false'),
          fontColor: { solid: { color: lit(`'${C.textMuted}'`) } }, alignment: lit("'left'"),
        } }],
        subTitle: [{ properties: { show: lit('false') } }],
      },
    },
  });
}

// "At a Glance" verdict card: text measure, right-aligned, coloured. Transparent.
function glance(x, y, w, h, z, prop, valColor) {
  return add({
    ...base(x, y, w, h, z),
    visual: {
      visualType: 'cardVisual',
      query: { queryState: { Data: { projections: [measureField(prop)] } } },
      objects: {
        outline: [{ properties: { show: lit('false') }, selector: { id: 'default' } }],
        label: [{ properties: { show: lit('false') }, selector: { id: 'default' } }],
        value: [{ properties: {
          horizontalAlignment: lit("'right'"),
          fontSize: lit('13D'), bold: lit('true'),
          fontColor: { solid: { color: lit(`'${valColor}'`) } },
        }, selector: { id: 'default' } }],
      },
      visualContainerObjects: {
        background: [{ properties: { show: lit('true'), color: { solid: { color: lit(`'${C.panelBg}'`) } }, transparency: lit('0D') } }],
        dropShadow: [{ properties: { show: lit('false') } }],
        title: [{ properties: { show: lit('false') } }],
        subTitle: [{ properties: { show: lit('false') } }],
      },
    },
  });
}

// Dark two-series line chart (A=blue, B=green) over Claim Date. Transparent bg.
function lchart(x, y, w, h, z, aProp, bProp) {
  const ya = measureField(aProp), yb = measureField(bProp);
  return add({
    ...base(x, y, w, h, z),
    visual: {
      visualType: 'lineChart',
      query: {
        queryState: {
          Category: { projections: [columnField('Claims', 'Claim Date')] },
          Y: { projections: [ya, yb] },
        },
        sortDefinition: { sort: [{ field: columnField('Claims', 'Claim Date').field, direction: 'Ascending' }], isDefaultSort: true },
      },
      objects: {
        legend: [{ properties: { show: lit('false') } }],
        labels: [{ properties: { show: lit('false') } }],
        lineStyles: [{ properties: { strokeWidth: lit('2D'), showMarker: lit('false') } }],
        dataPoint: [
          { properties: { fill: { solid: { color: lit(`'${C.blue}'`) } } }, selector: { metadata: ya.queryRef } },
          { properties: { fill: { solid: { color: lit(`'${C.green}'`) } } }, selector: { metadata: yb.queryRef } },
        ],
        categoryAxis: [{ properties: { labelColor: { solid: { color: lit(`'${C.textDim}'`) } }, fontSize: lit('8D') } }],
        valueAxis: [{ properties: { labelColor: { solid: { color: lit(`'${C.textDim}'`) } }, fontSize: lit('9D') } }],
      },
      visualContainerObjects: { background: [{ properties: { show: lit('true'), color: { solid: { color: lit(`'${C.panelBg}'`) } }, transparency: lit('0D') } }], dropShadow: [{ properties: { show: lit('false') } }], title: [{ properties: { show: lit('false') } }], subTitle: [{ properties: { show: lit('false') } }] },
    },
  });
}

// =================== build the page ===================
// ---- header band ----
rect(24, 20, 1872, 72, 10, C.panelBg, C.panelBorder, 12);
rect(44, 38, 36, 36, 20, C.blue, null, 8);
tb(50, 44, 28, 24, 30, [{ text: '\uD83D\uDCCA', size: 15 }], { align: 'center' });
tb(96, 28, 900, 30, 30, [{ text: 'System Performance Comparison', size: 21, bold: true, semibold: true, color: C.textMain }]);
tb(96, 60, 900, 20, 30, [{ text: 'Compare key metrics between two claim types', size: 12, color: C.textMuted }]);
rect(1612, 38, 284, 40, 20, C.chip, C.chipBorder, 8);
tb(1628, 47, 256, 22, 30, [{ text: '\uD83D\uDCC5  All Claim Dates  \u25BE', size: 12, color: C.textMuted }]);

// ---- filters panel ----
rect(24, 112, 260, 300, 10, C.panelBg, C.panelBorder, 12);
tb(44, 130, 220, 24, 30, [{ text: '\u25BC  Filters', size: 14, bold: true, semibold: true, color: C.textMain }]);
const filt = [
  ['Date Range', 'Last 31 Days  \u25BE', null],
  ['System 1', '\uD83D\uDD35  Collision  \u25BE', null],
  ['System 2', '\uD83D\uDFE2  Glass Damage  \u25BE', null],
];
let fy = 168;
filt.forEach(([lab, val]) => {
  tb(44, fy, 220, 16, 30, [{ text: lab, size: 11, color: C.textMuted }]);
  rect(44, fy + 18, 216, 34, 20, C.chip, C.chipBorder, 8);
  tb(56, fy + 26, 200, 18, 30, [{ text: val, size: 12, color: C.textMain }]);
  fy += 64;
});
rect(44, fy + 6, 216, 36, 20, C.chip, C.chipBorder, 8);
tb(44, fy + 15, 216, 18, 30, [{ text: '\u21BB  Clear Filters', size: 12, color: C.textMuted }], { align: 'center' });

// ---- System A panel (Collision, blue) ----
function metricPanel(px, headerRuns, suffix, valColor) {
  rect(px, 112, 470, 300, 10, C.panelBg, C.panelBorder, 12);
  tb(px + 20, 130, 430, 28, 30, headerRuns);
  const cells = [
    ['Total Requests', `CI Requests ${suffix}`],
    ['Success Rate', `CI Success ${suffix}`],
    ['Avg Response Time', `CI Response ${suffix}`],
    ['Error Rate', `CI Error ${suffix}`],
  ];
  const cx = [px + 20, px + 247];
  const cy = [176, 290];
  cells.forEach((c, i) => kpi(cx[i % 2], cy[i < 2 ? 0 : 1], 207, 104, 100, c[0], c[1], valColor));
}
metricPanel(300, [{ text: '\uD83D\uDDA5\uFE0F  ', size: 16 }, { text: 'System A \u00B7 Collision', size: 16, bold: true, semibold: true, color: C.blueVal }], 'A', C.blueVal);
metricPanel(786, [{ text: '\uD83D\uDDC4\uFE0F  ', size: 16 }, { text: 'System B \u00B7 Glass Damage', size: 16, bold: true, semibold: true, color: C.greenVal }], 'B', C.greenVal);

// ---- At a Glance panel ----
rect(1272, 112, 624, 300, 10, C.panelBg, C.panelBorder, 12);
tb(1292, 130, 580, 26, 30, [{ text: 'At a Glance', size: 18, bold: true, semibold: true, color: C.textMain }]);
tb(1292, 158, 580, 18, 30, [{ text: 'System A vs System B', size: 12, color: C.textMuted }]);
const glanceRows = [
  ['Total Requests', 'A leads by 303', C.blueVal],
  ['Success Rate', 'A leads by 1.4 pp', C.blueVal],
  ['Avg Response Time', 'A is faster by 15 days', C.greenVal],
  ['Error Rate', 'A is better by 1.52 pp', C.blueVal],
];
let gy = 198;
glanceRows.forEach(([lab, val, col], i) => {
  tb(1292, gy + 8, 280, 20, 30, [{ text: lab, size: 13, color: C.textMuted }]);
  tb(1476, gy + 8, 400, 20, 100, [{ text: val, size: 13, bold: true, color: col }], { align: 'right' });
  if (i < glanceRows.length - 1) rect(1292, gy + 46, 584, 1, 15, C.divider, null, 0);
  gy += 50;
});

// ---- bottom trend charts ----
const charts = [
  ['Total Requests Over Time', 'CI Requests A', 'CI Requests B'],
  ['Success Rate Over Time (%)', 'CI Success A', 'CI Success B'],
  ['Avg Response Time Over Time (days)', 'CI Response A', 'CI Response B'],
  ['Error Rate Over Time (%)', 'CI Error A', 'CI Error B'],
];
const chartX = [24, 496, 968, 1440];
charts.forEach(([title, aProp, bProp], i) => {
  const x = chartX[i];
  rect(x, 436, 456, 600, 10, C.panelBg, C.panelBorder, 12);
  tb(x + 20, 452, 416, 22, 30, [{ text: title, size: 14, bold: true, semibold: true, color: C.textMain }]);
  tb(x + 20, 480, 416, 18, 30, [
    { text: '\u25CF ', size: 11, color: C.blue }, { text: 'System A   ', size: 11, color: C.textMuted },
    { text: '\u25CF ', size: 11, color: C.green }, { text: 'System B', size: 11, color: C.textMuted },
  ]);
  lchart(x + 12, 506, 432, 514, 100, aProp, bProp);
});

// =================== write files ===================
if (fs.existsSync(PAGE_DIR)) fs.rmSync(PAGE_DIR, { recursive: true, force: true });
VISUALS.forEach((v) => writeJson(path.join(VIS_DIR, v.name, 'visual.json'), v));

writeJson(path.join(PAGE_DIR, 'page.json'), {
  $schema: PAGE_SCHEMA,
  name: PAGE_ID,
  displayName: 'Claim Insights',
  displayOption: 'FitToPage',
  height: 1080,
  width: 1920,
  objects: {
    background: [{ properties: { color: { solid: { color: lit(`'${C.pageBg}'`) } }, transparency: lit('0D') } }],
    outspace: [{ properties: { color: { solid: { color: lit(`'${C.pageBg}'`) } }, transparency: lit('0D') } }],
  },
});

// register the page (append to pageOrder, keep existing landing/active)
const pagesJsonPath = path.join(PAGES, 'pages.json');
const pagesJson = JSON.parse(fs.readFileSync(pagesJsonPath, 'utf8'));
if (!pagesJson.pageOrder.includes(PAGE_ID)) pagesJson.pageOrder.push(PAGE_ID);
writeJson(pagesJsonPath, pagesJson);

console.log(`Wrote ${VISUALS.length} visuals to ${PAGE_ID}; pageOrder = [${pagesJson.pageOrder.join(', ')}]`);
