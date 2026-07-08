// PBIR generator for "Executive Insights" — a single highly-structured 4-zone
// executive dashboard page added to exec_insights2.pbip.
// Model: autoclaims_sm (live, Direct Lake). Design: modern executive, minimal color
// (color only carries meaning: amber=risk/backlog/aging, green=good/closed, steel=neutral data).
// Keeps the existing "Claims Key Influencers" page intact.
// Run from C:\code\report_test:  node build-exec-insights2.js
const fs = require('fs');
const path = require('path');
const crypto = require('crypto');

const ROOT = path.join(__dirname, 'exec_insights2.Report');
const DEF = path.join(ROOT, 'definition');
const PAGES = path.join(DEF, 'pages');
const RR = path.join(ROOT, 'StaticResources', 'RegisteredResources');

const VC_SCHEMA = 'https://developer.microsoft.com/json-schemas/fabric/item/report/definition/visualContainer/2.10.0/schema.json';
const PAGE_SCHEMA = 'https://developer.microsoft.com/json-schemas/fabric/item/report/definition/page/2.1.0/schema.json';

const KI_PAGE = 'db6d4e94139200b903ac'; // existing Key Influencers page (preserve)
const NEW_PAGE = 'executive_insights';      // Page 1 — financial overview
const PAGE2 = 'operations_efficiency';      // Page 2 — operations & efficiency

const hex = (n) => crypto.randomBytes(n).toString('hex');
const writeJson = (p, o) => { fs.mkdirSync(path.dirname(p), { recursive: true }); fs.writeFileSync(p, JSON.stringify(o, null, 2)); };

// ---- minimal executive palette ----
const C = {
  ink: '#1F2A37', label: '#6B7785', subtitle: '#8A94A2', body: '#4B5563',
  pageBg: '#F2F4F7', cardBg: '#FFFFFF', cardBorder: '#E4E8EE',
  primary: '#4C6B8A',        // neutral steel — default data color
  primaryLight: '#9DB0C4',
  amber: '#C07A2B',          // RISK / backlog / aging only
  green: '#3E8E6B',          // GOOD / closed only
  red: '#B4493F',            // bad / variance
  headerBg: '#FFFFFF', divider: '#D8DEE6', tick: '#4C6B8A',
};

// ---- expression helpers ----
const lit = (v) => ({ expr: { Literal: { Value: v } } });
const measureField = (table, prop) => ({
  field: { Measure: { Expression: { SourceRef: { Entity: table } }, Property: prop } },
  queryRef: `${table}.${prop}`, nativeQueryRef: prop,
});
const columnField = (table, prop) => ({
  field: { Column: { Expression: { SourceRef: { Entity: table } }, Property: prop } },
  queryRef: `${table}.${prop}`, nativeQueryRef: prop,
});

// Clean minimal header: dark title text on the card (no colored bar) + gray subtitle.
const titleVco = (text, subtitle) => {
  const o = {
    title: [{ properties: {
      show: lit('true'), text: lit(`'${text}'`), fontSize: lit('11D'), bold: lit('true'),
      fontColor: { solid: { color: lit(`'${C.ink}'`) } },
      background: { solid: { color: lit(`'${C.cardBg}'`) } },
      alignment: lit("'left'"), heading: lit("'Heading3'"),
    } }],
  };
  if (subtitle) {
    o.subTitle = [{ properties: {
      show: lit('true'), text: lit(`'${subtitle}'`), fontSize: lit('9D'),
      fontColor: { solid: { color: lit(`'${C.subtitle}'`) } }, alignment: lit("'left'"),
    } }];
  } else {
    o.subTitle = [{ properties: { show: lit('false') } }];
  }
  return o;
};

// ---- visual builders ----
// KPI card: metric name in the header, big centered value. valueColor for risk emphasis.
function card(x, y, w, h, z, projField, labelText, valueColor) {
  return {
    $schema: VC_SCHEMA, name: hex(10),
    position: { x, y, z, height: h, width: w, tabOrder: z },
    visual: {
      visualType: 'cardVisual',
      query: { queryState: { Data: { projections: [projField] } } },
      objects: {
        outline: [{ properties: { show: lit('false') }, selector: { id: 'default' } }],
        label: [{ properties: { show: lit('false') }, selector: { id: 'default' } }],
        value: [{ properties: {
          horizontalAlignment: lit("'center'"), fontSize: lit('30D'),
          fontColor: { solid: { color: lit(`'${valueColor || C.ink}'`) } },
        }, selector: { id: 'default' } }],
      },
      visualContainerObjects: titleVco(labelText),
    },
  };
}

function bar(x, y, w, h, z, catField, yProjections, opts = {}) {
  const type = opts.type || 'barChart';
  const objects = {};
  objects.labels = [{ properties: { show: lit(opts.dataLabels === false ? 'false' : 'true'), fontSize: lit('9D') } }];
  objects.legend = [{ properties: { show: opts.legend ? lit('true') : lit('false'), position: lit("'Top'") } }];
  if (opts.seriesColors) {
    objects.dataPoint = opts.seriesColors.map((s) => ({ properties: { fill: { solid: { color: lit(`'${s.color}'`) } } }, selector: { metadata: s.queryRef } }));
  } else if (opts.color) {
    objects.dataPoint = [{ properties: { defaultColor: { solid: { color: lit(`'${opts.color}'`) } } } }];
  }
  if (opts.continuous) objects.categoryAxis = [{ properties: { axisType: lit("'Scalar'") } }];
  return {
    $schema: VC_SCHEMA, name: hex(10),
    position: { x, y, z, height: h, width: w, tabOrder: z },
    visual: {
      visualType: type,
      query: {
        queryState: { Category: { projections: [catField] }, Y: { projections: yProjections } },
        sortDefinition: opts.sort ? { sort: [{ field: yProjections[0].field, direction: opts.sort }], isDefaultSort: true } : undefined,
      },
      objects,
      visualContainerObjects: opts.title ? titleVco(opts.title, opts.subtitle) : undefined,
    },
  };
}

function line(x, y, w, h, z, catField, yProjections, opts = {}) {
  const objects = {
    legend: [{ properties: { show: opts.legend === false ? lit('false') : lit('true'), position: lit("'Top'") } }],
    labels: [{ properties: { show: lit('false') } }],
    lineStyles: [{ properties: { strokeWidth: lit('3D'), showMarker: lit('false') } }],
  };
  if (opts.seriesColors) {
    objects.dataPoint = opts.seriesColors.map((s) => ({ properties: { fill: { solid: { color: lit(`'${s.color}'`) } } }, selector: { metadata: s.queryRef } }));
  } else if (opts.color) {
    objects.dataPoint = [{ properties: { defaultColor: { solid: { color: lit(`'${opts.color}'`) } } } }];
  }
  if (opts.continuous) objects.categoryAxis = [{ properties: { axisType: lit("'Scalar'") } }];
  return {
    $schema: VC_SCHEMA, name: hex(10),
    position: { x, y, z, height: h, width: w, tabOrder: z },
    visual: {
      visualType: 'lineChart',
      query: {
        queryState: { Category: { projections: [catField] }, Y: { projections: yProjections } },
        sortDefinition: { sort: [{ field: catField.field, direction: 'Ascending' }], isDefaultSort: true },
      },
      objects,
      visualContainerObjects: opts.title ? titleVco(opts.title, opts.subtitle) : undefined,
    },
  };
}

function decompTree(x, y, w, h, z, analyzeField, explainByFields, opts = {}) {
  return {
    $schema: VC_SCHEMA, name: hex(10),
    position: { x, y, z, height: h, width: w, tabOrder: z },
    visual: {
      visualType: 'decompositionTreeVisual',
      query: { queryState: {
        Analyze: { projections: [analyzeField] },
        ExplainBy: { projections: explainByFields },
      } },
      objects: {},
      visualContainerObjects: opts.title ? titleVco(opts.title, opts.subtitle) : undefined,
    },
  };
}

function scatter(x, y, w, h, z, categoryField, xField, yField, sizeField, opts = {}) {
  const objects = {
    legend: [{ properties: { show: lit('false') } }],
    categoryLabels: [{ properties: { show: lit('false') } }],
  };
  if (opts.color) objects.dataPoint = [{ properties: { defaultColor: { solid: { color: lit(`'${opts.color}'`) } } } }];
  return {
    $schema: VC_SCHEMA, name: hex(10),
    position: { x, y, z, height: h, width: w, tabOrder: z },
    visual: {
      visualType: 'scatterChart',
      query: { queryState: {
        Category: { projections: [categoryField] },
        X: { projections: [xField] },
        Y: { projections: [yField] },
        Size: { projections: [sizeField] },
      } },
      objects,
      visualContainerObjects: opts.title ? titleVco(opts.title, opts.subtitle) : undefined,
    },
  };
}

function table(x, y, w, h, z, projections, opts = {}) {
  return {
    $schema: VC_SCHEMA, name: hex(10),
    position: { x, y, z, height: h, width: w, tabOrder: z },
    visual: {
      visualType: 'tableEx',
      query: {
        queryState: { Values: { projections } },
        sortDefinition: opts.sortField ? { sort: [{ field: opts.sortField.field, direction: opts.sort || 'Descending' }], isDefaultSort: true } : undefined,
      },
      objects: { general: [{ properties: { autoSizeColumnWidth: lit('true') } }] },
      visualContainerObjects: opts.title ? titleVco(opts.title, opts.subtitle) : undefined,
    },
  };
}

function banner(x, y, w, h, z, paragraphs, opts = {}) {
  const paras = paragraphs.map((runs) => ({
    textRuns: runs.map((r) => ({
      value: r.text,
      textStyle: {
        fontSize: `${r.size}px`, fontWeight: r.bold ? 'bold' : 'normal', color: r.color || C.ink,
        fontStyle: r.italic ? 'italic' : 'normal',
        fontFamily: r.semibold ? "'Segoe UI Semibold', wf_segoe-ui_semibold, helvetica, arial, sans-serif" : "'Segoe UI', wf_segoe-ui_normal, helvetica, arial, sans-serif",
      },
    })),
    horizontalTextAlignment: opts.align || 'left',
  }));
  return {
    $schema: VC_SCHEMA, name: hex(10),
    position: { x, y, z, height: h, width: w, tabOrder: z },
    visual: {
      visualType: 'textbox',
      objects: { general: [{ properties: { paragraphs: paras } }] },
      visualContainerObjects: {
        background: [{ properties: { show: lit('true'), color: { solid: { color: lit(`'${opts.bg || C.headerBg}'`) } }, transparency: lit('0D') } }],
        border: [{ properties: { show: lit('false') } }],
        dropShadow: [{ properties: { show: lit('false') } }],
        padding: [{ properties: { top: lit(`${opts.padTop ?? 14}D`), bottom: lit(`${opts.padBottom ?? 10}D`), left: lit(`${opts.padLeft ?? 32}D`), right: lit('24D') } }],
      },
    },
  };
}

// Slim accent tick + zone label (structure without clutter).
function zoneLabel(x, y, w, text) {
  const tick = {
    $schema: VC_SCHEMA, name: hex(10),
    position: { x, y: y + 2, z: 40, height: 18, width: 4, tabOrder: 40 },
    visual: { visualType: 'textbox',
      objects: { general: [{ properties: { paragraphs: [{ textRuns: [{ value: ' ', textStyle: { fontSize: '1px' } }] }] } }] },
      visualContainerObjects: {
        background: [{ properties: { show: lit('true'), color: { solid: { color: lit(`'${C.tick}'`) } }, transparency: lit('0D') } }],
        border: [{ properties: { show: lit('false') } }], dropShadow: [{ properties: { show: lit('false') } }],
        padding: [{ properties: { top: lit('0D'), bottom: lit('0D'), left: lit('0D'), right: lit('0D') } }],
      } },
  };
  const lbl = banner(x + 14, y, w, 24, 41, [[{ text: text, size: 12, bold: true, semibold: true, color: C.label }]],
    { bg: C.pageBg, padTop: 2, padBottom: 2, padLeft: 0 });
  return [tick, lbl];
}

// =================== MODEL CONSTANTS (autoclaims_sm, friendly names) ===================
const MEAS = 'Claims Measures';
const m = (name) => measureField(MEAS, name);
const M = {
  spend: 'Total Claim Amount', count: 'Claim Count', open: 'Open Claim Count',
  closed: 'Closed Claim Count', avgSev: 'Average Claim Amount', closedRate: 'Closed Claim Rate',
  backlog: 'Backlog Count', avgDays: 'Avg Days Open',
};
const cClaims = (c) => columnField('Claims', c);
const cType = (c) => columnField('Claim Type', c);
const cVeh = (c) => columnField('Vehicle', c);
const cAdj = (c) => columnField('Adjuster', c);
const cShop = (c) => columnField('Repair Shop', c);
const cCust = (c) => columnField('Customer', c);
const cPol = (c) => columnField('Policy', c);

// Common header band for a page (title + as-of stamp + divider).
function header(title, subtitle, v) {
  v.push(banner(0, 0, 1920, 80, 50, [
    [{ text: title, size: 26, bold: true, semibold: true, color: C.ink }],
    [{ text: subtitle, size: 12, italic: true, color: C.subtitle }],
  ], { bg: C.headerBg, padTop: 13, padBottom: 9 }));
  v.push(banner(1380, 16, 508, 56, 55, [
    [{ text: 'As of 6/16/2026', size: 11, color: C.subtitle }],
    [{ text: '2,020 claims · 30 states', size: 11, color: C.subtitle }],
  ], { bg: C.headerBg, align: 'right', padTop: 10, padBottom: 6 }));
  v.push(banner(0, 80, 1920, 2, 45, [[{ text: ' ', size: 1, color: C.divider }]], { bg: C.divider, padTop: 0, padBottom: 0 }));
}

function writePage(name, displayName, v) {
  const dir = path.join(PAGES, name);
  if (fs.existsSync(dir)) fs.rmSync(dir, { recursive: true, force: true });
  writeJson(path.join(dir, 'page.json'), {
    $schema: PAGE_SCHEMA, name, displayName,
    displayOption: 'FitToPage', height: 1080, width: 1920,
  });
  v.forEach((vis) => writeJson(path.join(dir, 'visuals', vis.name, 'visual.json'), vis));
  return v.length;
}

// =================== PAGE 1 — Executive Insights (financial overview) ===================
function buildPage1() {
  const v = [];
  header('Executive Insights',
    'Auto claims portfolio — financial overview: spend level, trend & cost drivers', v);

  // ZONE 1 — KPI SUMMARY (full-width top row)
  zoneLabel(32, 96, 600, 'ZONE 1  ·  KPI SUMMARY').forEach((x) => v.push(x));
  const kpis = [
    [m(M.spend), 'Total Claim Spend', C.ink],
    [m(M.open), 'Open Claims', C.ink],
    [m(M.avgSev), 'Average Claim Severity', C.ink],
    [m(M.backlog), 'Backlog (Unclosed)', C.amber],   // risk emphasis
  ];
  const cw = 440, cgap = 32; let cx = 32;
  kpis.forEach((k, i) => { v.push(card(cx, 124, cw, 146, 1000 + i, k[0], k[1], k[2])); cx += cw + cgap; });

  // ZONE 2 — SPEND & DRIVERS (full-width trend + two-up breakdown)
  zoneLabel(32, 294, 700, 'ZONE 2  ·  SPEND & DRIVERS').forEach((x) => v.push(x));
  v.push(line(32, 324, 1856, 300, 1100, cClaims('Claim Date'), [m(M.spend)],
    { color: C.primary, legend: false, continuous: true,
      title: 'Claim Spend Over Time', subtitle: 'Total claim dollars trended across the reporting period' }));
  v.push(bar(32, 652, 912, 360, 1110, cType('Claim Type Name'), [m(M.spend)],
    { sort: 'Descending', dataLabels: true, color: C.primary,
      title: 'Spend by Claim Type', subtitle: 'Where claim dollars concentrate' }));
  v.push(decompTree(976, 652, 912, 360, 1120, m(M.spend),
    [cAdj('Region'), cType('Claim Type Name'), cShop('Network Type'), cVeh('Vehicle Type')],
    { title: 'Spend Decomposition', subtitle: 'Drill: Region → Type → Network → Vehicle' }));

  v.push(banner(0, 1024, 1920, 28, 60, [
    [{ text: 'Page 1 of 2 · Financial overview. ', size: 10, bold: true, color: C.body },
     { text: 'See “Operations & Efficiency” for backlog, attention areas, severity & throughput. Color denotes meaning — amber = risk · steel = neutral magnitude.', size: 10, color: C.body }],
  ], { bg: C.pageBg, padTop: 5, padBottom: 5 }));

  return writePage(NEW_PAGE, 'Executive Insights', v);
}

// =================== PAGE 2 — Operations & Efficiency ===================
function buildPage2() {
  const v = [];
  header('Operations & Efficiency',
    'Auto claims portfolio — operational backlog, attention areas, severity & throughput', v);

  // ZONE 3 — OPERATIONAL BACKLOG & ATTENTION (top row: status · region · needs-attention)
  zoneLabel(32, 96, 900, 'ZONE 3  ·  OPERATIONAL BACKLOG & ATTENTION').forEach((x) => v.push(x));
  v.push(bar(32, 126, 560, 300, 1200, cClaims('Claim Status'), [m(M.count)],
    { type: 'barChart', sort: 'Descending', dataLabels: true, color: C.primary,
      title: 'Claims by Status', subtitle: 'Closed vs. Open vs. Under Review' }));
  v.push(bar(624, 126, 520, 300, 1210, cAdj('Region'), [m(M.backlog)],
    { sort: 'Descending', dataLabels: true, color: C.amber,
      title: 'Backlog by Region', subtitle: 'Unclosed claims by adjuster region' }));
  v.push(table(1176, 126, 712, 300, 1220, [
    cShop('Shop Name'), m(M.backlog), m(M.avgDays), m(M.avgSev),
  ], { sortField: m(M.backlog), sort: 'Descending',
       title: 'Repair Shops — Needs Attention', subtitle: 'Ranked by backlog · aging · severity' }));

  // ZONE 4 — SEVERITY & EFFICIENCY (2x2 grid)
  zoneLabel(32, 452, 800, 'ZONE 4  ·  SEVERITY & EFFICIENCY').forEach((x) => v.push(x));
  v.push(bar(32, 482, 912, 266, 1300, cVeh('Vehicle Type'), [m(M.avgSev)],
    { sort: 'Descending', dataLabels: true, color: C.primary,
      title: 'Severity by Vehicle Type', subtitle: 'Average claim amount per vehicle type' }));
  v.push(bar(976, 482, 912, 266, 1310, cType('Claim Type Name'), [m(M.avgDays)],
    { sort: 'Descending', dataLabels: true, color: C.amber,
      title: 'Aging by Claim Type', subtitle: 'Average days open for unclosed claims' }));
  v.push(bar(32, 772, 912, 240, 1320, cAdj('Region'), [m(M.backlog), m(M.closed)],
    { type: 'clusteredColumnChart', dataLabels: true, legend: true,
      seriesColors: [
        { queryRef: `${MEAS}.${M.backlog}`, color: C.amber },
        { queryRef: `${MEAS}.${M.closed}`, color: C.green },
      ],
      title: 'Backlog vs. Closed by Region', subtitle: 'Throughput balance — open work vs. cleared' }));
  v.push(scatter(976, 772, 912, 240, 1330, cShop('Shop Name'), m(M.avgDays), m(M.avgSev), m(M.backlog),
    { color: C.primary, title: 'Shop Efficiency vs. Severity',
      subtitle: 'X: avg days open · Y: avg severity · size: backlog' }));

  v.push(banner(0, 1024, 1920, 28, 60, [
    [{ text: 'Page 2 of 2 · Operations. ', size: 10, bold: true, color: C.body },
     { text: 'Color denotes meaning — amber = backlog / aging risk · green = closed (cleared) · steel = neutral magnitude. Backlog = claims not yet closed (Open + Under Review). Click any element to cross-filter.', size: 10, color: C.body }],
  ], { bg: C.pageBg, padTop: 5, padBottom: 5 }));

  return writePage(PAGE2, 'Operations & Efficiency', v);
}

// =================== THEME (minimal executive) ===================
function writeTheme() {
  const fname = `ExecInsightsMinimal-${hex(4)}.json`;
  if (fs.existsSync(RR)) {
    fs.readdirSync(RR).filter((f) => /^ExecInsightsMinimal-.*\.json$/.test(f)).forEach((f) => fs.rmSync(path.join(RR, f), { force: true }));
  }
  const theme = {
    name: fname,
    dataColors: [C.primary, C.primaryLight, C.amber, C.green, C.red, '#5E8A8F', '#7C8AA0', '#B8C2CF'],
    good: C.green, neutral: C.amber, bad: C.red,
    background: '#FFFFFF', foreground: C.ink, tableAccent: C.primary,
    textClasses: {
      title: { fontFace: 'Segoe UI Semibold', fontSize: 11, color: C.ink },
      header: { fontFace: 'Segoe UI Semibold', fontSize: 10, color: C.label },
      label: { fontFace: 'Segoe UI', fontSize: 9, color: C.label },
      callout: { fontFace: 'Segoe UI Semibold', fontSize: 30, color: C.ink },
    },
    visualStyles: {
      '*': { '*': {
        background: [{ show: true, color: { solid: { color: '#FFFFFF' } }, transparency: 0 }],
        border: [{ show: true, color: { solid: { color: C.cardBorder } }, radius: 10 }],
        dropShadow: [{ show: true, color: { solid: { color: C.ink } }, position: 'Outer', preset: 'Custom', shadowSpread: 1, shadowBlur: 7, transparency: 92, angle: 90, shadowDistance: 1 }],
        '*': [{ fontFamily: "'Segoe UI', wf_segoe-ui_normal, helvetica, arial, sans-serif" }],
        title: [{ show: true, fontColor: { solid: { color: C.ink } }, background: { solid: { color: '#FFFFFF' } }, alignment: 'left', bold: true, fontSize: 11 }],
      } },
      cardVisual: { '*': {
        value: [{ fontSize: 30, fontFamily: 'Segoe UI Semibold', fontColor: { solid: { color: C.ink } }, horizontalAlignment: 'center' }],
        label: [{ show: false }],
        accentBar: [{ show: false }],
      } },
      textbox: { '*': {
        background: [{ show: true, color: { solid: { color: '#FFFFFF' } }, transparency: 0 }],
        border: [{ show: false }],
        dropShadow: [{ show: false }],
        padding: [{ top: 6, bottom: 6, left: 12, right: 12 }],
      } },
      page: { '*': {
        background: [{ color: { solid: { color: C.pageBg } }, transparency: 0 }],
        outspace: [{ color: { solid: { color: C.pageBg } }, transparency: 0 }],
      } },
    },
  };
  writeJson(path.join(RR, fname), theme);
  return fname;
}

function registerThemeAndPages(fname, count) {
  // theme
  const reportJsonPath = path.join(DEF, 'report.json');
  const report = JSON.parse(fs.readFileSync(reportJsonPath, 'utf8'));
  report.themeCollection.customTheme = {
    name: fname,
    reportVersionAtImport: { visual: '2.9.0', report: '3.3.0', page: '2.3.1' },
    type: 'RegisteredResources',
  };
  if (!report.resourcePackages) report.resourcePackages = [];
  let rp = report.resourcePackages.find((p) => p.type === 'RegisteredResources');
  if (!rp) { rp = { name: 'RegisteredResources', type: 'RegisteredResources', items: [] }; report.resourcePackages.push(rp); }
  rp.items = [{ name: fname, path: fname, type: 'CustomTheme' }];
  writeJson(reportJsonPath, report);

  // pages.json — Page 1 first & active, then Page 2, keep existing KI page
  writeJson(path.join(PAGES, 'pages.json'), {
    $schema: 'https://developer.microsoft.com/json-schemas/fabric/item/report/definition/pagesMetadata/1.1.0/schema.json',
    pageOrder: [NEW_PAGE, PAGE2, KI_PAGE],
    activePageName: NEW_PAGE,
  });
  console.log(`Wrote 2 pages (${count} visuals total); theme ${fname}; KI page preserved.`);
}

// =================== RUN ===================
const c1 = buildPage1();
const c2 = buildPage2();
const theme = writeTheme();
registerThemeAndPages(theme, c1 + c2);
