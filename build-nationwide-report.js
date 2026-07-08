// PBIR generator for "Nationwide Auto Claims" (Nationwide.pbip).
// Model: autoclaims_sm (live, DirectLake). Design identity: "Boardroom Cool"
// (Corporate Cool remixed with editorial discipline) + "Status-accent restraint".
// 2 pages: Executive Summary (Variant B KPI-Strip) + Operational Monitor (Variant A 4-Up).
// Run from C:\code\report_test:  node build-nationwide-report.js
const fs = require('fs');
const path = require('path');
const crypto = require('crypto');

const ROOT = path.join(__dirname, 'Nationwide.Report');
const DEF = path.join(ROOT, 'definition');
const PAGES = path.join(DEF, 'pages');
const RR = path.join(ROOT, 'StaticResources', 'RegisteredResources');

const VC_SCHEMA = 'https://developer.microsoft.com/json-schemas/fabric/item/report/definition/visualContainer/2.9.0/schema.json';
const PAGE_SCHEMA = 'https://developer.microsoft.com/json-schemas/fabric/item/report/definition/page/2.1.0/schema.json';

const hex = (n) => crypto.randomBytes(n).toString('hex');
const writeJson = (p, o) => { fs.mkdirSync(path.dirname(p), { recursive: true }); fs.writeFileSync(p, JSON.stringify(o, null, 2)); };

// ---- Licensing-Performance corporate palette (blue title bars + categorical mix) ----
const C = {
  titleBar: '#2E5C9E', titleText: '#FFFFFF', underline: '#2E5C9E',
  blue: '#2E5C9E', green: '#3C6E47', red: '#C0392B', purple: '#7E2C91',
  lavender: '#8FA0D6', lightBlue: '#C3D2EE', slate: '#64748B', amber: '#B45309',
  fg: '#1A2C4E', label: '#5B6675', subtitle: '#6B7280', body: '#475569',
  pageBg: '#FFFFFF', cardBg: '#FFFFFF', cardBorder: '#D7DCE5',
  headerBg: '#FFFFFF', headerText: '#1A2C4E', headerSub: '#6B7280',
  footerBg: '#EEF2F8',
  // legacy aliases (remapped) so existing call sites stay valid
  navy: '#1A2C4E', steel: '#2E5C9E', teal: '#0D7E8C',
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
const FN = { Sum: 0, Avg: 1, Count: 2, Max: 4 };
const aggField = (table, prop, fnName) => ({
  field: { Aggregation: { Expression: { Column: { Expression: { SourceRef: { Entity: table } }, Property: prop } }, Function: FN[fnName] } },
  queryRef: `${fnName}(${table}.${prop})`, nativeQueryRef: `${fnName} of ${prop}`,
});

// Solid blue title bar with white text (Licensing-Performance signature). Subtitles are
// suppressed for the clean bar look; 2nd arg may be a string (ignored) or { align }.
const titleVco = (text, opts = {}) => ({
  title: [{ properties: {
    show: lit('true'), text: lit(`'${text}'`), fontSize: lit('12D'), bold: lit('true'),
    fontColor: { solid: { color: lit(`'${C.titleText}'`) } },
    background: { solid: { color: lit(`'${C.titleBar}'`) } },
    alignment: lit(`'${(opts && opts.align) || 'center'}'`),
    heading: lit("'Heading3'"),
  } }],
  subTitle: [{ properties: { show: lit('false') } }],
});

// ---- visual builders ----
// KPI card: blue title bar (metric name) + centered dark value, internal label/accent off.
function card(x, y, w, h, z, projField, labelText, accent, valueColor) {
  return {
    $schema: VC_SCHEMA, name: hex(10),
    position: { x, y, z, height: h, width: w, tabOrder: z },
    visual: {
      visualType: 'cardVisual',
      query: { queryState: { Data: { projections: [projField] } } },
      objects: {
        outline: [{ properties: { show: lit('false') }, selector: { id: 'default' } }],
        label: [{ properties: { show: lit('false') }, selector: { id: 'default' } }],
        value: [{ properties: { horizontalAlignment: lit("'center'") }, selector: { id: 'default' } }],
      },
      visualContainerObjects: titleVco(labelText, { align: 'center' }),
    },
  };
}

function bar(x, y, w, h, z, catField, yProjections, opts = {}) {
  const type = opts.type || 'barChart';
  const objects = {};
  if (opts.dataLabels) objects.labels = [{ properties: { show: lit('true') } }];
  objects.legend = [{ properties: { show: lit('false') } }];
  if (opts.color) objects.dataPoint = [{ properties: { defaultColor: { solid: { color: lit(`'${opts.color}'`) } } } }];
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

function azureMap(x, y, w, h, z, locField, sizeField, opts = {}) {
  const objects = {};
  if (opts.color) objects.bubbleLayer = [{ properties: { fillColor: { solid: { color: lit(`'${opts.color}'`) } } } }];
  return {
    $schema: VC_SCHEMA, name: hex(10),
    position: { x, y, z, height: h, width: w, tabOrder: z },
    visual: {
      visualType: 'azureMap',
      query: { queryState: { Category: { projections: [locField] }, Size: { projections: [sizeField] } } },
      objects,
      visualContainerObjects: opts.title ? titleVco(opts.title, opts.subtitle) : undefined,
    },
  };
}

function table(x, y, w, h, z, projections, title, subtitle) {
  return {
    $schema: VC_SCHEMA, name: hex(10),
    position: { x, y, z, height: h, width: w, tabOrder: z },
    visual: {
      visualType: 'tableEx',
      query: { queryState: { Values: { projections } } },
      objects: { general: [{ properties: { autoSizeColumnWidth: lit('true') } }] },
      visualContainerObjects: title ? titleVco(title, subtitle) : undefined,
    },
  };
}

function slicer(x, y, w, h, z, colField, header, mode) {
  return {
    $schema: VC_SCHEMA, name: hex(10),
    position: { x, y, z, height: h, width: w, tabOrder: z },
    visual: {
      visualType: 'slicer',
      query: { queryState: { Values: { projections: [colField] } } },
      objects: {
        data: [{ properties: { mode: lit(`'${mode || 'Dropdown'}'`) } }],
        header: [{ properties: { show: lit('false') } }],
      },
      visualContainerObjects: {
        ...titleVco(header, { align: 'left' }),
        padding: [{ properties: { top: lit('8D'), bottom: lit('8D'), left: lit('8D'), right: lit('8D') } }],
      },
    },
  };
}

function banner(x, y, w, h, z, paragraphs, opts = {}) {
  const paras = paragraphs.map((runs) => ({
    textRuns: runs.map((r) => ({
      value: r.text,
      textStyle: {
        fontSize: `${r.size}px`, fontWeight: r.bold ? 'bold' : 'normal', color: r.color || C.fg,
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
        padding: [{ properties: { top: lit(`${opts.padTop ?? 18}D`), bottom: lit(`${opts.padBottom ?? 14}D`), left: lit('40D'), right: lit('40D') } }],
      },
    },
  };
}

function writePage(pageName, displayName, visuals) {
  const dir = path.join(PAGES, pageName);
  writeJson(path.join(dir, 'page.json'), {
    $schema: PAGE_SCHEMA, name: pageName, displayName,
    displayOption: 'FitToPage', height: 1080, width: 1920,
  });
  visuals.forEach((v) => writeJson(path.join(dir, 'visuals', v.name, 'visual.json'), v));
  return pageName;
}

// =================== MODEL CONSTANTS (autoclaims_sm) ===================
const FACT = 'claims_fact';
const MEAS = 'Claims Measures';
const m = (name) => measureField(MEAS, name);
const M = {
  total: 'Total Claim Amount', count: 'Claim Count', avg: 'Average Claim Amount',
  openRate: 'Open Claim Rate', openCnt: 'Open Claim Count', closedCnt: 'Closed Claim Count',
  avgOpen: 'Average Open Claim Amount', coverage: 'Coverage Limit',
};

// =================== PAGE 1 — Claims Performance at a Glance (Executive, Variant B) ===================
function page1() {
  const v = [];
  v.push(banner(0, 0, 1920, 96, 50, [
    [{ text: 'Claims Performance at a Glance', size: 26, bold: true, semibold: true, color: C.headerText }],
    [{ text: 'Provided by Nationwide Auto Claims Operational Reporting', size: 12, italic: true, color: C.headerSub }],
  ], { bg: C.headerBg, padTop: 16, padBottom: 12 }));
  v.push(banner(1080, 18, 808, 64, 55, [
    [{ text: 'Report Refreshed Date : 6/10/2026 8:59:05 AM', size: 11, color: C.headerSub }],
    [{ text: 'Data Processed Date : 6/9/2026', size: 11, color: C.headerSub }],
  ], { bg: C.headerBg, align: 'right', padTop: 12, padBottom: 6 }));
  v.push(banner(0, 96, 1920, 4, 60, [[{ text: ' ', size: 1, color: C.underline }]], { bg: C.underline, padTop: 0, padBottom: 0 }));

  // two clean executive dropdowns (top-right band) — low-cardinality, no date-range tax
  v.push(slicer(1320, 18, 280, 80, 200, columnField('policy_dim', 'Policy_Type'), 'Policy Type', 'Dropdown'));
  v.push(slicer(1608, 18, 280, 80, 201, columnField('claimtype_dim', 'Claim_Type_Name'), 'Claim Type', 'Dropdown'));

  // KPI strip — 5 cards full width (sparklines OFF in Variant B); accent = measure_match color
  const cards = [
    [m(M.total), 'Total Claim Spend', C.navy, C.navy],
    [m(M.count), 'Claim Count', C.steel, C.navy],
    [m(M.openRate), 'Open Claim Rate', C.amber, C.amber],
    [m(M.avg), 'Average Claim Severity', C.teal, C.navy],
    [m(M.coverage), 'Total Coverage Limit', C.slate, C.navy],
  ];
  const cw = 352, gap = 24; let cx = 32;
  cards.forEach((c, i) => { v.push(card(cx, 128, cw, 150, 1000 + i, c[0], c[1], c[2], c[3])); cx += cw + gap; });

  // analysis row 1: spend trend (left) + cost-by-type ranking (right)
  const half = 916;
  v.push(line(32, 304, half, 336, 1100, columnField(FACT, 'Claim_Date'), [m(M.total)],
    { color: C.blue, legend: false, title: 'Claim Spend Over Time',
      subtitle: 'Total claim dollars trended across the reporting period' }));
  v.push(bar(972, 304, half, 336, 1110, columnField('claimtype_dim', 'Claim_Type_Name'), [m(M.total)],
    { sort: 'Descending', dataLabels: true, color: C.green, title: 'Claim Spend by Claim Type',
      subtitle: 'Which claim types concentrate the most spend' }));

  // analysis row 2: geographic concentration (left) + severity by vehicle type (right)
  v.push(azureMap(32, 664, half, 336, 1120, columnField('customer_dim', 'State'), m(M.total),
    { color: C.blue, title: 'Claim Spend by State',
      subtitle: 'Where claims concentrate geographically' }));
  v.push(bar(972, 664, half, 336, 1130, columnField('vehicle_dim', 'Vehicle_Type'), [m(M.avg)],
    { sort: 'Descending', dataLabels: true, color: C.purple, title: 'Average Severity by Vehicle Type',
      subtitle: 'Which vehicle types carry the highest claim severity' }));

  v.push(banner(0, 1000, 1920, 80, 60, [
    [{ text: 'About this page: ', size: 13, bold: true, color: C.fg },
     { text: 'An executive view of overall claims performance — total claim spend, claim volume, average severity, the share of claims still open (exposure) and total coverage backing the book. The trend tracks spend over time; the ranked bar shows cost concentration by claim type; the map shows geographic concentration; the bar shows severity by vehicle type. Filter by Policy Type or Claim Type to focus.', size: 13, color: C.body }],
  ], { bg: C.footerBg, padTop: 14, padBottom: 12 }));
  return writePage('claims_exec_p1', 'Performance at a Glance', v);
}

// =================== PAGE 2 — Open Claims Backlog & Adjuster Workload (Operational, Variant A) ===================
function page2() {
  const v = [];
  v.push(banner(0, 0, 1920, 96, 50, [
    [{ text: 'Open Claims Backlog & Adjuster Workload', size: 26, bold: true, semibold: true, color: C.headerText }],
    [{ text: 'Provided by Nationwide Auto Claims Operational Reporting', size: 12, italic: true, color: C.headerSub }],
  ], { bg: C.headerBg, padTop: 16, padBottom: 12 }));
  v.push(banner(1080, 18, 808, 64, 55, [
    [{ text: 'Report Refreshed Date : 6/10/2026 8:59:05 AM', size: 11, color: C.headerSub }],
    [{ text: 'Data Processed Date : 6/9/2026', size: 11, color: C.headerSub }],
  ], { bg: C.headerBg, align: 'right', padTop: 12, padBottom: 6 }));
  v.push(banner(0, 96, 1920, 4, 60, [[{ text: ' ', size: 1, color: C.underline }]], { bg: C.underline, padTop: 0, padBottom: 0 }));

  // filter rail (left) — 5 slicers, uniform rhythm
  const rail = [
    [columnField(FACT, 'Claim_Status'), 'Claim Status', 'VerticalList'],
    [columnField('claimtype_dim', 'Claim_Type_Name'), 'Claim Type', 'Dropdown'],
    [columnField('adjuster_dim', 'Region'), 'Adjuster Region', 'Dropdown'],
    [columnField('repair_shop_dim', 'Network_Type'), 'Repair Network', 'VerticalList'],
    [columnField('customer_dim', 'State'), 'Customer State', 'Dropdown'],
  ];
  let sy = 128; const sh = 152, sgap = 16;
  rail.forEach((s, i) => { v.push(slicer(32, sy, 250, sh, 200 + i, s[0], s[1], s[2])); sy += sh + sgap; });

  const bx = 306, bw = 1582;
  // status tiles — 4 cards; amber = open/at-risk focus, slate = cycle time
  const tiles = [
    [m(M.openCnt), 'Open Claim Backlog', C.amber, C.amber],
    [m(M.openRate), 'Open Claim Rate', C.amber, C.amber],
    [m(M.avgOpen), 'Avg Open Exposure', C.amber, C.amber],
    [aggField('repair_shop_dim', 'Avg_Repair_Days', 'Avg'), 'Avg Repair Days', C.slate, C.navy],
  ];
  const tw = 383, tgap = 16; let tx = bx;
  tiles.forEach((t, i) => { v.push(card(tx, 128, tw, 130, 1200 + i, t[0], t[1], t[2], t[3])); tx += tw + tgap; });

  // surveillance row: open-vs-closed clearing trend (left) + workload by region (right)
  v.push(line(bx, 274, 946, 340, 1300, columnField(FACT, 'Claim_Date'), [m(M.openCnt), m(M.closedCnt)],
    { seriesColors: [
        { queryRef: `${MEAS}.${M.openCnt}`, color: C.red },
        { queryRef: `${MEAS}.${M.closedCnt}`, color: C.green },
      ], title: 'Open vs. Closed Claims Over Time',
      subtitle: 'Backlog signal — is the open book clearing or building' }));
  v.push(bar(bx + 970, 274, 612, 340, 1310, columnField('adjuster_dim', 'Region'), [m(M.openCnt)],
    { sort: 'Descending', dataLabels: true, color: C.lavender, title: 'Open Workload by Adjuster Region',
      subtitle: 'Where open claims are concentrated' }));

  // triage row: claim detail queue (left) + slowest repair shops (right)
  v.push(table(bx, 638, 946, 338, 1320, [
    columnField(FACT, 'Claim_ID'),
    columnField(FACT, 'Claim_Date'),
    columnField('customer_dim', 'Customer_Name'),
    columnField('claimtype_dim', 'Claim_Type_Name'),
    columnField('adjuster_dim', 'Adjuster_Name'),
    columnField('repair_shop_dim', 'Shop_Name'),
    columnField(FACT, 'Claim_Amount'),
    columnField(FACT, 'Claim_Status'),
  ], 'Claim Detail Queue', 'Individual claims across the current filter selection — sort by amount to triage'));
  v.push(bar(bx + 970, 638, 612, 338, 1330, columnField('repair_shop_dim', 'Shop_Name'), [aggField('repair_shop_dim', 'Avg_Repair_Days', 'Avg')],
    { sort: 'Descending', dataLabels: true, color: C.purple, title: 'Slowest Repair Shops',
      subtitle: 'Average repair days by shop — cycle-time bottlenecks first' }));

  v.push(banner(0, 1000, 1920, 80, 60, [
    [{ text: 'About this page: ', size: 13, bold: true, color: C.fg },
     { text: 'An operational workbench for claims supervisors and adjusters. The status tiles size the open backlog, open rate, average open exposure and repair cycle time. The hero trend compares open versus closed claim volume to show whether the backlog is clearing or building; the region bar shows where open work concentrates; the queue lists individual claims to triage; and the repair-shop bar surfaces cycle-time bottlenecks. Use the left filter rail to slice by status, type, region, network and state.', size: 13, color: C.body }],
  ], { bg: C.footerBg, padTop: 14, padBottom: 12 }));
  return writePage('claims_ops_p2', 'Backlog & Workload', v);
}

// =================== THEME (Boardroom Cool) ===================
function writeTheme() {
  const guid = hex(4);
  const fname = `LicensingPerf-${guid}.json`;
  if (fs.existsSync(RR)) {
    fs.readdirSync(RR).filter((f) => /^(BoardroomCool|LicensingPerf)-.*\.json$/.test(f)).forEach((f) => fs.rmSync(path.join(RR, f), { force: true }));
  }
  const theme = {
    name: fname,
    dataColors: [C.green, C.blue, C.purple, C.lavender, C.red, C.amber, C.teal, C.slate],
    good: C.green, neutral: C.amber, bad: C.red,
    background: '#FFFFFF', foreground: C.fg, tableAccent: C.blue,
    textClasses: {
      title: { fontFace: 'Segoe UI Semibold', fontSize: 13, color: '#FFFFFF' },
      header: { fontFace: 'Segoe UI Semibold', fontSize: 12, color: '#334155' },
      label: { fontFace: 'Segoe UI', fontSize: 10, color: C.label },
      callout: { fontFace: 'Segoe UI Semibold', fontSize: 30, color: C.fg },
    },
    visualStyles: {
      '*': {
        '*': {
          background: [{ show: true, color: { solid: { color: '#FFFFFF' } }, transparency: 0 }],
          border: [{ show: true, color: { solid: { color: C.cardBorder } }, radius: 6 }],
          dropShadow: [{ show: true, color: { solid: { color: C.fg } }, position: 'Outer', preset: 'Custom', shadowSpread: 1, shadowBlur: 6, transparency: 90, angle: 90, shadowDistance: 1 }],
          '*': [{ fontFamily: "'Segoe UI', wf_segoe-ui_normal, helvetica, arial, sans-serif" }],
          title: [{ show: false }],
        },
      },
      cardVisual: {
        '*': {
          value: [{ fontSize: 30, fontFamily: 'Segoe UI Semibold', fontColor: { solid: { color: C.fg } }, horizontalAlignment: 'center' }],
          label: [{ show: false }],
          accentBar: [{ show: false }],
        },
      },
      textbox: {
        '*': {
          background: [{ show: true, color: { solid: { color: '#FFFFFF' } }, transparency: 0 }],
          border: [{ show: false }],
          padding: [{ top: 8, bottom: 8, left: 12, right: 12 }],
        },
      },
      page: { '*': {
        background: [{ color: { solid: { color: C.pageBg } }, transparency: 0 }],
        outspace: [{ color: { solid: { color: '#EAEEF3' } }, transparency: 0 }],
      } },
    },
  };
  writeJson(path.join(RR, fname), theme);
  return fname;
}

function registerTheme(fname) {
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
}

// =================== RUN ===================
if (fs.existsSync(PAGES)) {
  fs.readdirSync(PAGES).forEach((f) => {
    const fp = path.join(PAGES, f);
    if (fs.statSync(fp).isDirectory()) fs.rmSync(fp, { recursive: true, force: true });
  });
}
const p1 = page1();
const p2 = page2();
writeJson(path.join(PAGES, 'pages.json'), {
  $schema: 'https://developer.microsoft.com/json-schemas/fabric/item/report/definition/pagesMetadata/1.1.0/schema.json',
  pageOrder: [p1, p2],
  activePageName: p1,
});
const themeFile = writeTheme();
registerTheme(themeFile);
console.log('Built Nationwide report:', p1, p2, '| theme', themeFile);
