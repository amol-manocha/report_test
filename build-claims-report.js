// PBIR generator for "Auto Claims Performance" (claims_report.pbip).
// Model: autoclaims_sm (live). Design: Executive Financial Cool tone,
// 2 pages — Executive KPI-Strip (p1) + Operations Filter-Rail (p2).
// Run from C:\code\report_test:  node build-claims-report.js
const fs = require('fs');
const path = require('path');
const crypto = require('crypto');

const ROOT = path.join(__dirname, 'claims_report.Report');
const DEF = path.join(ROOT, 'definition');
const PAGES = path.join(DEF, 'pages');
const RR = path.join(ROOT, 'StaticResources', 'RegisteredResources');

const VC_SCHEMA = 'https://developer.microsoft.com/json-schemas/fabric/item/report/definition/visualContainer/2.9.0/schema.json';
const PAGE_SCHEMA = 'https://developer.microsoft.com/json-schemas/fabric/item/report/definition/page/2.1.0/schema.json';

const hex = (n) => crypto.randomBytes(n).toString('hex');
const writeJson = (p, o) => { fs.mkdirSync(path.dirname(p), { recursive: true }); fs.writeFileSync(p, JSON.stringify(o, null, 2)); };

// ---- palette (Acterys corporate navy/steel) ----
const C = {
  navy: '#21426B', navySoft: '#3E6193', steel: '#9DB1C7', teal: '#2E7D8A',
  green: '#3F7D5C', amber: '#C08A3E', slate: '#5B6B7E',
  // legacy aliases (kept so existing references resolve)
  blue: '#21426B', indigo: '#3E6193',
  fg: '#1F2A37', label: '#7A8794', subtitle: '#8A94A6', body: '#56636F',
  pageBg: '#F4F6F9', cardBorder: '#E3E7EC',
  headerBg: '#1C3A5E', headerText: '#FFFFFF', headerSub: '#AFC0D4',
  footerBg: '#EEF2F6',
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
// aggregation of a raw column: fn 0=Sum,1=Avg,2=Count,4=Max
const FN = { Sum: 0, Avg: 1, Count: 2, Max: 4 };
const aggField = (table, prop, fnName) => ({
  field: { Aggregation: { Expression: { Column: { Expression: { SourceRef: { Entity: table } }, Property: prop } }, Function: FN[fnName] } },
  queryRef: `${fnName}(${table}.${prop})`, nativeQueryRef: `${fnName} of ${prop}`,
});

// title visualContainerObject — bold heading + italic gray descriptor (Acterys style)
const titleVco = (text, subtitle) => ({
  title: [{ properties: {
    show: lit('true'),
    text: lit(`'${text}'`),
    fontSize: lit('13D'),
    bold: lit('true'),
    fontColor: { solid: { color: lit(`'${C.fg}'`) } },
    heading: lit("'Heading3'"),
  } }],
  subTitle: subtitle ? [{ properties: {
    show: lit('true'),
    text: lit(`'${subtitle}'`),
    fontSize: lit('9D'),
    italic: lit('true'),
    fontColor: { solid: { color: lit(`'${C.subtitle}'`) } },
  } }] : [{ properties: { show: lit('false') } }],
});

// ---- visual builders ----
function card(x, y, w, h, z, projField, labelText, accent) {
  const v = {
    $schema: VC_SCHEMA, name: hex(10),
    position: { x, y, z, height: h, width: w, tabOrder: z },
    visual: {
      visualType: 'cardVisual',
      query: { queryState: { Data: { projections: [projField] } } },
      objects: {
        outline: [{ properties: { show: lit('false') }, selector: { id: 'default' } }],
      },
    },
  };
  if (labelText) {
    v.visual.objects.label = [{
      properties: { show: lit('true'), text: lit(`'${labelText}'`) },
      selector: { id: 'default' },
    }];
  }
  if (accent) {
    v.visual.objects.accentBar = [{
      properties: { show: lit('true'), color: { solid: { color: lit(`'${accent}'`) } }, position: lit("'Left'"), width: lit('4D') },
      selector: { id: 'default' },
    }];
  }
  return v;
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
        sortDefinition: opts.sort ? {
          sort: [{ field: yProjections[0].field, direction: opts.sort }], isDefaultSort: true,
        } : undefined,
      },
      objects,
      visualContainerObjects: opts.title ? titleVco(opts.title, opts.subtitle) : undefined,
    },
  };
}

// full line chart (axes shown). seriesColors: array of {queryRef,color} for per-series fill.
function line(x, y, w, h, z, catField, yProjections, opts = {}) {
  const objects = {
    legend: [{ properties: { show: opts.legend === false ? lit('false') : lit('true'), position: lit("'Top'") } }],
    labels: [{ properties: { show: lit('false') } }],
    lineStyles: [{ properties: { strokeWidth: lit('3D'), showMarker: lit('false') } }],
  };
  if (opts.seriesColors) {
    objects.dataPoint = opts.seriesColors.map((s) => ({
      properties: { fill: { solid: { color: lit(`'${s.color}'`) } } },
      selector: { metadata: s.queryRef },
    }));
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

function table(x, y, w, h, z, projections, title, subtitle) {
  return {
    $schema: VC_SCHEMA, name: hex(10),
    position: { x, y, z, height: h, width: w, tabOrder: z },
    visual: {
      visualType: 'tableEx',
      query: { queryState: { Values: { projections } } },
      objects: {
        general: [{ properties: { autoSizeColumnWidth: lit('true') } }],
      },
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
        header: [{ properties: { show: lit('true'), text: lit(`'${header}'`) } }],
      },
      visualContainerObjects: {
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
        fontSize: `${r.size}px`,
        fontWeight: r.bold ? 'bold' : 'normal',
        color: r.color || C.fg,
        fontFamily: r.semibold
          ? "'Segoe UI Semibold', wf_segoe-ui_semibold, helvetica, arial, sans-serif"
          : "'Segoe UI', wf_segoe-ui_normal, helvetica, arial, sans-serif",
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
  openRate: 'Open Claim Rate', closedRate: 'Closed Claim Rate',
  openCnt: 'Open Claim Count', closedCnt: 'Closed Claim Count',
};

// =================== PAGE 1 — Claims Performance at a Glance (Executive, Variant B) ===================
function page1() {
  const v = [];
  v.push(banner(0, 0, 1920, 104, 50, [
    [{ text: 'Claims Performance at a Glance', size: 28, bold: true, semibold: true, color: C.headerText }],
    [{ text: 'Portfolio health — claim spend, volume, severity and open / closed mix', size: 13, color: C.headerSub }],
  ], { bg: C.headerBg }));
  // single executive slicer (model has no Year column; Claim Type gives line-of-business focus)
  v.push(slicer(1592, 18, 296, 80, 200, columnField('claimtype_dim', 'Claim_Type_Name'), 'Claim Type', 'Dropdown'));

  // KPI strip — 5 cards full width, sparklines OFF (Variant B)
  const cards = [
    [m(M.total), 'Total Claim Amount', C.navy],
    [m(M.count), 'Claim Count', C.navy],
    [m(M.avg), 'Average Claim Amount', C.navy],
    [m(M.openRate), 'Open Claim Rate', C.steel],
    [m(M.closedRate), 'Closed Claim Rate', C.navy],
  ];
  const cw = 352, gap = 24; let cx = 32;
  cards.forEach((c, i) => { v.push(card(cx, 128, cw, 150, 1000 + i, c[0], c[1], c[2])); cx += cw + gap; });

  // analysis row: trend (left) + concentration (right)
  v.push(line(32, 304, 1080, 672, 1100,
    columnField(FACT, 'Claim_Date'), [m(M.total)],
    { color: C.navy, legend: false, title: 'Total Claim Amount Over Time',
      subtitle: 'Claim dollars trended across the reporting period' }));
  v.push(bar(1136, 304, 752, 672, 1110,
    columnField('claimtype_dim', 'Claim_Type_Name'), [m(M.total)],
    { sort: 'Descending', dataLabels: true, color: C.navy, title: 'Claim Spend Concentration by Claim Type',
      subtitle: 'Which claim types concentrate the most spend' }));

  v.push(banner(0, 1000, 1920, 80, 60, [
    [{ text: 'About this page: ', size: 13, bold: true, color: C.fg },
     { text: 'An executive view of overall claims performance — total claim spend, claim volume, average severity and the share of claims still open versus closed. The trend tracks claim dollars over time; the ranked bar shows which claim types concentrate the most spend. Use the Claim Type filter to focus on a line of business.', size: 13, color: C.body }],
  ], { bg: C.footerBg, padTop: 14, padBottom: 12 }));
  return writePage('claims_exec_p1', 'Performance at a Glance', v);
}

// =================== PAGE 2 — Claims Operations Workbench (Analytical, Variant A) ===================
function page2() {
  const v = [];
  v.push(banner(0, 0, 1920, 104, 50, [
    [{ text: 'Claims Operations Workbench', size: 28, bold: true, semibold: true, color: C.headerText }],
    [{ text: 'Slice the book — backlog, spend drivers, repair cycle time and claim detail', size: 13, color: C.headerSub }],
  ], { bg: C.headerBg }));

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

  const bx = 306, bw = 1582; // body region right of rail
  // hero: open vs closed backlog over time
  v.push(line(bx, 128, bw, 380, 1100,
    columnField(FACT, 'Claim_Date'), [m(M.openCnt), m(M.closedCnt)],
    { seriesColors: [
        { queryRef: `${MEAS}.${M.openCnt}`, color: C.steel },
        { queryRef: `${MEAS}.${M.closedCnt}`, color: C.navy },
      ], title: 'Open vs. Closed Claims Over Time',
      subtitle: 'Backlog signal — is the open book clearing or building over time' }));
  // supporting: spend by type + repair cycle time by network
  const half = (bw - 24) / 2;
  v.push(bar(bx, 532, half, 220, 1110,
    columnField('claimtype_dim', 'Claim_Type_Name'), [m(M.total)],
    { sort: 'Descending', dataLabels: true, color: C.navy, title: 'Claim Spend by Claim Type',
      subtitle: 'Spend drivers across claim categories' }));
  v.push(bar(bx + half + 24, 532, half, 220, 1120,
    columnField('repair_shop_dim', 'Network_Type'), [aggField('repair_shop_dim', 'Avg_Repair_Days', 'Avg')],
    { type: 'columnChart', sort: 'Descending', dataLabels: true, color: C.steel, title: 'Avg Repair Days by Network',
      subtitle: 'Repair cycle time by shop network' }));
  // detail table (all columns -> renders detail rows)
  v.push(table(bx, 776, bw, 200, 1130, [
    columnField(FACT, 'Claim_ID'),
    columnField(FACT, 'Claim_Date'),
    columnField('customer_dim', 'Customer_Name'),
    columnField('vehicle_dim', 'Make'),
    columnField('vehicle_dim', 'Model'),
    columnField('claimtype_dim', 'Claim_Type_Name'),
    columnField(FACT, 'Claim_Amount'),
    columnField(FACT, 'Claim_Status'),
    columnField('adjuster_dim', 'Adjuster_Name'),
    columnField('repair_shop_dim', 'Shop_Name'),
  ], 'Claim Detail', 'Individual claims across the current filter selection'));

  v.push(banner(0, 1000, 1920, 80, 60, [
    [{ text: 'About this page: ', size: 13, bold: true, color: C.fg },
     { text: 'An operational workbench for adjusters and claims managers. The hero trend compares open versus closed claim volume to reveal whether the backlog is clearing or building. Supporting charts show spend by claim type and average repair-cycle days by network, and the detail grid lists individual claims. Use the left filter rail to slice by status, type, region, network and state.', size: 13, color: C.body }],
  ], { bg: C.footerBg, padTop: 14, padBottom: 12 }));
  return writePage('claims_ops_p2', 'Operations Workbench', v);
}

// =================== THEME ===================
function writeTheme() {
  const guid = hex(4);
  const fname = `ClaimsExecCool-${guid}.json`;
  if (fs.existsSync(RR)) {
    fs.readdirSync(RR).filter((f) => /^ClaimsExecCool-.*\.json$/.test(f))
      .forEach((f) => fs.rmSync(path.join(RR, f), { force: true }));
  }
  const theme = {
    name: fname,
    dataColors: [C.navy, C.steel, C.navySoft, C.teal, C.slate, C.amber, '#6E89A8', '#C2CEDB'],
    good: C.green, neutral: C.amber, bad: '#B4434E',
    background: '#FFFFFF', foreground: C.fg, tableAccent: C.navy,
    textClasses: {
      title: { fontFace: 'Segoe UI Semibold', fontSize: 14, color: C.fg },
      header: { fontFace: 'Segoe UI Semibold', fontSize: 12, color: '#334155' },
      label: { fontFace: 'Segoe UI', fontSize: 10, color: C.label },
      callout: { fontFace: 'Segoe UI Semibold', fontSize: 30, color: C.navy },
    },
    visualStyles: {
      '*': {
        '*': {
          background: [{ show: true, color: { solid: { color: '#FFFFFF' } }, transparency: 0 }],
          border: [{ show: true, color: { solid: { color: C.cardBorder } }, radius: 12 }],
          dropShadow: [{ show: true, color: { solid: { color: C.fg } }, position: 'Outer', preset: 'Custom', shadowSpread: 2, shadowBlur: 10, transparency: 92, angle: 90, shadowDistance: 2 }],
          '*': [{ fontFamily: "'Segoe UI', wf_segoe-ui_normal, helvetica, arial, sans-serif" }],
          title: [{ show: false }],
        },
      },
      cardVisual: {
        '*': {
          value: [{ fontSize: 30, fontFamily: 'Segoe UI Semibold', fontColor: { solid: { color: C.navy } } }],
          label: [{ fontSize: 10, fontColor: { solid: { color: C.label } } }],
          accentBar: [{ show: true, color: { solid: { color: C.navy } }, position: 'Left', width: 4 }],
        },
      },
      textbox: {
        '*': {
          background: [{ show: true, color: { solid: { color: '#FFFFFF' } }, transparency: 0 }],
          border: [{ show: false }],
          padding: [{ top: 8, bottom: 8, left: 12, right: 12 }],
        },
      },
      page: { '*': { background: [{ color: { solid: { color: C.pageBg } }, transparency: 0 }] } },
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
  let rp = report.resourcePackages.find((p) => p.type === 'RegisteredResources');
  if (!rp) { rp = { name: 'RegisteredResources', type: 'RegisteredResources', items: [] }; report.resourcePackages.push(rp); }
  rp.items = [{ name: fname, path: fname, type: 'CustomTheme' }];
  writeJson(reportJsonPath, report);
}

// =================== RUN ===================
// remove the old scaffold page(s)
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
console.log('Built claims_report:', p1, p2, '| theme', themeFile);
