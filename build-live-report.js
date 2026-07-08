// PBIR generator for "Auto Insurance Claims — Executive Readout" (live.pbip).
// Model: autoclaims_sm (live, DirectLake) in workspace Amol_dev.
// Uses the CURRENT friendly model names (Claims, Customer, Policy, Vehicle,
// Adjuster, 'Repair Shop', 'Claim Type', 'Claims Measures').
// Design identity: "Executive Readout" — clean indigo corporate look, blue title bars.
// 2 pages: Executive Summary + Claims Risk & Operations.
// Run from C:\code\report_test:  node build-live-report.js
const fs = require('fs');
const path = require('path');
const crypto = require('crypto');

const ROOT = path.join(__dirname, 'live.Report');
const DEF = path.join(ROOT, 'definition');
const PAGES = path.join(DEF, 'pages');
const BMK = path.join(DEF, 'bookmarks');
const RR = path.join(ROOT, 'StaticResources', 'RegisteredResources');

const VC_SCHEMA = 'https://developer.microsoft.com/json-schemas/fabric/item/report/definition/visualContainer/2.9.0/schema.json';
const PAGE_SCHEMA = 'https://developer.microsoft.com/json-schemas/fabric/item/report/definition/page/2.1.0/schema.json';

const hex = (n) => crypto.randomBytes(n).toString('hex');
const writeJson = (p, o) => { fs.mkdirSync(path.dirname(p), { recursive: true }); fs.writeFileSync(p, JSON.stringify(o, null, 2)); };

// ---- Executive Readout palette (indigo title bars + disciplined categorical mix) ----
const C = {
  titleBar: '#27406B', titleText: '#FFFFFF', underline: '#27406B',
  indigo: '#27406B', blue: '#3B6FB5', teal: '#0E7C86', green: '#2E8B6B',
  amber: '#C2410C', red: '#B91C1C', violet: '#6D28D9', sky: '#5B8DEF',
  lavender: '#9AA8D9', slate: '#64748B',
  fg: '#16243B', label: '#5B6675', subtitle: '#6B7280', body: '#475569',
  pageBg: '#FFFFFF', cardBg: '#FFFFFF', cardBorder: '#DCE2EC',
  headerBg: '#FFFFFF', headerText: '#16243B', headerSub: '#6B7280',
  footerBg: '#EEF2F8',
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

// Solid indigo title bar with white text (Executive Readout signature).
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
function card(x, y, w, h, z, projField, labelText) {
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
      visualContainerObjects: opts.title ? titleVco(opts.title) : undefined,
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
      visualContainerObjects: opts.title ? titleVco(opts.title) : undefined,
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
      visualContainerObjects: opts.title ? titleVco(opts.title) : undefined,
    },
  };
}

function table(x, y, w, h, z, projections, title) {
  return {
    $schema: VC_SCHEMA, name: hex(10),
    position: { x, y, z, height: h, width: w, tabOrder: z },
    visual: {
      visualType: 'tableEx',
      query: { queryState: { Values: { projections } } },
      objects: { general: [{ properties: { autoSizeColumnWidth: lit('true') } }] },
      visualContainerObjects: title ? titleVco(title) : undefined,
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

// ---- info popup (i button + bookmark-toggled explanation box) ----
// Stable names so the bookmarks can reference the popup group.
const INFO = {
  group: hex(10), backdrop: hex(10), panel: hex(10), close: hex(10), iBtn: hex(10),
  showBk: 'showTotalSpendInfo', hideBk: 'hideTotalSpendInfo',
};

// Action button (the "i" trigger and the popup close "X"). Navigates to a
// bookmark on click via visualContainerObjects.visualLink.
function actionBtn(x, y, w, h, z, label, bookmarkName, opts = {}) {
  const v = {
    $schema: VC_SCHEMA, name: opts.name || hex(10),
    position: { x, y, z, height: h, width: w, tabOrder: z },
    visual: {
      visualType: 'actionButton',
      objects: {
        text: [{ properties: {
          text: lit(`'${label}'`),
          fontColor: { solid: { color: lit(`'${opts.fontColor || '#FFFFFF'}'`) } },
          fontSize: lit(`${opts.fontSize || 13}D`),
          bold: lit(opts.bold === false ? 'false' : 'true'),
          leftMargin: lit('0D'), rightMargin: lit('0D'), topMargin: lit('0D'), bottomMargin: lit('0D'),
        }, selector: { id: 'default' } }],
        fill: [{ properties: {
          show: lit('true'),
          fillColor: { solid: { color: lit(`'${opts.fill || C.titleBar}'`) } },
          transparency: lit('0D'),
        }, selector: { id: 'default' } }],
        shape: [{ properties: { roundEdge: lit(`${opts.round ?? 40}D`) }, selector: { id: 'default' } }],
        outline: [{ properties: { show: lit('false') } }],
      },
      visualContainerObjects: {
        visualLink: [{ properties: {
          show: lit('true'), type: lit("'Bookmark'"), bookmark: lit(`'${bookmarkName}'`),
        } }],
      },
    },
  };
  if (opts.parentGroupName) v.parentGroupName = opts.parentGroupName;
  return v;
}

// Hidden grouping container that holds the modal pieces; toggled by the bookmarks.
function infoGroup() {
  return {
    $schema: VC_SCHEMA, name: INFO.group,
    position: { x: 0, y: 0, z: 5000, width: 1920, height: 1080, tabOrder: 5000 },
    visualGroup: { displayName: 'Total Spend Info', groupMode: 'ScaleMode' },
    isHidden: true,
  };
}

// Dim full-page backdrop behind the modal panel.
function infoBackdrop() {
  const v = banner(0, 0, 1920, 1080, 5001, [[{ text: ' ', size: 1, color: '#FFFFFF' }]],
    { bg: '#0F172A', padTop: 0, padBottom: 0 });
  v.name = INFO.backdrop;
  v.parentGroupName = INFO.group;
  v.visual.visualContainerObjects.background = [{ properties: {
    show: lit('true'), color: { solid: { color: lit("'#0F172A'") } }, transparency: lit('45D') } }];
  return v;
}

// The explanation card (white panel, indigo border, soft shadow).
function infoPanel(x, y, w, h, z, paragraphs) {
  const v = banner(x, y, w, h, z, paragraphs, { bg: '#FFFFFF', align: 'left', padTop: 24, padBottom: 24 });
  v.name = INFO.panel;
  v.parentGroupName = INFO.group;
  v.visual.visualContainerObjects.border = [{ properties: {
    show: lit('true'), color: { solid: { color: lit(`'${C.titleBar}'`) } }, radius: lit('10D') } }];
  v.visual.visualContainerObjects.dropShadow = [{ properties: {
    show: lit('true'), color: { solid: { color: lit("'#0F172A'") } }, position: lit("'Outer'"),
    preset: lit("'Custom'"), shadowSpread: lit('2D'), shadowBlur: lit('18D'),
    transparency: lit('65D'), angle: lit('90D'), shadowDistance: lit('3D') } }];
  return v;
}

// Bookmarks: definition/bookmarks/{bookmarks.json + two .bookmark.json}.
// Toggle the popup group's isHidden (exploration state version 1.3 — matches Desktop).
function writeBookmarks() {
  if (fs.existsSync(BMK)) fs.rmSync(BMK, { recursive: true, force: true });
  fs.mkdirSync(BMK, { recursive: true });
  const mk = (name, displayName, hidden) => ({
    $schema: 'https://developer.microsoft.com/json-schemas/fabric/item/report/definition/bookmark/2.1.0/schema.json',
    displayName, name,
    options: { applyOnlyToTargetVisuals: true, targetVisualNames: [INFO.group] },
    explorationState: {
      version: '1.3', activeSection: 'exec_summary',
      sections: { exec_summary: { visualContainers: {}, visualContainerGroups: { [INFO.group]: { isHidden: hidden } } } },
    },
  });
  writeJson(path.join(BMK, `${INFO.showBk}.bookmark.json`), mk(INFO.showBk, 'Show Total Spend Info', false));
  writeJson(path.join(BMK, `${INFO.hideBk}.bookmark.json`), mk(INFO.hideBk, 'Hide Total Spend Info', true));
  writeJson(path.join(BMK, 'bookmarks.json'), {
    $schema: 'https://developer.microsoft.com/json-schemas/fabric/item/report/definition/bookmarksMetadata/1.0.0/schema.json',
    items: [{ name: INFO.showBk }, { name: INFO.hideBk }],
  });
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

// =================== MODEL CONSTANTS (autoclaims_sm — current friendly names) ===================
const FACT = 'Claims';
const MEAS = 'Claims Measures';
const m = (name) => measureField(MEAS, name);
const M = {
  total: 'Total Claim Amount', count: 'Claim Count', avg: 'Average Claim Amount',
  openRate: 'Open Claim Rate', openCnt: 'Open Claim Count', closedCnt: 'Closed Claim Count',
  backlog: 'Backlog Count', avgOpen: 'Average Open Claim Amount', avgDaysOpen: 'Avg Days Open',
  coverage: 'Coverage Limit', util: 'Coverage Utilization %',
};

const REFRESH = [
  [{ text: 'Report Refreshed : 6/16/2026', size: 11, color: C.headerSub }],
  [{ text: 'Source : autoclaims_sm (Amol_dev)', size: 11, color: C.headerSub }],
];

// =================== PAGE 1 — Executive Summary ===================
function page1() {
  const v = [];
  v.push(banner(0, 0, 1180, 96, 50, [
    [{ text: 'Auto Insurance Claims — Executive Readout', size: 26, bold: true, semibold: true, color: C.headerText }],
    [{ text: 'Portfolio performance, exposure and emerging risk', size: 12, italic: true, color: C.headerSub }],
  ], { bg: C.headerBg, padTop: 16, padBottom: 12 }));
  v.push(banner(1180, 18, 708, 64, 55, REFRESH, { bg: C.headerBg, align: 'right', padTop: 12, padBottom: 6 }));
  v.push(banner(0, 96, 1920, 4, 60, [[{ text: ' ', size: 1, color: C.underline }]], { bg: C.underline, padTop: 0, padBottom: 0 }));

  // KPI strip — 5 cards full width
  const cards = [
    [m(M.total), 'Total Claim Spend'],
    [m(M.count), 'Claim Count'],
    [m(M.openRate), 'Open Claim Rate'],
    [m(M.avg), 'Average Claim Severity'],
    [m(M.util), 'Coverage Utilization %'],
  ];
  const cw = 352, gap = 24; let cx = 32;
  cards.forEach((c, i) => { v.push(card(cx, 128, cw, 150, 1000 + i, c[0], c[1])); cx += cw + gap; });

  // "i" info button on the Total Claim Spend card (first card) -> opens explanation popup
  v.push(actionBtn(32 + cw - 38, 138, 26, 26, 1500, 'i', INFO.showBk,
    { name: INFO.iBtn, fontSize: 14, fill: C.titleBar, fontColor: '#FFFFFF', round: 40 }));

  // Hidden modal explaining the Total Claim Spend measure (toggled by bookmarks).
  v.push(infoGroup());
  v.push(infoBackdrop());
  v.push(infoPanel(580, 320, 760, 392, 5002, [
    [{ text: 'Total Claim Spend', size: 22, bold: true, semibold: true, color: C.titleBar }],
    [{ text: 'Measure: Total Claim Amount  ·  Claims Measures', size: 12, italic: true, color: C.headerSub }],
    [{ text: ' ', size: 6, color: C.body }],
    [{ text: 'The sum of every claim\u2019s amount within the current filter context — the gross financial exposure paid or reserved across the auto-insurance claims book.', size: 14, color: C.body }],
    [{ text: ' ', size: 6, color: C.body }],
    [{ text: 'DAX:  ', size: 13, bold: true, color: C.fg }, { text: 'SUM( Claims[Claim Amount] )', size: 13, color: C.blue }],
    [{ text: ' ', size: 6, color: C.body }],
    [{ text: 'Use it to size overall cost. Slice by claim type, state, vehicle or time to see what drives spend — it rises with both claim volume and severity.', size: 14, color: C.body }],
  ]));
  v.push(actionBtn(580 + 760 - 44, 332, 30, 30, 5003, '\u2715', INFO.hideBk,
    { name: INFO.close, fontSize: 14, fill: C.titleBar, fontColor: '#FFFFFF', round: 40, parentGroupName: INFO.group }));

  // analysis row 1: spend trend (left) + cost-by-type ranking (right)
  const half = 916;
  v.push(line(32, 304, half, 336, 1100, columnField(FACT, 'Claim Date'), [m(M.total)],
    { color: C.blue, legend: false, title: 'Claim Spend Over Time' }));
  v.push(bar(972, 304, half, 336, 1110, columnField('Claim Type', 'Claim Type Name'), [m(M.total)],
    { sort: 'Descending', dataLabels: true, color: C.green, title: 'Claim Spend by Claim Type' }));

  // analysis row 2: geographic concentration (left) + severity by vehicle type (right)
  v.push(azureMap(32, 664, half, 336, 1120, columnField('Customer', 'State'), m(M.total),
    { color: C.blue, title: 'Claim Spend by State' }));
  v.push(bar(972, 664, half, 336, 1130, columnField('Vehicle', 'Vehicle Type'), [m(M.avg)],
    { sort: 'Descending', dataLabels: true, color: C.violet, title: 'Average Severity by Vehicle Type' }));

  v.push(banner(0, 1000, 1920, 80, 60, [
    [{ text: 'About this page: ', size: 13, bold: true, color: C.fg },
     { text: 'A one-glance executive view of the claims book — total claim spend, claim volume, the share of claims still open (exposure), average claim severity and how hard policy coverage is being utilized. The trend tracks spend over time, the ranked bar shows where cost concentrates by claim type, the map shows geographic concentration, and the vehicle bar shows where severity runs highest.', size: 13, color: C.body }],
  ], { bg: C.footerBg, padTop: 14, padBottom: 12 }));
  return writePage('exec_summary', 'Executive Summary', v);
}

// =================== PAGE 2 — Claims Risk & Operations ===================
function page2() {
  const v = [];
  v.push(banner(0, 0, 1180, 96, 50, [
    [{ text: 'Claims Risk & Operations', size: 26, bold: true, semibold: true, color: C.headerText }],
    [{ text: 'Backlog, exposure concentration and cycle-time', size: 12, italic: true, color: C.headerSub }],
  ], { bg: C.headerBg, padTop: 16, padBottom: 12 }));
  v.push(banner(1180, 18, 708, 64, 55, REFRESH, { bg: C.headerBg, align: 'right', padTop: 12, padBottom: 6 }));
  v.push(banner(0, 96, 1920, 4, 60, [[{ text: ' ', size: 1, color: C.underline }]], { bg: C.underline, padTop: 0, padBottom: 0 }));

  // left filter rail — 4 slicers
  const rail = [
    [columnField(FACT, 'Claim Status'), 'Claim Status', 'VerticalList'],
    [columnField('Claim Type', 'Claim Type Name'), 'Claim Type', 'Dropdown'],
    [columnField('Adjuster', 'Region'), 'Adjuster Region', 'Dropdown'],
    [columnField('Customer', 'State'), 'Customer State', 'Dropdown'],
  ];
  let sy = 128; const sh = 176, sgap = 20;
  rail.forEach((s, i) => { v.push(slicer(32, sy, 250, sh, 200 + i, s[0], s[1], s[2])); sy += sh + sgap; });

  const bx = 306, bw = 1582;
  // status tiles — 4 cards focused on open risk / exposure / cycle time
  const tiles = [
    [m(M.backlog), 'Open Claim Backlog'],
    [m(M.avgDaysOpen), 'Avg Days Open'],
    [m(M.avgOpen), 'Avg Open Exposure'],
    [m(M.util), 'Coverage Utilization %'],
  ];
  const tw = 383, tgap = 16; let tx = bx;
  tiles.forEach((t, i) => { v.push(card(tx, 128, tw, 130, 1200 + i, t[0], t[1])); tx += tw + tgap; });

  // surveillance row: open-vs-closed clearing trend (left) + workload by region (right)
  v.push(line(bx, 274, 946, 340, 1300, columnField(FACT, 'Claim Date'), [m(M.openCnt), m(M.closedCnt)],
    { seriesColors: [
        { queryRef: `${MEAS}.${M.openCnt}`, color: C.red },
        { queryRef: `${MEAS}.${M.closedCnt}`, color: C.green },
      ], title: 'Open vs. Closed Claims Over Time' }));
  v.push(bar(bx + 970, 274, 612, 340, 1310, columnField('Adjuster', 'Region'), [m(M.openCnt)],
    { sort: 'Descending', dataLabels: true, color: C.lavender, title: 'Open Workload by Adjuster Region' }));

  // exposure row: top customer exposure table (left) + slowest repair shops (right)
  v.push(table(bx, 638, 946, 338, 1320, [
    columnField('Customer', 'Customer Name'),
    m(M.total),
    m(M.openCnt),
    m(M.util),
  ], 'Top Customer Exposure'));
  v.push(bar(bx + 970, 638, 612, 338, 1330, columnField('Repair Shop', 'Shop Name'), [aggField('Repair Shop', 'Avg Repair Days', 'Avg')],
    { sort: 'Descending', dataLabels: true, color: C.violet, title: 'Slowest Repair Shops' }));

  v.push(banner(0, 1000, 1920, 80, 60, [
    [{ text: 'About this page: ', size: 13, bold: true, color: C.fg },
     { text: 'A risk and operations workbench. The tiles size the open backlog, how long unclosed claims have aged, average open exposure and coverage utilization. The hero trend compares open versus closed claim volume to show whether the backlog is clearing or building; the region bar shows where open work concentrates; the table ranks customers by claim exposure and coverage utilization; and the repair-shop bar surfaces cycle-time bottlenecks. Use the left filter rail to slice by status, type, region and state.', size: 13, color: C.body }],
  ], { bg: C.footerBg, padTop: 14, padBottom: 12 }));
  return writePage('risk_operations', 'Risk & Operations', v);
}

// =================== THEME (Executive Readout) ===================
function writeTheme() {
  const guid = hex(4);
  const fname = `ExecReadout-${guid}.json`;
  if (fs.existsSync(RR)) {
    fs.readdirSync(RR).filter((f) => /^ExecReadout-.*\.json$/.test(f)).forEach((f) => fs.rmSync(path.join(RR, f), { force: true }));
  }
  const theme = {
    name: fname,
    dataColors: [C.indigo, C.teal, C.green, C.amber, C.violet, C.sky, C.red, C.slate],
    good: C.green, neutral: C.amber, bad: C.red,
    background: '#FFFFFF', foreground: C.fg, tableAccent: C.indigo,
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
writeBookmarks();
console.log('Built live executive readout:', p1, p2, '| theme', themeFile);
