// PBIR generator for Claims 360 report — modern professional, operational tone.
// Run from C:\code\report_test. Writes pages, visuals, and a custom theme,
// then registers the theme in report.json.
const fs = require('fs');
const path = require('path');
const crypto = require('crypto');

const ROOT = path.join(__dirname, 'test.Report');
const DEF = path.join(ROOT, 'definition');
const PAGES = path.join(DEF, 'pages');
const RR = path.join(ROOT, 'StaticResources', 'RegisteredResources');

const VC_SCHEMA = 'https://developer.microsoft.com/json-schemas/fabric/item/report/definition/visualContainer/2.9.0/schema.json';
const PAGE_SCHEMA = 'https://developer.microsoft.com/json-schemas/fabric/item/report/definition/page/2.1.0/schema.json';

const hex = (n) => crypto.randomBytes(n).toString('hex');
const writeJson = (p, o) => { fs.mkdirSync(path.dirname(p), { recursive: true }); fs.writeFileSync(p, JSON.stringify(o, null, 2)); };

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

// title visualContainerObject — clean modern heading
const titleVco = (text) => ({
  title: [{ properties: {
    show: lit('true'),
    text: lit(`'${text}'`),
    fontSize: lit('12D'),
    bold: lit('true'),
    fontColor: { solid: { color: lit("'#1E293B'") } },
    heading: lit("'Heading3'"),
  } }],
  subTitle: [{ properties: { show: lit('false') } }],
});

// ---- visual builders ----
function card(x, y, w, h, z, table, measures, labelText) {
  const projections = measures.map((m) => measureField(table, m));
  const v = {
    $schema: VC_SCHEMA, name: hex(10),
    position: { x, y, z, height: h, width: w, tabOrder: z },
    visual: {
      visualType: 'cardVisual',
      query: { queryState: { Data: { projections } } },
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
  return v;
}

// Inline KPI sparkline: chrome-less mini line chart trending a measure over Claim_Date.
// Rendered transparently on top of a card so it sits in the card's lower band.
function sparkline(x, y, w, h, z, valueProj, color = '#4F7CF4') {
  const catField = columnField(FACT, 'Claim_Date');
  return {
    $schema: VC_SCHEMA, name: hex(10),
    position: { x, y, z, height: h, width: w, tabOrder: z },
    visual: {
      visualType: 'lineChart',
      query: {
        queryState: {
          Category: { projections: [catField] },
          Y: { projections: [valueProj] },
        },
        sortDefinition: {
          sort: [{ field: catField.field, direction: 'Ascending' }],
          isDefaultSort: true,
        },
      },
      objects: {
        categoryAxis: [{ properties: { show: lit('false') } }],
        valueAxis: [{ properties: { show: lit('false') } }],
        legend: [{ properties: { show: lit('false') } }],
        labels: [{ properties: { show: lit('false') } }],
        dataPoint: [{ properties: { fill: { solid: { color: lit(`'${color}'`) } } } }],
        lineStyles: [{ properties: { strokeWidth: lit('2D'), showMarker: lit('false') } }],
      },
      visualContainerObjects: {
        background: [{ properties: { show: lit('false') } }],
        border: [{ properties: { show: lit('false') } }],
        dropShadow: [{ properties: { show: lit('false') } }],
        title: [{ properties: { show: lit('false') } }],
      },
    },
  };
}

function bar(x, y, w, h, z, catField, yProjections, opts = {}) {
  const type = opts.type || 'barChart';
  const objects = {};
  if (opts.dataLabels) objects.labels = [{ properties: { show: lit('true') } }];
  if (opts.hideLegend) objects.legend = [{ properties: { show: lit('false') } }];
  const v = {
    $schema: VC_SCHEMA, name: hex(10),
    position: { x, y, z, height: h, width: w, tabOrder: z },
    visual: {
      visualType: type,
      query: {
        queryState: {
          Category: { projections: [catField] },
          Y: { projections: yProjections },
        },
        sortDefinition: opts.sort ? {
          sort: [{ field: yProjections[0].field, direction: opts.sort }],
          isDefaultSort: true,
        } : undefined,
      },
      objects: Object.keys(objects).length ? objects : undefined,
      visualContainerObjects: opts.title ? titleVco(opts.title) : undefined,
    },
  };
  return v;
}

// Pareto: line + stacked column combo. Column = value (sorted desc), line = cumulative %.
function pareto(x, y, w, h, z, catField, columnProj, lineProj, title) {
  const objects = {
    labels: [{ properties: { show: lit('false') } }],
    legend: [{ properties: { show: lit('false') } }],
  };
  return {
    $schema: VC_SCHEMA, name: hex(10),
    position: { x, y, z, height: h, width: w, tabOrder: z },
    visual: {
      visualType: 'lineStackedColumnComboChart',
      query: {
        queryState: {
          Category: { projections: [catField] },
          Y: { projections: [columnProj] },
          Y2: { projections: [lineProj] },
        },
        sortDefinition: {
          sort: [{ field: columnProj.field, direction: 'Descending' }],
          isDefaultSort: true,
        },
      },
      objects,
      visualContainerObjects: title ? titleVco(title) : undefined,
    },
  };
}

function donut(x, y, w, h, z, legendField, valueProj, title) {
  return {
    $schema: VC_SCHEMA, name: hex(10),
    position: { x, y, z, height: h, width: w, tabOrder: z },
    visual: {
      visualType: 'donutChart',
      query: { queryState: { Category: { projections: [legendField] }, Y: { projections: [valueProj] } } },
      visualContainerObjects: title ? titleVco(title) : undefined,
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
      visualContainerObjects: title ? titleVco(title) : undefined,
    },
  };
}

function slicer(x, y, w, h, z, colField, header, mode) {
  const isTile = mode === 'tile';
  if (isTile) {
    return {
      $schema: VC_SCHEMA, name: hex(10),
      position: { x, y, z, height: h, width: w, tabOrder: z },
      visual: {
        visualType: 'advancedSlicerVisual',
        query: { queryState: { Values: { projections: [colField] } } },
        objects: { header: [{ properties: { show: lit('true'), text: lit(`'${header}'`) } }] },
      },
    };
  }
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
  // paragraphs: array of lines; each line is an array of runs {text, size, bold, color, semibold}
  const paras = paragraphs.map((runs) => ({
    textRuns: runs.map((r) => ({
      value: r.text,
      textStyle: {
        fontSize: `${r.size}px`,
        fontWeight: r.bold ? 'bold' : 'normal',
        color: r.color || '#FFFFFF',
        fontFamily: r.semibold
          ? "'Segoe UI Semibold', wf_segoe-ui_semibold, helvetica, arial, sans-serif"
          : "'Segoe UI', wf_segoe-ui_normal, helvetica, arial, sans-serif",
      },
    })),
    horizontalTextAlignment: opts.align || 'left',
  }));
  const navy = opts.bg || '#11223B';
  return {
    $schema: VC_SCHEMA, name: hex(10),
    position: { x, y, z, height: h, width: w, tabOrder: z },
    visual: {
      visualType: 'textbox',
      objects: {
        general: [{ properties: { paragraphs: paras } }],
      },
      visualContainerObjects: {
        background: [{ properties: {
          show: lit('true'),
          color: { solid: { color: lit(`'${navy}'`) } },
          transparency: lit('0D'),
        } }],
        border: [{ properties: { show: lit('false') } }],
        dropShadow: [{ properties: { show: lit('false') } }],
        padding: [{ properties: {
          top: lit(`${opts.padTop ?? 18}D`),
          bottom: lit(`${opts.padBottom ?? 14}D`),
          left: lit('40D'),
          right: lit('40D'),
        } }],
      },
    },
  };
}

// ---- page writer ----
function writePage(pageName, displayName, order, visuals) {
  const dir = path.join(PAGES, pageName);
  writeJson(path.join(dir, 'page.json'), {
    $schema: PAGE_SCHEMA, name: pageName, displayName,
    displayOption: 'FitToPage', height: 1080, width: 1920,
  });
  visuals.forEach((v) => writeJson(path.join(dir, 'visuals', v.name, 'visual.json'), v));
  return pageName;
}

// =================== MEASURE / FIELD constants ===================
const FACT = 'Claims_Fact';
const M = {
  total: 'Total Claim Amount', count: 'Claim Count', open: 'Open Claims Count',
  openRate: 'Open Claims Rate %', avg: 'Average Claim Amount', loss: 'Loss Ratio %',
  distinct: 'Distinct Claimants', perCust: 'Claims Per Customer', max: 'Max Claim Amount',
  perAdj: 'Claims Per Adjuster', dur: 'Average Claim Duration', closedRate: 'Closed Claims Rate %',
  closed: 'Closed Claims Count', highRate: 'High-Value Claim Rate %',
};

// =================== PAGE 1 — Claims Overview ===================
function page1() {
  const v = [];
  // header bar (title + subtitle, white on navy)
  v.push(banner(0, 0, 1920, 104, 50, [
    [{ text: 'Claims Overview', size: 28, bold: true, semibold: true, color: '#1E293B' }],
    [{ text: 'Portfolio health — volume, value, status and loss ratio', size: 13, color: '#8A94A6' }],
  ], { bg: '#FFFFFF' }));
  // slicers on the header bar (right)
  v.push(slicer(1356, 16, 250, 80, 200, columnField('ClaimType_Dim', 'Claim_Type_Name'), 'Claim Type', 'Dropdown'));
  v.push(slicer(1624, 16, 256, 80, 210, columnField(FACT, 'Claim_Status'), 'Status', 'Dropdown'));
  // KPI rail (left), 6 cards
  const rail = [
    [M.total, 'Total Claim Amount'], [M.count, 'Claim Count'], [M.open, 'Open Claims'],
    [M.openRate, 'Open Rate'], [M.avg, 'Avg Claim'], [M.loss, 'Loss Ratio'],
  ];
  let cy = 110; const ch = 144; const gap = 4;
  rail.forEach((r, i) => {
    v.push(card(40, cy, 300, ch, 1000 + i, FACT, [r[0]], r[1]));
    v.push(sparkline(54, cy + ch - 92, 272, 88, 1300 + i, measureField(FACT, r[0])));
    cy += ch + gap;
  });
  // mid-left: amount by type (bar)
  v.push(bar(372, 120, 736, 412, 1100,
    columnField('ClaimType_Dim', 'Claim_Type_Name'), [measureField(FACT, M.total)],
    { sort: 'Descending', dataLabels: true, hideLegend: true, title: 'Total Claim Amount by Claim Type' }));
  // mid-right: status donut
  v.push(donut(1132, 120, 748, 412, 1110,
    columnField(FACT, 'Claim_Status'), measureField(FACT, M.count), 'Claim Count by Status'));
  // lower-left: claims value by state (bar)
  v.push(bar(372, 548, 736, 442, 1120,
    columnField('Customer_Dim', 'State'), [measureField(FACT, M.total)],
    { sort: 'Descending', dataLabels: true, hideLegend: true, title: 'Total Claim Amount by State' }));
  // lower-right: Pareto of claim amount by customer (column + cumulative % line)
  v.push(pareto(1132, 548, 748, 442, 1130,
    columnField('Customer_Dim', 'Customer_Name'),
    measureField(FACT, M.total), measureField(FACT, 'Claim Amount Cumulative %'),
    'Claim Amount Pareto by Customer'));
  // footer writeup bar
  v.push(banner(0, 1000, 1920, 80, 60, [
    [{ text: 'About this page: ', size: 13, bold: true, color: '#1E293B' },
     { text: 'Claims Overview summarizes overall portfolio health — total claim value, claim volume, the open-claim backlog and loss ratio. The bar charts break claim value down by claim type and by customer state, and the Pareto chart ranks customers by claim amount with a cumulative-percentage line to reveal the 80/20 concentration of value. The donut shows the open-versus-closed status mix. Use the Claim Type and Status filters in the header to focus the view.', size: 13, color: '#5C6B7A' }],
  ], { bg: '#EEF1F6', padTop: 14, padBottom: 12 }));
  return writePage('claims_overview_p1', 'Claims Overview', 0, v);
}

// =================== PAGE 2 — Customer 360 ===================
function page2() {
  const v = [];
  v.push(banner(0, 0, 1920, 104, 50, [
    [{ text: 'Customer 360', size: 28, bold: true, semibold: true, color: '#1E293B' }],
    [{ text: 'Who is claiming — demographics, frequency and exposure', size: 13, color: '#8A94A6' }],
  ], { bg: '#FFFFFF' }));
  v.push(slicer(1356, 16, 250, 80, 200, columnField('Customer_Dim', 'State'), 'State', 'Dropdown'));
  v.push(slicer(1624, 16, 256, 80, 210, columnField('Policy_Dim', 'Policy_Type'), 'Policy Type', 'Dropdown'));
  const rail = [
    [M.distinct, 'Distinct Claimants'], [M.perCust, 'Claims / Customer'],
    [M.avg, 'Avg Claim'], [M.max, 'Max Claim'],
  ];
  let cy = 120; const ch = 206; const gap = 16;
  rail.forEach((r, i) => {
    v.push(card(40, cy, 300, ch, 1000 + i, FACT, [r[0]], r[1]));
    v.push(sparkline(54, cy + ch - 102, 272, 90, 1300 + i, measureField(FACT, r[0])));
    cy += ch + gap;
  });
  // top-left: claims by age band (histogram)
  v.push(bar(372, 120, 736, 412, 1100,
    columnField('Age Bands', 'Age Band'), [measureField(FACT, 'Claims by Age Band')],
    { type: 'columnChart', dataLabels: true, hideLegend: true, title: 'Claim Count by Customer Age' }));
  // top-right: total amount by gender (bar)
  v.push(bar(1132, 120, 748, 412, 1110,
    columnField('Customer_Dim', 'Gender'), [measureField(FACT, M.total)],
    { sort: 'Descending', dataLabels: true, hideLegend: true, title: 'Total Claim Amount by Gender' }));
  // lower-left: amount by policy type (bar)
  v.push(bar(372, 548, 736, 442, 1120,
    columnField('Policy_Dim', 'Policy_Type'), [measureField(FACT, M.total)],
    { sort: 'Descending', dataLabels: true, hideLegend: true, title: 'Total Claim Amount by Policy Type' }));
  // lower-right: top customers table
  v.push(table(1132, 548, 748, 442, 1130, [
    columnField('Customer_Dim', 'Customer_Name'),
    columnField('Customer_Dim', 'State'),
    measureField(FACT, M.count),
    measureField(FACT, M.total),
    measureField(FACT, M.avg),
  ], 'Top Customers by Total Claim Amount'));
  // footer writeup bar
  v.push(banner(0, 1000, 1920, 80, 60, [
    [{ text: 'About this page: ', size: 13, bold: true, color: '#1E293B' },
     { text: 'Customer 360 profiles who is filing claims — distinct claimants, claim frequency per customer and total exposure. The charts break claim volume down by customer age and claim value by gender and policy type, with a table of the highest-value customers. Filter by State and Policy Type to segment the audience.', size: 13, color: '#5C6B7A' }],
  ], { bg: '#EEF1F6', padTop: 14, padBottom: 12 }));
  return writePage('customer_360_p2', 'Customer 360', 1, v);
}

// =================== PAGE 3 — Adjuster & Operations ===================
function page3() {
  const v = [];
  v.push(banner(0, 0, 1920, 104, 50, [
    [{ text: 'Adjuster & Operations', size: 28, bold: true, semibold: true, color: '#1E293B' }],
    [{ text: 'Handling efficiency — workload, duration and resolution', size: 13, color: '#8A94A6' }],
  ], { bg: '#FFFFFF' }));
  v.push(slicer(1624, 16, 256, 80, 200, columnField('ClaimType_Dim', 'Claim_Type_Name'), 'Claim Type', 'Dropdown'));
  const rail = [
    [M.perAdj, 'Claims / Adjuster'], [M.dur, 'Avg Duration (days)'],
    [M.closedRate, 'Resolution Rate'], [M.openRate, 'Backlog Rate'],
  ];
  let cy = 120; const ch = 206; const gap = 16;
  rail.forEach((r, i) => {
    v.push(card(40, cy, 300, ch, 1000 + i, FACT, [r[0]], r[1]));
    v.push(sparkline(54, cy + ch - 102, 272, 90, 1300 + i, measureField(FACT, r[0])));
    cy += ch + gap;
  });
  // hero: claims by adjuster (bar)
  v.push(bar(372, 120, 736, 528, 1100,
    columnField('Adjuster_Dim', 'Adjuster_ID'), [measureField(FACT, M.count)],
    { sort: 'Descending', dataLabels: true, hideLegend: true, title: 'Claim Count by Adjuster' }));
  // side: avg duration by claim type (bar)
  v.push(bar(1132, 120, 748, 528, 1110,
    columnField('ClaimType_Dim', 'Claim_Type_Name'), [measureField(FACT, M.dur)],
    { sort: 'Descending', dataLabels: true, hideLegend: true, title: 'Average Claim Duration by Claim Type' }));
  // lower: per-adjuster scorecard table
  v.push(table(372, 664, 1508, 326, 1120, [
    columnField('Adjuster_Dim', 'Adjuster_ID'),
    measureField(FACT, M.count),
    measureField(FACT, M.open),
    measureField(FACT, M.closedRate),
    measureField(FACT, M.dur),
    measureField(FACT, M.total),
  ], 'Adjuster Scorecard'));
  // footer writeup bar
  v.push(banner(0, 1000, 1920, 80, 60, [
    [{ text: 'About this page: ', size: 13, bold: true, color: '#1E293B' },
     { text: 'Adjuster & Operations measures claim-handling efficiency — workload per adjuster, average resolution time and the open-versus-closed resolution rates. The charts rank claim volume by adjuster and average duration by claim type, with a per-adjuster scorecard below. Filter by Claim Type to focus on a specific line.', size: 13, color: '#5C6B7A' }],
  ], { bg: '#EEF1F6', padTop: 14, padBottom: 12 }));
  return writePage('adjuster_ops_p3', 'Adjuster & Operations', 2, v);
}

// =================== THEME ===================
function writeTheme() {
  const guid = hex(4);
  const fname = `Claims360Modern-${guid}.json`;
  // remove any prior theme files to avoid orphans
  if (fs.existsSync(RR)) {
    fs.readdirSync(RR).filter((f) => /^Claims360Modern-.*\.json$/.test(f))
      .forEach((f) => fs.rmSync(path.join(RR, f), { force: true }));
  }
  const theme = {
    name: fname,
    dataColors: ['#4F7CF4', '#7C6FE8', '#2BB7C4', '#F5923E', '#22B07D', '#F1556C', '#8AB0F5', '#A6AEC0'],
    good: '#22B07D', neutral: '#F5923E', bad: '#F1556C',
    background: '#FFFFFF', foreground: '#1E293B', tableAccent: '#4F7CF4',
    textClasses: {
      title: { fontFace: 'Segoe UI Semibold', fontSize: 14, color: '#1E293B' },
      header: { fontFace: 'Segoe UI Semibold', fontSize: 12, color: '#334155' },
      label: { fontFace: 'Segoe UI', fontSize: 10, color: '#8A94A6' },
      callout: { fontFace: 'Segoe UI Semibold', fontSize: 30, color: '#1E293B' },
    },
    visualStyles: {
      '*': {
        '*': {
          background: [{ show: true, color: { solid: { color: '#FFFFFF' } }, transparency: 0 }],
          border: [{ show: true, color: { solid: { color: '#ECEEF2' } }, radius: 12 }],
          dropShadow: [{ show: true, color: { solid: { color: '#1E293B' } }, position: 'Outer', preset: 'Custom', shadowSpread: 2, shadowBlur: 10, transparency: 92, angle: 90, shadowDistance: 2 }],
          '*': [{ fontFamily: "'Segoe UI', wf_segoe-ui_normal, helvetica, arial, sans-serif" }],
          title: [{ show: false }],
        },
      },
      cardVisual: {
        '*': {
          value: [{ fontSize: 30, fontFamily: 'Segoe UI Semibold', fontColor: { solid: { color: '#1E293B' } } }],
          label: [{ fontSize: 10, fontColor: { solid: { color: '#8A94A6' } } }],
          accentBar: [{ show: true, color: { solid: { color: '#4F7CF4' } }, position: 'Left', width: 4 }],
        },
      },
      page: { '*': { background: [{ color: { solid: { color: '#F7F8FA' } }, transparency: 0 }] } },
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
function run() {
  // wipe all existing page directories for a clean rebuild
  if (fs.existsSync(PAGES)) {
    fs.readdirSync(PAGES, { withFileTypes: true })
      .filter((d) => d.isDirectory())
      .forEach((d) => fs.rmSync(path.join(PAGES, d.name), { recursive: true, force: true }));
  }

  const p1 = page1();
  const p2 = page2();
  const p3 = page3();

  writeJson(path.join(PAGES, 'pages.json'), {
    $schema: 'https://developer.microsoft.com/json-schemas/fabric/item/report/definition/pagesMetadata/1.1.0/schema.json',
    pageOrder: [p1, p2, p3],
    activePageName: p1,
  });

  const themeFile = writeTheme();
  registerTheme(themeFile);
  console.log('Generated pages:', p1, p2, p3);
  console.log('Theme:', themeFile);
}

run();
