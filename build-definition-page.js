// PBIR generator: adds a "Definitions" page to exec_insights.Report.
// A modern, light-themed data dictionary that documents every measure behind the
// tiles on each report page: which measures each page uses (Zone A) and the full
// description + DAX calculation for every measure (Zone B "Measure Library").
// Pure textbox / shape layout (no data binding) so the shared white-card theme
// can't interfere. DAX text is sourced live from the autoclaims_sm model.
// Run from C:\code\report_test:  node build-definition-page.js
const fs = require('fs');
const path = require('path');
const crypto = require('crypto');

const ROOT = path.join(__dirname, 'exec_insights.Report');
const DEF = path.join(ROOT, 'definition');
const PAGES = path.join(DEF, 'pages');
const PAGE_ID = 'definitions';
const PAGE_DIR = path.join(PAGES, PAGE_ID);
const VIS_DIR = path.join(PAGE_DIR, 'visuals');

const VC_SCHEMA = 'https://developer.microsoft.com/json-schemas/fabric/item/report/definition/visualContainer/2.10.0/schema.json';
const PAGE_SCHEMA = 'https://developer.microsoft.com/json-schemas/fabric/item/report/definition/page/2.1.0/schema.json';

const hex = (n) => crypto.randomBytes(n).toString('hex');
const writeJson = (p, o) => { fs.mkdirSync(path.dirname(p), { recursive: true }); fs.writeFileSync(p, JSON.stringify(o, null, 2)); };

// ---- light "documentation" palette ----
const C = {
  pageBg: '#F4F6FA',
  panelBg: '#FFFFFF', panelBorder: '#E2E8F0',
  daxBg: '#F1F5F9', daxBorder: '#DDE5EE', daxText: '#0B2545',
  pillBg: '#EEF2F7', pillText: '#475569',
  title: '#0F1B2D', body: '#1E293B', muted: '#5B6678', dim: '#94A3B8',
  headBar: '#0F1B2D',
  divider: '#EDF1F6',
  FONT: "'Segoe UI', wf_segoe-ui_normal, helvetica, arial, sans-serif",
  FONT_SB: "'Segoe UI Semibold', wf_segoe-ui_semibold, helvetica, arial, sans-serif",
  MONO: "'Cascadia Code', 'Consolas', 'Courier New', monospace",
};

const lit = (v) => ({ expr: { Literal: { Value: v } } });

const VISUALS = [];
const add = (v) => { VISUALS.push(v); return v; };
const base = (x, y, w, h, z) => ({ $schema: VC_SCHEMA, name: hex(10), position: { x, y, z, height: h, width: w, tabOrder: z } });

// Text box (one paragraph, multiple coloured runs). Optional bg / border / mono.
function tb(x, y, w, h, z, runs, opts = {}) {
  const paras = [{
    textRuns: runs.map((r) => ({
      value: r.text,
      textStyle: {
        fontSize: `${r.size || 12}px`,
        fontWeight: r.bold ? 'bold' : 'normal',
        color: r.color || C.body,
        fontStyle: r.italic ? 'italic' : 'normal',
        fontFamily: r.mono ? C.MONO : (r.semibold ? C.FONT_SB : C.FONT),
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

// =================== content ===================
// Per-page measure usage (distinct, in display order).
const PAGE_SECTIONS = [
  { name: 'Executive Overview', accent: '#2563EB', lines: [
    'Total Claim Amount', 'Claim Count', 'Open Claim Count',
    'Open Claim Rate', 'Coverage Utilization %', 'Average Claim Amount',
  ] },
  { name: 'Spend Drivers', accent: '#7C3AED', lines: [
    'Total Claim Amount', 'Average Claim Amount', 'Claim Count', 'Coverage Utilization %',
  ] },
  { name: 'Backlog & Attention', accent: '#DB2777', lines: [
    'Open Claim Count', 'Open Claim Rate', 'Average Open Claim Amount', 'Total Claim Amount',
  ] },
  { name: 'Severity & Efficiency', accent: '#EA580C', lines: [
    'Average Claim Amount', 'Average Open Claim Amount', 'Average Closed Claim Amount',
    'Closed Claim Rate', 'Open Claim Rate',
  ] },
  { name: 'Claim Insights', accent: '#0D9488', lines: [
    'Requests \u2014 Claim Count', 'Success \u2014 Closed Claim Rate',
    'Response \u2014 Avg Days Open', 'Error \u2014 Open Claim Rate',
    '(Collision = A \u00B7 Glass Damage = B)',
  ] },
];

// Distinct measures with exact DAX (from autoclaims_sm) + format + plain-English use.
const MEASURES = [
  { n: 'Claim Count', f: '0', d: 'Total number of auto claims.', x: "COUNTROWS('Claims')" },
  { n: 'Total Claim Amount', f: '#,0.00', d: 'Total claim amount across all claims.', x: "SUM('Claims'[Claim Amount])" },
  { n: 'Average Claim Amount', f: '#,0.00', d: 'Average claim amount across all claims.', x: 'DIVIDE([Total Claim Amount], [Claim Count])' },
  { n: 'Open Claim Count', f: '0', d: 'Claims with status Open.', x: "CALCULATE(COUNTROWS('Claims'), 'Claims'[Claim Status] = \"Open\")" },
  { n: 'Closed Claim Count', f: '0', d: 'Claims with status Closed.', x: "CALCULATE(COUNTROWS('Claims'), 'Claims'[Claim Status] = \"Closed\")" },
  { n: 'Open Claim Rate', f: '0.00%', d: 'Share of claims currently open.', x: 'DIVIDE([Open Claim Count], [Claim Count])' },
  { n: 'Closed Claim Rate', f: '0.00%', d: 'Share of claims currently closed.', x: 'DIVIDE([Closed Claim Count], [Claim Count])' },
  { n: 'Average Open Claim Amount', f: '#,0.00', d: 'Average amount of open claims only.', x: "DIVIDE(CALCULATE([Total Claim Amount], 'Claims'[Claim Status] = \"Open\"), [Open Claim Count])" },
  { n: 'Average Closed Claim Amount', f: '#,0.00', d: 'Average amount of closed claims only.', x: "DIVIDE(CALCULATE([Total Claim Amount], 'Claims'[Claim Status] = \"Closed\"), [Closed Claim Count])" },
  { n: 'Backlog Count', f: '#,0', d: 'Claims not yet closed (Open + Under Review) \u2014 the WIP backlog.', x: "CALCULATE(COUNTROWS('Claims'), 'Claims'[Claim Status] <> \"Closed\")" },
  { n: 'Avg Days Open', f: '#,0', d: 'Average age in days of unclosed claims.', x: "AVERAGEX(FILTER('Claims', 'Claims'[Claim Status] <> \"Closed\"), DATEDIFF('Claims'[Claim Date], TODAY(), DAY))" },
  { n: 'Coverage Limit', f: '#,0', d: 'Total policy coverage limit in the current filter context.', x: "SUM('Policy'[Coverage Limit])" },
  { n: 'Coverage Utilization %', f: '0.00%', d: 'Claim amount as a share of coverage limit (>100% = over limit).', x: 'DIVIDE([Total Claim Amount], [Coverage Limit])' },
  { n: 'Claim Insights (CI \u2026)', f: 'A / B', d: 'Collision (A) vs Glass Damage (B) variants used on the Claim Insights page.', x: "CALCULATE([base measure], ALL('Claim Type'), 'Claim Type'[Claim Type Name] = \"Collision\" / \"Glass Damage\")" },
];

// =================== build the page ===================
const M = 24;          // page margin
const RIGHT = 1920 - M; // 1896

// ---- header band ----
rect(M, 20, 1872, 70, 10, C.headBar, null, 12);
rect(M + 20, 36, 38, 38, 20, '#2563EB', null, 9);
tb(M + 26, 42, 30, 28, 30, [{ text: '\uD83D\uDCD8', size: 17 }], { align: 'center' });
tb(M + 74, 28, 1100, 30, 30, [{ text: 'Measure Definitions & Calculations', size: 21, bold: true, semibold: true, color: '#FFFFFF' }]);
tb(M + 74, 60, 1200, 20, 30, [{ text: "Every measure behind the tiles on each report page \u2014 what it shows and how it's calculated.", size: 12, color: '#A9B4C6' }]);
rect(RIGHT - 296, 36, 296, 38, 20, '#1B2A40', '#2C3D58', 9);
tb(RIGHT - 280, 45, 280, 20, 30, [{ text: '\u25C8  Model: autoclaims_sm  \u00B7  Direct Lake', size: 11, color: '#A9B4C6' }]);

// ---- Zone A : measures used on each report page ----
tb(M, 104, 1000, 22, 30, [{ text: 'Measures used on each report page', size: 14, bold: true, semibold: true, color: C.title }]);

const PW = 360, PGAP = 18, PY = 132, PH = 232;
PAGE_SECTIONS.forEach((sec, i) => {
  const px = M + i * (PW + PGAP);
  rect(px, PY, PW, PH, 10, C.panelBg, C.panelBorder, 12);
  rect(px, PY, 6, PH, 15, sec.accent, null, 0);          // accent spine
  rect(px + 18, PY + 18, 12, 12, 20, sec.accent, null, 3); // badge dot
  tb(px + 38, PY + 14, PW - 54, 22, 30, [{ text: sec.name, size: 13, bold: true, semibold: true, color: C.title }]);
  tb(px + 18, PY + 42, PW - 36, 16, 30, [{ text: `${sec.lines.length} item${sec.lines.length > 1 ? 's' : ''}`, size: 10, color: C.dim }]);
  rect(px + 18, PY + 64, PW - 36, 1, 14, C.divider, null, 0);
  let ly = PY + 74;
  sec.lines.forEach((t) => {
    tb(px + 18, ly, PW - 36, 22, 30, [
      { text: '\u2022  ', size: 12, color: sec.accent },
      { text: t, size: 11, color: C.body },
    ]);
    ly += 25;
  });
});

// ---- Zone B : measure library (definitions & DAX) ----
tb(M, 376, 1000, 22, 30, [{ text: 'Measure library \u2014 definitions & DAX', size: 14, bold: true, semibold: true, color: C.title }]);

const CW = 612, CGAP = 18, CX = [M, M + CW + CGAP, M + 2 * (CW + CGAP)];
const CY0 = 402, CH = 122, CVGAP = 12;
MEASURES.forEach((m, i) => {
  const col = i % 3, row = Math.floor(i / 3);
  const x = CX[col], y = CY0 + row * (CH + CVGAP);
  rect(x, y, CW, CH, 10, C.panelBg, C.panelBorder, 12);
  // name + format pill
  tb(x + 16, y + 12, CW - 170, 22, 30, [{ text: m.n, size: 13, bold: true, semibold: true, color: C.title }]);
  const pillW = 130;
  rect(x + CW - 16 - pillW, y + 12, pillW, 22, 20, C.pillBg, null, 6);
  tb(x + CW - 16 - pillW, y + 15, pillW, 16, 30, [{ text: m.f, size: 10, mono: true, color: C.pillText }], { align: 'center' });
  // description
  tb(x + 16, y + 38, CW - 32, 18, 30, [{ text: m.d, size: 10, color: C.muted }]);
  // DAX block
  rect(x + 16, y + 60, CW - 32, 48, 15, C.daxBg, C.daxBorder, 6);
  tb(x + 26, y + 66, CW - 52, 38, 30, [{ text: m.x, size: 10, mono: true, color: C.daxText }]);
});

// =================== write files ===================
if (fs.existsSync(PAGE_DIR)) fs.rmSync(PAGE_DIR, { recursive: true, force: true });
VISUALS.forEach((v) => writeJson(path.join(VIS_DIR, v.name, 'visual.json'), v));

writeJson(path.join(PAGE_DIR, 'page.json'), {
  $schema: PAGE_SCHEMA,
  name: PAGE_ID,
  displayName: 'Definitions',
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
