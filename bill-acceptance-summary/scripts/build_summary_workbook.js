const fs = require('fs');
const path = require('path');

const root = process.argv[2];
if (!root) {
  throw new Error('Usage: node build_summary_workbook.js <extracted-xlsx-dir>');
}

function read(rel) {
  return fs.readFileSync(path.join(root, rel), 'utf8');
}

function write(rel, text) {
  fs.mkdirSync(path.dirname(path.join(root, rel)), { recursive: true });
  fs.writeFileSync(path.join(root, rel), text, 'utf8');
}

function xmlDecode(value) {
  return String(value || '')
    .replace(/&lt;/g, '<')
    .replace(/&gt;/g, '>')
    .replace(/&amp;/g, '&')
    .replace(/&quot;/g, '"')
    .replace(/&apos;/g, "'");
}

function esc(value) {
  return String(value ?? '')
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;');
}

function colToIdx(col) {
  let n = 0;
  for (const ch of col) n = n * 26 + (ch.charCodeAt(0) - 64);
  return n - 1;
}

function colName(index) {
  let n = index + 1;
  let out = '';
  while (n) {
    const m = (n - 1) % 26;
    out = String.fromCharCode(65 + m) + out;
    n = Math.floor((n - 1) / 26);
  }
  return out;
}

function sheetNameLiteral(name) {
  return `'${name.replace(/'/g, "''")}'`;
}

function excelDateSerial(yyyyMmDd) {
  const [year, month, day] = yyyyMmDd.split('-').map(Number);
  const utc = Date.UTC(year, month - 1, day);
  const epoch = Date.UTC(1899, 11, 30);
  return Math.round((utc - epoch) / 86400000);
}

function nextRid(relsXml) {
  const nums = [...relsXml.matchAll(/Id="rId(\d+)"/g)].map((m) => Number(m[1]));
  return `rId${Math.max(0, ...nums) + 1}`;
}

function nextSheetId(workbookXml) {
  const nums = [...workbookXml.matchAll(/sheetId="(\d+)"/g)].map((m) => Number(m[1]));
  return Math.max(0, ...nums) + 1;
}

const sharedPath = path.join(root, 'xl/sharedStrings.xml');
let shared = [];
if (fs.existsSync(sharedPath)) {
  const sharedXml = read('xl/sharedStrings.xml');
  shared = [...sharedXml.matchAll(/<si>([\s\S]*?)<\/si>/g)].map((m) =>
    xmlDecode([...m[1].matchAll(/<t[^>]*>([\s\S]*?)<\/t>/g)].map((x) => x[1]).join('')),
  );
}

const sourceSheetXml = read('xl/worksheets/sheet1.xml');
const rows = [];
for (const rowMatch of sourceSheetXml.matchAll(/<row[^>]*r="(\d+)"[^>]*>([\s\S]*?)<\/row>/g)) {
  const cells = [];
  for (const cellMatch of rowMatch[2].matchAll(/<c[^>]*r="([A-Z]+)\d+"([^>]*)>([\s\S]*?)<\/c>/g)) {
    const attrs = cellMatch[2];
    const inner = cellMatch[3];
    const type = (attrs.match(/t="([^"]+)"/) || [])[1];
    const value = (inner.match(/<v>([\s\S]*?)<\/v>/) || [])[1];
    let decoded = '';
    if (value != null) decoded = type === 's' ? shared[Number(value)] || '' : xmlDecode(value);
    cells[colToIdx(cellMatch[1])] = decoded;
  }
  rows.push(cells);
}

const idx = {
  amount: 6,
  issue: 7,
  maturity: 8,
  issuer: 9,
  bank: 14,
};

const defaultYear = 2026;
const defaultCutoff = '2026-04-30';
const groups = new Map();
function parseAmount(value) {
  const amount = Number(String(value || '').replace(/,/g, ''));
  return Number.isFinite(amount) ? amount : 0;
}

for (const row of rows.slice(1)) {
  const issuer = String(row[idx.issuer] || '').trim();
  const bank = String(row[idx.bank] || '').trim();
  if (!issuer || !bank) continue;
  const key = `${issuer}\u0001${bank}`;
  if (!groups.has(key)) groups.set(key, { issuer, bank, outstanding: 0, currentYear: 0 });
  const group = groups.get(key);
  const amount = parseAmount(row[idx.amount]);
  const issueDate = String(row[idx.issue] || '').slice(0, 10);
  const maturityDate = String(row[idx.maturity] || '').slice(0, 10);
  if (maturityDate > defaultCutoff) group.outstanding += amount;
  if (issueDate.slice(0, 4) === String(defaultYear)) group.currentYear += amount;
}

const data = [...groups.values()].sort(
  (a, b) => a.issuer.localeCompare(b.issuer, 'zh-Hans-CN') || a.bank.localeCompare(b.bank, 'zh-Hans-CN'),
);

let headerStyle = 0;
let yellowStyle = 0;
let yellowDateStyle = 0;
let styles = read('xl/styles.xml');
const cellXfsMatch = styles.match(/<cellXfs count="(\d+)">([\s\S]*?)<\/cellXfs>/);
const fillsMatch = styles.match(/<fills count="(\d+)">([\s\S]*?)<\/fills>/);
if (cellXfsMatch && fillsMatch) {
  const fillCount = Number(fillsMatch[1]);
  const xfCount = Number(cellXfsMatch[1]);
  headerStyle = xfCount;
  yellowStyle = xfCount + 1;
  yellowDateStyle = xfCount + 2;
  const yellowFill = '<fill><patternFill patternType="solid"><fgColor rgb="FFFFFF00"/><bgColor indexed="64"/></patternFill></fill>';
  styles = styles.replace(
    /<fills count="\d+">([\s\S]*?)<\/fills>/,
    `<fills count="${fillCount + 1}">$1${yellowFill}</fills>`,
  );
  const headerXf = `<xf numFmtId="0" fontId="0" fillId="${fillCount}" borderId="0" xfId="0" applyFill="1"/>`;
  const yellowXf = `<xf numFmtId="0" fontId="0" fillId="${fillCount}" borderId="0" xfId="0" applyFill="1"/>`;
  const yellowDateXf = `<xf numFmtId="14" fontId="0" fillId="${fillCount}" borderId="0" xfId="0" applyNumberFormat="1" applyFill="1"/>`;
  styles = styles.replace(
    /<cellXfs count="\d+">([\s\S]*?)<\/cellXfs>/,
    `<cellXfs count="${xfCount + 3}">$1${headerXf}${yellowXf}${yellowDateXf}</cellXfs>`,
  );
  write('xl/styles.xml', styles);
}

const sourceSheetName = 'Sheet1';
const source = sheetNameLiteral(sourceSheetName);
const lastSourceRow = rows.length;
const amountRange = `${source}!$G$2:$G$${lastSourceRow}`;
const issueRange = `${source}!$H$2:$H$${lastSourceRow}`;
const maturityRange = `${source}!$I$2:$I$${lastSourceRow}`;
const issuerRange = `${source}!$J$2:$J$${lastSourceRow}`;
const bankRange = `${source}!$O$2:$O$${lastSourceRow}`;
const summaryRows = [
  ['\u51fa\u7968\u4eba\u5168\u79f0', '\u627f\u5151\u4eba\u94f6\u884c', '\u5b58\u7eed\u91d1\u989d', '\u672c\u5e74\u5f00\u7968\u91d1\u989d', '\u5224\u65ad\u6761\u4ef6'],
];

let sheetData = '';
let issuerTopRow = 2;
for (let r = 0; r <= data.length; r++) {
  const excelRow = r + 1;
  sheetData += `<row r="${excelRow}">`;
  if (r === 0) {
    for (let c = 0; c < summaryRows[0].length; c++) {
      const ref = `${colName(c)}${excelRow}`;
      sheetData += `<c r="${ref}" s="${headerStyle}" t="inlineStr"><is><t>${esc(summaryRows[0][c])}</t></is></c>`;
    }
  } else {
    const item = data[r - 1];
    const prev = data[r - 2];
    if (!prev || prev.issuer !== item.issuer) issuerTopRow = excelRow;
    const issuerRef = `$A${issuerTopRow}`;
    const outstandingFormula = `SUMPRODUCT((${issuerRange}=${issuerRef})*(${bankRange}=$B${excelRow})*(--(${maturityRange})&gt;$E$3)*${amountRange})`;
    const currentYearFormula = `SUMPRODUCT((${issuerRange}=${issuerRef})*(${bankRange}=$B${excelRow})*(YEAR(--(${issueRange}))=$E$2)*${amountRange})`;
    sheetData += `<c r="A${excelRow}" t="inlineStr"><is><t>${esc(item.issuer)}</t></is></c>`;
    sheetData += `<c r="B${excelRow}" t="inlineStr"><is><t>${esc(item.bank)}</t></is></c>`;
    sheetData += `<c r="C${excelRow}"><f>${outstandingFormula}</f><v>${Number(item.outstanding.toFixed(2))}</v></c>`;
    sheetData += `<c r="D${excelRow}"><f>${currentYearFormula}</f><v>${Number(item.currentYear.toFixed(2))}</v></c>`;
    if (r === 1) sheetData += `<c r="E${excelRow}" s="${yellowStyle}"><v>${defaultYear}</v></c>`;
    else if (r === 2) sheetData += `<c r="E${excelRow}" s="${yellowDateStyle}"><v>${excelDateSerial(defaultCutoff)}</v></c>`;
    else if (r === 3) sheetData += `<c r="E${excelRow}" s="${yellowStyle}" t="inlineStr"><is><t>${esc('\u4e0a\u65b9\u4e24\u683c\u5206\u522b\u4e3a\u672c\u5e74\u5f00\u7968\u5e74\u4efd\u548c\u5b58\u7eed\u5224\u65ad\u65e5')}</t></is></c>`;
  }
  sheetData += '</row>';
}

const mergeRefs = [];
let start = 2;
for (let i = 1; i <= data.length; i++) {
  const current = data[i - 1];
  const next = data[i];
  if (!next || next.issuer !== current.issuer) {
    const end = i + 1;
    if (end > start) mergeRefs.push(`A${start}:A${end}`);
    start = end + 1;
  }
}

const mergeXml = mergeRefs.length
  ? `<mergeCells count="${mergeRefs.length}">${mergeRefs.map((ref) => `<mergeCell ref="${ref}"/>`).join('')}</mergeCells>`
  : '';

const sheet2 = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <dimension ref="A1:E${data.length + 1}"/>
  <sheetViews><sheetView workbookViewId="0"><pane ySplit="1" topLeftCell="A2" activePane="bottomLeft" state="frozen"/></sheetView></sheetViews>
  <sheetFormatPr defaultRowHeight="15"/>
  <cols>
    <col min="1" max="1" width="36" customWidth="1"/>
    <col min="2" max="2" width="24" customWidth="1"/>
    <col min="3" max="4" width="18" customWidth="1"/>
    <col min="5" max="5" width="54" customWidth="1"/>
  </cols>
  <sheetData>${sheetData}</sheetData>
  <autoFilter ref="A1:E${data.length + 1}"/>
  ${mergeXml}
  <pageMargins left="0.7" right="0.7" top="0.75" bottom="0.75" header="0.3" footer="0.3"/>
</worksheet>`;

write('xl/worksheets/sheet2.xml', sheet2);

let workbookXml = read('xl/workbook.xml');
workbookXml = workbookXml.replace(/<sheet name="[^"]+" sheetId="1" r:id="rId1"\/>/, '<sheet name="Sheet1" sheetId="1" r:id="rId1"/>');
workbookXml = workbookXml.replace(/<sheet name="[^"]*" sheetId="[^"]*" r:id="[^"]*"\/>\s*(?=<\/sheets>)/g, (m) =>
  m.includes('r:id="rId1"') ? m : '',
);

let relsXml = read('xl/_rels/workbook.xml.rels');
relsXml = relsXml.replace(/<Relationship[^>]+Target="worksheets\/sheet2\.xml"\/>/g, '');
const rid = nextRid(relsXml);
const sheetId = nextSheetId(workbookXml);
workbookXml = workbookXml.replace('</sheets>', `<sheet name="\u6c47\u603b" sheetId="${sheetId}" r:id="${rid}"/></sheets>`);
workbookXml = workbookXml.replace(/<calcPr[^>]*\/>/g, '');
workbookXml = workbookXml.replace('</workbook>', '<calcPr calcMode="auto" fullCalcOnLoad="1" forceFullCalc="1"/></workbook>');
relsXml = relsXml.replace(
  '</Relationships>',
  `<Relationship Id="${rid}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet2.xml"/></Relationships>`,
);
write('xl/workbook.xml', workbookXml);
write('xl/_rels/workbook.xml.rels', relsXml);

let contentTypes = read('[Content_Types].xml');
contentTypes = contentTypes.replace(/<Override PartName="\/xl\/worksheets\/sheet2\.xml"[^>]*\/>/g, '');
contentTypes = contentTypes.replace(
  '</Types>',
  '<Override PartName="/xl/worksheets/sheet2.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/></Types>',
);
write('[Content_Types].xml', contentTypes);

let workbookRels = read('_rels/.rels');
if (!workbookRels.includes('officeDocument')) {
  throw new Error('Invalid workbook relationships.');
}

console.log(JSON.stringify({ groups: data.length, mergeCount: mergeRefs.length, outputSheet: 'sheet2.xml' }, null, 2));
