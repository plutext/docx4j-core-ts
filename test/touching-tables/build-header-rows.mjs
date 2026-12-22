// CR-038 section 7.14's Office JS round, core-ts-header-rows: what Word's Table.headerRowCount and TableRow.isHeader read, and
// what setting headerRowCount writes, for section 7.10's second side finding: phase 0b read headerRowCount 1 on every table
// it met, none of them holding a w:tblHeader, each with its tblLook's firstRow on. Through the portfolio's Word bridge (the
// `check` verb, `formats: ["docx"]`), as phase 0b's round (build-0b.mjs) was. Jason, 2026-12-22: "Section 7.10's three
// findings: fix 1 and 3, run the round for 2".
//
//   node test/touching-tables/build-header-rows.mjs <an empty directory>
//
// writes the templates (the same bytes on every build) and the staging set: core-ts-header-rows/<job>/ (job.json,
// check.html, check-script.js and the job's input), with the order and sha256 files.
//
// Each template holds one table of 4 rows and 2 columns, no style, between two paragraphs. What varies:
// - the tblLook's firstRow: on or off, in both forms (attributes and w:val), in w:val alone, in the attributes alone, or no
//   tblLook at all;
// - which rows carry w:tblHeader: none, the first, the first two, or the second alone.
// th11 also measures section 7.10's first finding where it was open: a table naming no style in a package whose default
// table style is a custom one. Every job reads `style` and `styleBuiltIn` too.
// The three writes set headerRowCount, and read the rows' w:tblHeader and the table's tblLook after it.
import { writeFileSync, mkdirSync, existsSync, readdirSync } from 'node:fs';
import { dirname, join } from 'node:path';
import { fileURLToPath } from 'node:url';
import { createHash } from 'node:crypto';
import { unzipSync, zipSync, strToU8, strFromU8 } from 'fflate';
import { WordprocessingMLPackage } from '../../dist/index.mjs';

const SET = 'core-ts-header-rows';
// fflate writes the zip's local time fields, so the time is given in local fields and the bytes are the same in any zone
const MTIME = new Date(2026, 11, 22, 13);

// ------------------------------------------------------------------ the templates

const XML = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>';
const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const BORDERS = '<w:tblBorders>' + ['top', 'left', 'bottom', 'right', 'insideH', 'insideV']
  .map((e) => `<w:${e} w:val="single" w:sz="4" w:space="0" w:color="auto"/>`).join('') + '</w:tblBorders>';
/** The tblLook forms: firstRow on or off, in both forms, w:val alone, the attributes alone; `none` writes no tblLook. */
const LOOKS = {
  on: '<w:tblLook w:val="04A0" w:firstRow="1" w:lastRow="0" w:firstColumn="1" w:lastColumn="0" w:noHBand="0" w:noVBand="1"/>',
  off: '<w:tblLook w:val="0480" w:firstRow="0" w:lastRow="0" w:firstColumn="1" w:lastColumn="0" w:noHBand="0" w:noVBand="1"/>',
  'val-on': '<w:tblLook w:val="04A0"/>',
  'val-off': '<w:tblLook w:val="0480"/>',
  'attrs-on': '<w:tblLook w:firstRow="1" w:lastRow="0" w:firstColumn="1" w:lastColumn="0" w:noHBand="0" w:noVBand="1"/>',
  none: '',
};
const run = (text) => `<w:r><w:t xml:space="preserve">${text}</w:t></w:r>`;
const para = (text) => `<w:p>${run(text)}</w:p>`;
const GRID = '<w:gridCol w:w="4513"/><w:gridCol w:w="4513"/>';
const cell = (text) => `<w:tc><w:tcPr><w:tcW w:w="4513" w:type="dxa"/></w:tcPr>${para(text)}</w:tc>`;
const HEADER = '<w:trPr><w:tblHeader/></w:trPr>';
/** A table of 4 rows, 2 columns, 9026 twips fixed, single borders, no style; `headers` the rows (from 1) with w:tblHeader. */
const table = (look, headers) => `<w:tbl><w:tblPr><w:tblW w:w="9026" w:type="dxa"/>${BORDERS}<w:tblLayout w:type="fixed"/>${LOOKS[look]}</w:tblPr>`
  + `<w:tblGrid>${GRID}</w:tblGrid>`
  + [1, 2, 3, 4].map((r) => `<w:tr>${headers.includes(r) ? HEADER : ''}${cell(`R${r}C1`)}${cell(`R${r}C2`)}</w:tr>`).join('') + '</w:tbl>';
const PG = '<w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="708" w:footer="708" w:gutter="0"/>';
const documentOf = (name, blocks) => `${XML}<w:document xmlns:w="${W}"><w:body>${para(name)}${blocks}${para('after')}<w:sectPr>${PG}</w:sectPr></w:body></w:document>`;

/** th11's styles: a custom table style the default, TableNormal no longer. */
const CUSTOM_DEFAULT = '<w:style w:type="table" w:default="1" w:styleId="HrDefault"><w:name w:val="Hr Default"/><w:basedOn w:val="TableNormal"/>'
  + `<w:tblPr>${BORDERS}</w:tblPr></w:style>`;

/** Each template: [its tblLook, the rows with w:tblHeader, whether a custom table style is the default]. */
const TEMPLATES = {
  'th-on.docx': ['on', [], false],
  'th-off.docx': ['off', [], false],
  'th-on-h12.docx': ['on', [1, 2], false],
  'th-off-h12.docx': ['off', [1, 2], false],
  'th-off-h1.docx': ['off', [1], false],
  'th-on-h2.docx': ['on', [2], false],
  'th-none.docx': ['none', [], false],
  'th-val-on.docx': ['val-on', [], false],
  'th-val-off.docx': ['val-off', [], false],
  'th-attrs-on.docx': ['attrs-on', [], false],
  'th-on-custom-default.docx': ['on', [], true],
};

let base;
/** A template's bytes: createPackage()'s parts, its main part the table, its styles part changed for th11. */
export async function templateOf(name) {
  const [look, headers, customDefault] = TEMPLATES[name];
  base ??= unzipSync(await (await WordprocessingMLPackage.createPackage()).save());
  const files = { ...base, 'word/document.xml': strToU8(documentOf(name, table(look, headers))) };
  if (customDefault) {
    const styles = strFromU8(base['word/styles.xml']);
    const tableNormal = '<w:style w:type="table" w:default="1" w:styleId="TableNormal">';
    if (!styles.includes(tableNormal)) throw new Error('createPackage\'s styles part has changed');
    files['word/styles.xml'] = strToU8(styles.replace(tableNormal, '<w:style w:type="table" w:styleId="TableNormal">').replace('</w:styles>', `${CUSTOM_DEFAULT}</w:styles>`));
  }
  return zipSync(files, { mtime: MTIME });
}

// ------------------------------------------------------------------ the jobs

/** [name, about, input, op]. */
export const JOBS = [
  ['th01-on', 'tblLook firstRow on (both forms), no w:tblHeader', 'th-on.docx', null],
  ['th02-off', 'tblLook firstRow off (both forms), no w:tblHeader', 'th-off.docx', null],
  ['th03-on-h12', 'firstRow on, w:tblHeader on rows 1 and 2', 'th-on-h12.docx', null],
  ['th04-off-h12', 'firstRow off, w:tblHeader on rows 1 and 2', 'th-off-h12.docx', null],
  ['th05-off-h1', 'firstRow off, w:tblHeader on row 1', 'th-off-h1.docx', null],
  ['th06-on-h2', 'firstRow on, w:tblHeader on row 2 alone', 'th-on-h2.docx', null],
  ['th07-none', 'no tblLook, no w:tblHeader', 'th-none.docx', null],
  ['th08-val-on', 'tblLook w:val 04A0 alone, no w:tblHeader', 'th-val-on.docx', null],
  ['th09-val-off', 'tblLook w:val 0480 alone, no w:tblHeader', 'th-val-off.docx', null],
  ['th10-attrs-on', 'tblLook attributes alone, firstRow on, no w:tblHeader', 'th-attrs-on.docx', null],
  ['th11-custom-default', 'firstRow on, no w:tblHeader, no w:tblStyle, a custom table style the package\'s default', 'th-on-custom-default.docx', null],
  ['th12-on-set-0', 'firstRow on, no w:tblHeader: headerRowCount = 0', 'th-on.docx', 'set-0'],
  ['th13-off-set-2', 'firstRow off, no w:tblHeader: headerRowCount = 2', 'th-off.docx', 'set-2'],
  ['th14-on-set-2', 'firstRow on, no w:tblHeader: headerRowCount = 2', 'th-on.docx', 'set-2'],
];

const CHECK_HTML = '<button id="run">Run the check</button>\n<p>Copy this back:</p>\n'
  + '<textarea id="out" rows="30" style="width: 100%; font-family: monospace;"></textarea>\n';

const COMMON = String.raw`
const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const PKG = 'http://schemas.microsoft.com/office/2006/xmlPackage';
const err = (e) => ({ name: e && e.name, code: e && e.code, message: String((e && e.message) || e),
  debugInfo: e && e.debugInfo ? { code: e.debugInfo.code, message: e.debugInfo.message, errorLocation: e.debugInfo.errorLocation } : undefined });

// One property read in a sync of its own, so that one refusal doesn't hide the rest.
async function read(context, object, property) {
  try { object.load(property); await context.sync(); return { value: object[property] }; } catch (e) { return { error: err(e) }; }
}

// The items of a collection, or none where loading it fails.
async function items(context, collection) {
  try { collection.load('items'); await context.sync(); return collection.items; } catch (e) { return []; }
}

const elementsOf = (n) => Array.from(n.childNodes).filter((c) => c.nodeType === 1);
const child = (n, name) => n && elementsOf(n).find((c) => c.namespaceURI === W && c.localName === name);
const attributesOf = (n) => (n ? Object.fromEntries(Array.from(n.attributes).map((a) => [a.localName, a.value])) : null);

// The body's first w:tbl as getOoxml() gives it: its tblStyle, tblLook's attributes and each row's w:tblHeader.
async function tableXml(context) {
  const flat = context.document.body.getOoxml();
  await context.sync();
  const doc = new DOMParser().parseFromString(flat.value, 'application/xml');
  const main = Array.from(doc.getElementsByTagNameNS(PKG, 'part')).find((p) => p.getAttribute('pkg:name') === '/word/document.xml');
  const tbl = main && main.getElementsByTagNameNS(W, 'tbl')[0];
  if (!tbl) return null;
  const tblPr = child(tbl, 'tblPr');
  const style = child(tblPr, 'tblStyle');
  return { tblStyle: style ? style.getAttributeNS(W, 'val') : null, tblLook: attributesOf(child(tblPr, 'tblLook')),
    tblHeader: elementsOf(tbl).filter((c) => c.localName === 'tr').map((tr) => attributesOf(child(child(tr, 'trPr'), 'tblHeader'))) };
}

// What Office JS reads of the table: headerRowCount, style, styleBuiltIn and each row's isHeader; and its XML.
async function snapshot(context) {
  const r = {};
  try {
    r.tables = [];
    for (const t of await items(context, context.document.body.tables)) {
      const rows = [];
      for (const row of await items(context, t.rows)) rows.push(await read(context, row, 'isHeader'));
      r.tables.push({ rowCount: await read(context, t, 'rowCount'), headerRowCount: await read(context, t, 'headerRowCount'),
        style: await read(context, t, 'style'), styleBuiltIn: await read(context, t, 'styleBuiltIn'), isHeader: rows });
    }
  } catch (e) { r.tablesError = err(e); }
  try { r.xml = await tableXml(context); } catch (e) { r.xmlError = err(e); }
  return r;
}

// The job's one write.
async function operate(context, op) {
  const t = context.document.body.tables.getFirst();
  if (op === 'set-0') t.headerRowCount = 0;
  else if (op === 'set-2') t.headerRowCount = 2;
  else throw new Error('op: ' + op);
  await context.sync();
}

async function check() {
  const report = { job: JOB.name, about: JOB.about, input: JOB.input, host: Office.context.diagnostics, op: JOB.op,
    before: null, done: null, after: null, errors: {} };
  await Word.run(async (context) => {
    try { report.before = await snapshot(context); } catch (e) { report.errors.before = err(e); }
    if (JOB.op) {
      try { await operate(context, JOB.op); report.done = true; } catch (e) { report.done = false; report.errors.op = err(e); }
      try { report.after = await snapshot(context); } catch (e) { report.errors.after = err(e); }
    }
  });
  out.value = JSON.stringify(report, null, 1);
}
`;

/** A job's script: the page's JOB and the common code. */
export const scriptOf = ([name, about, input, op]) => `// core-ts header rows check ${name} (CR-038 section 7.14): ${about}. Office JS's body.tables, each table's rowCount,
// headerRowCount, style, styleBuiltIn and each row's isHeader, and the first table's tblStyle, tblLook and w:tblHeader from
// getOoxml()${op ? ', before and after the write' : ''}; Word then saves the copy (the job's formats). Built by docx4j-core-ts's
// test/touching-tables/build-header-rows.mjs, 2026-12-22.
const out = document.getElementById('out');
document.getElementById('run').addEventListener('click', () => check().catch((e) => { out.value = String(e.stack || e); }));

const JOB = ${JSON.stringify({ name, about, input, op })};
${COMMON}`;

/** A job's input: a template built here. */
export const inputOf = (input) => templateOf(input);

if (process.argv[1] && fileURLToPath(import.meta.url) === process.argv[1]) {
  const out = process.argv[2];
  if (!out || !existsSync(out) || readdirSync(out).length > 0) {
    console.error('usage: node test/touching-tables/build-header-rows.mjs <an empty directory>');
    process.exit(1);
  }
  const sha256 = (bytes) => createHash('sha256').update(bytes).digest('hex');
  for (const name of Object.keys(TEMPLATES)) {
    const bytes = await templateOf(name);
    writeFileSync(join(out, name), bytes);
    console.log(`${name} ${sha256(bytes)}`);
  }
  const sums = [];
  const put = (rel, bytes) => {
    mkdirSync(dirname(join(out, SET, rel)), { recursive: true });
    writeFileSync(join(out, SET, rel), bytes);
    sums.push(`${sha256(bytes)}  ${SET}/${rel}`);
  };
  for (const job of JOBS) {
    const [name, , input] = job;
    put(`${name}/check.html`, strToU8(CHECK_HTML));
    put(`${name}/check-script.js`, strToU8(scriptOf(job)));
    put(`${name}/${input}`, await inputOf(input));
    put(`${name}/job.json`, strToU8(JSON.stringify({ verb: 'check', input, checkHtml: 'check.html', checkScript: 'check-script.js',
      formats: ['docx'], timeoutSeconds: 180 })));
  }
  writeFileSync(join(out, `${SET}.order.txt`), JOBS.map(([name]) => name).join('\n') + '\n');
  writeFileSync(join(out, `${SET}.sha256`), sums.join('\n') + '\n');
  console.log(`${JOBS.length} jobs in ${SET}`);
}
