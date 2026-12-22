// CR-038 D15's Office JS round, core-ts-touching-tables-delete: deleting the only paragraph between two tables that R3
// keeps apart, which phase 0's tt-w06 measured only for two alike tables (section 7.12). Through the portfolio's Word bridge
// (the `check` verb, with `formats: ["docx"]` so Word saves the copy after the script's answer), as phases 0 and 0b were.
// Jason, 2026-12-22: "CR-038 decisions as recommended", D15 (a): "measure it first with a short Office JS round".
//
//   node test/touching-tables/build-delete.mjs <an empty directory>
//
// writes the templates (the same bytes on every build) and the staging set: core-ts-touching-tables-delete/<job>/
// (job.json, check.html, check-script.js and the job's input), with the order and sha256 files.
//
// Each template is P0, table A, an empty paragraph, table B, P1. Each job reads Office JS's tables, paragraphs and blocks,
// deletes the paragraph between (A.getParagraphAfter().delete(), tt-w06's call), and reads them again; Word then saves.
import { writeFileSync, mkdirSync, existsSync, readdirSync } from 'node:fs';
import { dirname, join } from 'node:path';
import { fileURLToPath } from 'node:url';
import { createHash } from 'node:crypto';
import { unzipSync, zipSync, strToU8 } from 'fflate';
import { WordprocessingMLPackage } from '../../dist/index.mjs';

const SET = 'core-ts-touching-tables-delete';
// fflate writes the zip's local time fields, so the time is given in local fields and the bytes are the same in any zone
const MTIME = new Date(2026, 11, 22, 12);

// ------------------------------------------------------------------ the templates

const XML = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>';
const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const DATE = '2026-12-22T00:00:00Z';
const BORDERS = '<w:tblBorders>' + ['top', 'left', 'bottom', 'right', 'insideH', 'insideV']
  .map((e) => `<w:${e} w:val="single" w:sz="4" w:space="0" w:color="auto"/>`).join('') + '</w:tblBorders>';
const LOOK = '<w:tblLook w:val="04A0" w:firstRow="1" w:lastRow="0" w:firstColumn="1" w:lastColumn="0" w:noHBand="0" w:noVBand="1"/>';
const para = (text) => (text ? `<w:p><w:r><w:t xml:space="preserve">${text}</w:t></w:r></w:p>` : '<w:p/>');
const GRID = '<w:tblGrid><w:gridCol w:w="4513"/><w:gridCol w:w="4513"/></w:tblGrid>';
const cell = (text) => `<w:tc><w:tcPr><w:tcW w:w="4513" w:type="dxa"/></w:tcPr>${para(text)}</w:tc>`;
const rows = (label) => [0, 1].map((r) => `<w:tr>${[1, 2].map((c) => cell(`${label}${r * 2 + c}`)).join('')}</w:tr>`).join('');

/**
 * Phase 0's table (2 columns, 9026 twips, single borders, tblLook 04A0, 2 rows), with what differs: `style` a w:tblStyle,
 * `float` a w:tblpPr, `bidi` w:bidiVisual, `layout` 'fixed' (the default here) or none (autofit), `change` a w:tblPrChange.
 */
const table = (label, { style, float, bidi, layout = 'fixed', change } = {}) => {
  const pr = (withChange) => (style ? `<w:tblStyle w:val="${style}"/>` : '')
    + (float ? '<w:tblpPr w:leftFromText="180" w:rightFromText="180" w:vertAnchor="text" w:tblpY="200"/>' : '')
    + (bidi ? '<w:bidiVisual/>' : '')
    + `<w:tblW w:w="${withChange === 'old' ? 9000 : 9026}" w:type="dxa"/>${BORDERS}`
    // the old properties state no layout: Word drops a lone change whose old layout is fixed (docx4j's dropsLoneChange),
    // and both changes have to stand for R3's last clause to keep the tables apart
    + (layout && withChange !== 'old' ? `<w:tblLayout w:type="${layout}"/>` : '') + LOOK;
  const tblPr = `<w:tblPr>${pr()}${change ? `<w:tblPrChange w:id="${change}" w:author="Probe" w:date="${DATE}"><w:tblPr>${pr('old')}</w:tblPr></w:tblPrChange>` : ''}</w:tblPr>`;
  return `<w:tbl>${tblPr}${GRID}${rows(label)}</w:tbl>`;
};
const PG = '<w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="708" w:footer="708" w:gutter="0"/>';
const documentOf = (a, b) => `${XML}<w:document xmlns:w="${W}"><w:body>${para('P0')}${a}${para('')}${b}${para('P1')}<w:sectPr>${PG}</w:sectPr></w:body></w:document>`;

/** Each template: its name, tables A and B. */
const TEMPLATES = {
  'td-alike.docx': [table('A'), table('B')],
  'td-style.docx': [table('A', { style: 'TableGrid' }), table('B')],
  'td-default-named.docx': [table('A', { style: 'TableNormal' }), table('B')],
  'td-layout.docx': [table('A'), table('B', { layout: null })],
  'td-float.docx': [table('A'), table('B', { float: true })],
  'td-bidi.docx': [table('A'), table('B', { bidi: true })],
  'td-changes.docx': [table('A', { change: 1 }), table('B', { change: 2 })],
};

let base;
/** A template's bytes: createPackage()'s parts (TableNormal the default table style, TableGrid), its main part A and B. */
export async function templateOf(name) {
  base ??= unzipSync(await (await WordprocessingMLPackage.createPackage()).save());
  const [a, b] = TEMPLATES[name];
  return zipSync({ ...base, 'word/document.xml': strToU8(documentOf(a, b)) }, { mtime: MTIME });
}

// ------------------------------------------------------------------ the jobs

/** [name, about, input, op]. R3 keeps each pair apart but td-alike's and td-default-named's. */
export const JOBS = [
  ['td-01-alike', 'the control, tt-w06 again: two alike tables', 'td-alike.docx', 'delete-between'],
  ['td-02-style', 'A in TableGrid, B in no style (the default, TableNormal)', 'td-style.docx', 'delete-between'],
  ['td-03-default-named', 'A naming TableNormal, the default table style, B naming none (R3 joins them)', 'td-default-named.docx', 'delete-between'],
  ['td-04-layout', 'A fixed, B autofit', 'td-layout.docx', 'delete-between'],
  ['td-05-float', 'B floating (w:tblpPr)', 'td-float.docx', 'delete-between'],
  ['td-06-bidi', 'B right to left (w:bidiVisual)', 'td-bidi.docx', 'delete-between'],
  ['td-07-changes', 'each with its own w:tblPrChange', 'td-changes.docx', 'delete-between'],
  ['td-08-alike-tracked', 'two alike tables, the paragraph deleted under Track Changes', 'td-alike.docx', 'delete-between-tracked'],
  ['td-09-style-tracked', 'A in TableGrid, B in none, the paragraph deleted under Track Changes', 'td-style.docx', 'delete-between-tracked'],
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

const textOf = (el) => Array.from(el.getElementsByTagNameNS(W, 't')).map((t) => t.textContent).join('');
const child = (el, name) => Array.from(el.childNodes).find((c) => c.nodeType === 1 && c.namespaceURI === W && c.localName === name);

// The body's blocks as getOoxml() gives them: a table as its rows, first cell's text and the w:tblPr members R3 reads,
// a paragraph as its text and whether its mark is tracked, anything else by its name.
async function blocks(context) {
  const flat = context.document.body.getOoxml();
  await context.sync();
  const doc = new DOMParser().parseFromString(flat.value, 'application/xml');
  const main = Array.from(doc.getElementsByTagNameNS(PKG, 'part')).find((p) => p.getAttribute('pkg:name') === '/word/document.xml');
  const body = main && main.getElementsByTagNameNS(W, 'body')[0];
  if (!body) return null;
  return Array.from(body.childNodes).filter((n) => n.nodeType === 1).map((n) => {
    if (n.namespaceURI === W && n.localName === 'tbl') {
      const rows = Array.from(n.childNodes).filter((c) => c.nodeType === 1 && c.localName === 'tr');
      const pr = child(n, 'tblPr');
      const style = pr && child(pr, 'tblStyle');
      const layout = pr && child(pr, 'tblLayout');
      return { tbl: rows.length, first: rows.length > 0 ? textOf(rows[0]).slice(0, 20) : '',
        style: style ? style.getAttributeNS(W, 'val') : null, layout: layout ? layout.getAttributeNS(W, 'type') : null,
        float: !!(pr && child(pr, 'tblpPr')), bidi: !!(pr && child(pr, 'bidiVisual')), change: !!(pr && child(pr, 'tblPrChange')),
        tblPrEx: n.getElementsByTagNameNS(W, 'tblPrEx').length };
    }
    if (n.namespaceURI === W && n.localName === 'p') {
      const pPr = child(n, 'pPr');
      const rPr = pPr && child(pPr, 'rPr');
      return { p: textOf(n).slice(0, 40), markDeleted: !!(rPr && child(rPr, 'del')), markInserted: !!(rPr && child(rPr, 'ins')) };
    }
    return { other: n.localName };
  });
}

// What Office JS lists: the tables with their rows, nesting, style and values; the paragraphs; the tracked changes; the blocks.
async function snapshot(context) {
  const r = {};
  try {
    const tables = context.document.body.tables;
    tables.load('items');
    await context.sync();
    r.tables = [];
    for (const t of tables.items) {
      r.tables.push({ rowCount: await read(context, t, 'rowCount'), nestingLevel: await read(context, t, 'nestingLevel'),
        style: await read(context, t, 'style'), values: await read(context, t, 'values') });
    }
  } catch (e) { r.tablesError = err(e); }
  try {
    const paragraphs = context.document.body.paragraphs;
    paragraphs.load('items/text,items/tableNestingLevel');
    await context.sync();
    r.paragraphs = paragraphs.items.map((p) => [p.tableNestingLevel, p.text]);
  } catch (e) { r.paragraphsError = err(e); }
  try {
    const changes = context.document.body.getTrackedChanges();
    changes.load('items/type,items/text');
    await context.sync();
    r.trackedChanges = changes.items.map((c) => [c.type, c.text]);
  } catch (e) { r.trackedChangesError = err(e); }
  try { r.blocks = await blocks(context); } catch (e) { r.blocksError = err(e); }
  return r;
}

// The job's one write: the paragraph after A deleted, under Track Changes for a -tracked op.
async function operate(context, op) {
  const tables = context.document.body.tables;
  tables.load('items');
  await context.sync();
  const [a] = tables.items;
  if (op === 'delete-between-tracked') {
    context.document.changeTrackingMode = Word.ChangeTrackingMode.trackAll;
    await context.sync();
  } else if (op !== 'delete-between') throw new Error('op: ' + op);
  a.getParagraphAfter().delete();
  await context.sync();
}

async function check() {
  const report = { job: JOB.name, about: JOB.about, input: JOB.input, host: Office.context.diagnostics, op: JOB.op,
    before: null, done: null, after: null, errors: {} };
  await Word.run(async (context) => {
    try { report.before = await snapshot(context); } catch (e) { report.errors.before = err(e); }
    try { await operate(context, JOB.op); report.done = true; } catch (e) { report.done = false; report.errors.op = err(e); }
    try { report.after = await snapshot(context); } catch (e) { report.errors.after = err(e); }
  });
  out.value = JSON.stringify(report, null, 1);
}
`;

/** A job's script: the page's JOB and the common code. */
export const scriptOf = ([name, about, input, op]) => `// core-ts touching tables check ${name} (CR-038 D15): ${about}. Office JS's body.tables, each table's rowCount, nestingLevel,
// style and values, the paragraphs, the tracked changes and the body's blocks from getOoxml(), before and after the paragraph
// between the tables is deleted${op === 'delete-between-tracked' ? ' under Track Changes' : ''}; Word then saves the copy (the job's formats).
// Built by docx4j-core-ts's test/touching-tables/build-delete.mjs, 2026-12-22.
const out = document.getElementById('out');
document.getElementById('run').addEventListener('click', () => check().catch((e) => { out.value = String(e.stack || e); }));

const JOB = ${JSON.stringify({ name, about, input, op })};
${COMMON}`;

if (process.argv[1] && fileURLToPath(import.meta.url) === process.argv[1]) {
  const out = process.argv[2];
  if (!out || !existsSync(out) || readdirSync(out).length > 0) {
    console.error('usage: node test/touching-tables/build-delete.mjs <an empty directory>');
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
    put(`${name}/${input}`, await templateOf(input));
    put(`${name}/job.json`, strToU8(JSON.stringify({ verb: 'check', input, checkHtml: 'check.html', checkScript: 'check-script.js',
      formats: ['docx'], timeoutSeconds: 180 })));
  }
  writeFileSync(join(out, `${SET}.order.txt`), JOBS.map(([name]) => name).join('\n') + '\n');
  writeFileSync(join(out, `${SET}.sha256`), sums.join('\n') + '\n');
  console.log(`${JOBS.length} jobs in ${SET}`);
}
