// CR-038 phase 0b's Office JS round, core-ts-touching-tables-0b: the measurements phase 1's open choices need (section 7.8),
// through the portfolio's Word bridge (the `check` verb, with `formats: ["docx"]` so Word saves the copy after the script's
// answer), as phase 0's round (build.mjs) was. Jason, 2026-12-21: "order the measurements those decisions contemplate".
//
//   node test/touching-tables/build-0b.mjs <an empty directory>
//
// writes the templates (the same bytes on every build) and the staging set: core-ts-touching-tables-0b/<job>/ (job.json,
// check.html, check-script.js and the job's input), with the order and sha256 files.
//
// What each group measures:
// - D7, a joined table's conditional formats (tt-b01 to tt-b04): two touching tables of one style that formats the first
//   row, the last row and banded rows, three rows each; each cell's shading and its first paragraph's font, each row's
//   isHeader and shading, and the table's headerRowCount. tt-b03 is the control, the two kept apart by a paragraph.
// - D2's open cases (tt-b05, tt-b06): body.insertTable at the Start where the body starts with a paragraph, and at the End
//   where the final paragraph holds text.
// - D6, tables in block-level content controls (tt-b07 to tt-b10): body.tables, each control's tables, and each cell's.
// - D8, Word's row-level split (tt-b11, tt-b12): a table whose rows inserted by tracked change meet rows that take a
//   fixed layout from its w:tblPrChange, with and without the grid's, a row's and a cell's tracked changes.
// - D9, column writes on a joined table (tt-b13 to tt-b16): addColumns and deleteColumns on docx4j's touching-tables-same
//   (one grid) and touching-tables-grid-shift (two), copied unedited in gold-w19/ under docx4j-76's leave.
// - The writes phase 1 makes on a joined table (tt-b17 to tt-b27), on touching-tables-same, to hold the shim to Word's.
import { readFileSync, writeFileSync, mkdirSync, existsSync, readdirSync } from 'node:fs';
import { dirname, join } from 'node:path';
import { fileURLToPath } from 'node:url';
import { createHash } from 'node:crypto';
import { unzipSync, zipSync, strToU8, strFromU8 } from 'fflate';
import { WordprocessingMLPackage } from '../../dist/index.mjs';

const here = dirname(fileURLToPath(import.meta.url));
const SET = 'core-ts-touching-tables-0b';
// fflate writes the zip's local time fields, so the time is given in local fields and the bytes are the same in any zone
const MTIME = new Date(2026, 11, 21, 11);

// ------------------------------------------------------------------ the templates

const XML = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>';
const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const DATE = '2026-12-21T00:00:00Z';
const BORDERS = '<w:tblBorders>' + ['top', 'left', 'bottom', 'right', 'insideH', 'insideV']
  .map((e) => `<w:${e} w:val="single" w:sz="4" w:space="0" w:color="auto"/>`).join('') + '</w:tblBorders>';
const LOOK = '<w:tblLook w:val="04A0" w:firstRow="1" w:lastRow="0" w:firstColumn="1" w:lastColumn="0" w:noHBand="0" w:noVBand="1"/>';
const run = (text) => `<w:r><w:t xml:space="preserve">${text}</w:t></w:r>`;
const para = (text) => (text ? `<w:p>${run(text)}</w:p>` : '<w:p/>');
const GRID = '<w:gridCol w:w="4513"/><w:gridCol w:w="4513"/>';
const cell = (content, tcPr = '') => `<w:tc><w:tcPr><w:tcW w:w="4513" w:type="dxa"/>${tcPr}</w:tcPr>${content}</w:tc>`;
const rowOf = (label, r, trPr = '') => `<w:tr>${trPr}${[1, 2].map((c) => cell(para(`${label}${r * 2 + c}`))).join('')}</w:tr>`;
/** gold-w19's base table: 2 columns, 9026 twips fixed, single borders, no style, tblLook 04A0; `rows` rows. */
const plainTable = (label, rows = 2) => `<w:tbl><w:tblPr><w:tblW w:w="9026" w:type="dxa"/>${BORDERS}<w:tblLayout w:type="fixed"/>${LOOK}</w:tblPr>`
  + `<w:tblGrid>${GRID}</w:tblGrid>${Array.from({ length: rows }, (_, r) => rowOf(label, r)).join('')}</w:tbl>`;
const PG = '<w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="708" w:footer="708" w:gutter="0"/>';
const documentOf = (blocks) => `${XML}<w:document xmlns:w="${W}"><w:body>${blocks}<w:sectPr>${PG}</w:sectPr></w:body></w:document>`;

/**
 * The style D7's tables take: the first row bold and dark red, the last row italic and blue, the odd bands light grey and
 * the even bands light yellow, one row a band. Each format is told apart by its shading and its font.
 */
const CF_STYLE = '<w:style w:type="table" w:styleId="TouchCF"><w:name w:val="Touch CF"/><w:basedOn w:val="TableNormal"/>'
  + `<w:tblPr><w:tblStyleRowBandSize w:val="1"/>${BORDERS}</w:tblPr>`
  + '<w:tblStylePr w:type="firstRow"><w:rPr><w:b/><w:bCs/></w:rPr><w:tcPr><w:shd w:val="clear" w:color="auto" w:fill="C00000"/></w:tcPr></w:tblStylePr>'
  + '<w:tblStylePr w:type="lastRow"><w:rPr><w:i/><w:iCs/></w:rPr><w:tcPr><w:shd w:val="clear" w:color="auto" w:fill="0070C0"/></w:tcPr></w:tblStylePr>'
  + '<w:tblStylePr w:type="band1Horz"><w:rPr><w:color w:val="00B050"/></w:rPr><w:tcPr><w:shd w:val="clear" w:color="auto" w:fill="D9D9D9"/></w:tcPr></w:tblStylePr>'
  + '<w:tblStylePr w:type="band2Horz"><w:tcPr><w:shd w:val="clear" w:color="auto" w:fill="FFF2CC"/></w:tcPr></w:tblStylePr>'
  + '</w:style>';
/** First and last rows and horizontal bands on (0460). */
const CF_LOOK = '<w:tblLook w:val="0460" w:firstRow="1" w:lastRow="1" w:firstColumn="0" w:lastColumn="0" w:noHBand="0" w:noVBand="1"/>';
/** None of them (0600). */
const CF_LOOK_OFF = '<w:tblLook w:val="0600" w:firstRow="0" w:lastRow="0" w:firstColumn="0" w:lastColumn="0" w:noHBand="1" w:noVBand="1"/>';
const HEADER = '<w:trPr><w:tblHeader/></w:trPr>';
/** A table of the style: 2 columns, 9026 twips fixed, 3 rows; `header` marks its first row a header row. */
const cfTable = (label, look = CF_LOOK, header = false) => '<w:tbl><w:tblPr><w:tblStyle w:val="TouchCF"/><w:tblW w:w="9026" w:type="dxa"/>'
  + `<w:tblLayout w:type="fixed"/>${look}</w:tblPr><w:tblGrid>${GRID}</w:tblGrid>`
  + [0, 1, 2].map((r) => rowOf(label, r, header && r === 0 ? HEADER : '')).join('') + '</w:tbl>';

// D8: a table that states no w:tblLayout, whose w:tblPrChange's old properties say fixed, holding rows inserted by tracked
// change between rows that aren't; with the grid's, a row's and a cell's tracked changes (`structure`) or without them
const change = (id) => `w:id="${id}" w:author="Probe" w:date="${DATE}"`;
const insertedRow = (label, r, id) => `<w:tr><w:trPr><w:ins ${change(id)}/></w:trPr>`
  + [1, 2].map((c) => cell(`<w:p><w:pPr><w:rPr><w:ins ${change(id + c * 10)}/></w:rPr></w:pPr><w:ins ${change(id + c * 10 + 1)}>${run(`${label}${r * 2 + c}`)}</w:ins></w:p>`)).join('')
  + '</w:tr>';
const splitTable = (structure) => {
  const now = `<w:tblW w:w="9026" w:type="dxa"/>${BORDERS}${LOOK}`;
  const old = `<w:tblW w:w="9026" w:type="dxa"/>${BORDERS}<w:tblLayout w:type="fixed"/>${LOOK}`;
  const grid = structure ? `${GRID}<w:tblGridChange w:id="2"><w:tblGrid>${GRID}</w:tblGrid></w:tblGridChange>` : GRID;
  const firstRow = structure
    ? `<w:tr><w:trPr><w:trPrChange ${change(3)}><w:trPr><w:cantSplit/></w:trPr></w:trPrChange></w:trPr>`
      + cell(para('S1'), `<w:tcPrChange ${change(4)}><w:tcPr><w:tcW w:w="4500" w:type="dxa"/></w:tcPr></w:tcPrChange>`) + cell(para('S2')) + '</w:tr>'
    : rowOf('S', 0);
  return `<w:tbl><w:tblPr>${now}<w:tblPrChange ${change(1)}><w:tblPr>${old}</w:tblPr></w:tblPrChange></w:tblPr><w:tblGrid>${grid}</w:tblGrid>`
    + firstRow + rowOf('S', 1) + insertedRow('S', 2, 100) + insertedRow('S', 3, 200) + rowOf('S', 4) + '</w:tbl>';
};

// D6: a block-level content control around its blocks
const sdt = (id, blocks) => `<w:sdt><w:sdtPr><w:id w:val="${id}"/><w:tag w:val="C${id}"/></w:sdtPr><w:sdtContent>${blocks}</w:sdtContent></w:sdt>`;
/** A table whose first cell holds a control holding a table. */
const tableWithControlInCell = () => `<w:tbl><w:tblPr><w:tblW w:w="9026" w:type="dxa"/>${BORDERS}<w:tblLayout w:type="fixed"/>${LOOK}</w:tblPr>`
  + `<w:tblGrid>${GRID}</w:tblGrid><w:tr>${cell(para('O1') + sdt(31, plainTable('N')) + para(''))}${cell(para('O2'))}</w:tr></w:tbl>`;

/** Each template: its name, and its main part's blocks. */
const TEMPLATES = {
  'tt-0b-cf.docx': [para('CF') + cfTable('A') + cfTable('B') + para('after'), true],
  'tt-0b-cf-look.docx': [para('CF look') + cfTable('A') + cfTable('B', CF_LOOK_OFF) + para('after'), true],
  'tt-0b-cf-apart.docx': [para('CF apart') + cfTable('A') + para('') + cfTable('B') + para('after'), true],
  'tt-0b-cf-header.docx': [para('CF header') + cfTable('A', CF_LOOK, true) + cfTable('B', CF_LOOK, true) + para('after'), true],
  'tt-0b-paras.docx': [para('FIRST') + plainTable('A') + para('FINAL'), false],
  'tt-0b-sdt-one.docx': [para('P0') + sdt(11, plainTable('C')) + para('P1'), false],
  'tt-0b-sdt-nested.docx': [para('P0') + sdt(21, sdt(22, plainTable('C'))) + para('P1'), false],
  'tt-0b-sdt-in-cell.docx': [para('P0') + tableWithControlInCell() + para('P1'), false],
  'tt-0b-sdt-two.docx': [para('P0') + sdt(41, plainTable('A') + plainTable('B')) + para('P1'), false],
  'tt-0b-split.docx': [para('split') + splitTable(true) + para('after'), false],
  'tt-0b-split-lone.docx': [para('split lone') + splitTable(false) + para('after'), false],
};

let base;
/** A template's bytes: createPackage()'s parts, its main part the blocks, its styles part with D7's style where asked. */
export async function templateOf(name) {
  const [blocks, cfStyle] = TEMPLATES[name];
  base ??= unzipSync(await (await WordprocessingMLPackage.createPackage()).save());
  const files = { ...base, 'word/document.xml': strToU8(documentOf(blocks)) };
  if (cfStyle) files['word/styles.xml'] = strToU8(strFromU8(base['word/styles.xml']).replace('</w:styles>', `${CF_STYLE}</w:styles>`));
  return zipSync(files, { mtime: MTIME });
}

// ------------------------------------------------------------------ the jobs

const SAME = 'touching-tables-same.docx';
const SHIFT = 'touching-tables-grid-shift.docx';
const VALUES = [['N1', 'N2'], ['N3', 'N4']];

/** [name, about, input, op, what the snapshot reads besides the tables, paragraphs and blocks]. */
export const JOBS = [
  ['tt-b01-cf-joined', 'D7: two touching tables of a style formatting the first row, last row and bands, 3 rows each', 'tt-0b-cf.docx', null, 'cells'],
  ['tt-b02-cf-look', 'D7: the same, B\'s tblLook turning every format off', 'tt-0b-cf-look.docx', null, 'cells'],
  ['tt-b03-cf-apart', 'D7\'s control: the same two tables, a paragraph between', 'tt-0b-cf-apart.docx', null, 'cells'],
  ['tt-b04-cf-header', 'D7: the same, each table\'s first row a header row (w:tblHeader)', 'tt-0b-cf-header.docx', null, 'cells'],
  ['tt-b05-start-para', 'D2: body.insertTable(2, 2, "Start") with the body starting with a paragraph', 'tt-0b-paras.docx', 'body-start', ''],
  ['tt-b06-end-text', 'D2: body.insertTable(2, 2, "End") with the final paragraph holding text', 'tt-0b-paras.docx', 'body-end', ''],
  ['tt-b07-sdt-one', 'D6: a block-level content control holding a table', 'tt-0b-sdt-one.docx', null, 'controls'],
  ['tt-b08-sdt-nested', 'D6: a control in a control holding a table', 'tt-0b-sdt-nested.docx', null, 'controls'],
  ['tt-b09-sdt-in-cell', 'D6: a table whose cell holds a control holding a table', 'tt-0b-sdt-in-cell.docx', null, 'controls'],
  ['tt-b10-sdt-two', 'D6: a control holding two touching tables', 'tt-0b-sdt-two.docx', null, 'controls'],
  ['tt-b11-split', 'D8: inserted rows meeting rows fixed by w:tblPrChange, with the grid\'s, a row\'s and a cell\'s changes', 'tt-0b-split.docx', null, ''],
  ['tt-b12-split-lone', 'D8\'s control: the same with the w:tblPrChange alone', 'tt-0b-split-lone.docx', null, ''],
  ['tt-b13-add-column-same', 'D9: addColumns("End", 1) on touching-tables-same, joined, one grid', SAME, 'add-column', ''],
  ['tt-b14-delete-column-same', 'D9: deleteColumns(0, 1) on touching-tables-same', SAME, 'delete-column', ''],
  ['tt-b15-add-column-shift', 'D9: addColumns("End", 1) on touching-tables-grid-shift, joined, two grids', SHIFT, 'add-column', ''],
  ['tt-b16-delete-column-shift', 'D9: deleteColumns(0, 1) on touching-tables-grid-shift', SHIFT, 'delete-column', ''],
  ['tt-b17-add-rows-end', 'addRows("End", 1) on the joined table', SAME, 'add-rows-end', ''],
  ['tt-b18-add-rows-start', 'addRows("Start", 1) on the joined table', SAME, 'add-rows-start', ''],
  ['tt-b19-delete-rows-across', 'deleteRows(1, 2): A\'s last row and B\'s first', SAME, 'delete-rows-across', ''],
  ['tt-b20-delete-rows-b', 'deleteRows(2, 2): all of B\'s rows', SAME, 'delete-rows-b', ''],
  ['tt-b21-style', 'styleBuiltIn = "TableGrid" on the joined table', SAME, 'style', ''],
  ['tt-b22-cell-value', 'getCell(2, 0).value = "SET": B\'s first cell', SAME, 'cell-value', ''],
  ['tt-b23-values', 'values set, four rows', SAME, 'values', ''],
  ['tt-b24-header-rows', 'headerRowCount = 3, across the boundary', SAME, 'header-rows', ''],
  ['tt-b25-delete', 'delete() on the joined table', SAME, 'delete', ''],
  ['tt-b26-insert-rows', 'rows.items[2].insertRows("Before", 1): before B\'s first row', SAME, 'insert-rows', ''],
  ['tt-b27-shading', 'shadingColor = "#FFFF00" on the joined table', SAME, 'shading', ''],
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

// A value worked out in a sync of its own.
async function attempt(context, f) {
  try { const result = f(); await context.sync(); return { value: result && typeof result === 'object' && 'value' in result ? result.value : result }; }
  catch (e) { return { error: err(e) }; }
}

// The items of a collection, or none where loading it fails.
async function items(context, collection) {
  try { collection.load('items'); await context.sync(); return collection.items; } catch (e) { return []; }
}

const textOf = (el) => Array.from(el.getElementsByTagNameNS(W, 't')).map((t) => t.textContent).join('');
const elementsOf = (n) => Array.from(n.childNodes).filter((c) => c.nodeType === 1);

// A block as getOoxml() gives it: a table as its row count and first row's text, a paragraph as its text, a control as its
// own blocks, anything else by its name.
function blockOf(n) {
  if (n.namespaceURI === W && n.localName === 'tbl') {
    const rows = elementsOf(n).filter((c) => c.localName === 'tr');
    return { tbl: rows.length, first: rows.length > 0 ? textOf(rows[0]).slice(0, 20) : '' };
  }
  if (n.namespaceURI === W && n.localName === 'p') return { p: textOf(n).slice(0, 40) };
  if (n.namespaceURI === W && n.localName === 'sdt') {
    const content = elementsOf(n).find((c) => c.localName === 'sdtContent');
    return { sdt: content ? elementsOf(content).map(blockOf) : null };
  }
  return { other: n.localName };
}

async function blocks(context) {
  const flat = context.document.body.getOoxml();
  await context.sync();
  const doc = new DOMParser().parseFromString(flat.value, 'application/xml');
  const main = Array.from(doc.getElementsByTagNameNS(PKG, 'part')).find((p) => p.getAttribute('pkg:name') === '/word/document.xml');
  const body = main && main.getElementsByTagNameNS(W, 'body')[0];
  return body ? elementsOf(body).map(blockOf) : null;
}

// A table's rows: each row's isHeader and shading, and each cell's shading, value and first paragraph's font.
async function rowsOf(context, table) {
  const out = [];
  for (const row of await items(context, table.rows)) {
    const cells = [];
    for (const c of await items(context, row.cells)) {
      const first = c.body.paragraphs.getFirst();
      cells.push({ shadingColor: await read(context, c, 'shadingColor'), value: await read(context, c, 'value'),
        bold: await read(context, first.font, 'bold'), italic: await read(context, first.font, 'italic'),
        color: await read(context, first.font, 'color') });
    }
    out.push({ isHeader: await read(context, row, 'isHeader'), shadingColor: await read(context, row, 'shadingColor'), cells });
  }
  return out;
}

// What Office JS lists: the tables, with what JOB.reads asks for; the paragraphs with their table nesting; the blocks.
async function snapshot(context) {
  const r = {};
  try {
    r.tables = [];
    for (const t of await items(context, context.document.body.tables)) {
      const table = { rowCount: await read(context, t, 'rowCount'), nestingLevel: await read(context, t, 'nestingLevel'),
        values: await read(context, t, 'values'), headerRowCount: await read(context, t, 'headerRowCount'),
        style: await read(context, t, 'style'), shadingColor: await read(context, t, 'shadingColor'),
        rangeText: await attempt(context, () => { const range = t.getRange('Whole'); range.load('text'); return { get value() { return range.text; } }; }) };
      if (JOB.reads === 'cells') table.rows = await rowsOf(context, t);
      if (JOB.reads === 'controls') {
        table.cellTables = [];
        for (const row of await items(context, t.rows)) {
          const counts = [];
          for (const c of await items(context, row.cells)) counts.push((await items(context, c.body.tables)).length);
          table.cellTables.push(counts);
        }
      }
      r.tables.push(table);
    }
  } catch (e) { r.tablesError = err(e); }
  if (JOB.reads === 'controls') {
    try {
      r.controls = [];
      for (const cc of await items(context, context.document.body.contentControls)) {
        const tables = [];
        for (const t of await items(context, cc.tables)) tables.push({ rowCount: await read(context, t, 'rowCount'), values: await read(context, t, 'values') });
        r.controls.push({ tag: await read(context, cc, 'tag'), tables });
      }
    } catch (e) { r.controlsError = err(e); }
  }
  try {
    const paragraphs = context.document.body.paragraphs;
    paragraphs.load('items/text,items/tableNestingLevel');
    await context.sync();
    r.paragraphs = paragraphs.items.map((p) => [p.tableNestingLevel, p.text]);
  } catch (e) { r.paragraphsError = err(e); }
  try { r.blocks = await blocks(context); } catch (e) { r.blocksError = err(e); }
  return r;
}

// The job's one write.
async function operate(context, op) {
  const body = context.document.body;
  const t = body.tables.getFirst();
  if (op === 'body-start') body.insertTable(2, 2, 'Start', VALUES);
  else if (op === 'body-end') body.insertTable(2, 2, 'End', VALUES);
  else if (op === 'add-column') t.addColumns('End', 1, [['C1'], ['C2'], ['C3'], ['C4']]);
  else if (op === 'delete-column') t.deleteColumns(0, 1);
  else if (op === 'add-rows-end') t.addRows('End', 1, [['E1', 'E2']]);
  else if (op === 'add-rows-start') t.addRows('Start', 1, [['S1', 'S2']]);
  else if (op === 'delete-rows-across') t.deleteRows(1, 2);
  else if (op === 'delete-rows-b') t.deleteRows(2, 2);
  else if (op === 'style') t.styleBuiltIn = 'TableGrid';
  else if (op === 'cell-value') t.getCell(2, 0).value = 'SET';
  else if (op === 'values') t.values = [['V1', 'V2'], ['V3', 'V4'], ['V5', 'V6'], ['V7', 'V8']];
  else if (op === 'header-rows') t.headerRowCount = 3;
  else if (op === 'delete') t.delete();
  else if (op === 'insert-rows') {
    t.rows.load('items');
    await context.sync();
    t.rows.items[2].insertRows('Before', 1, [['R1', 'R2']]);
  } else if (op === 'shading') t.shadingColor = '#FFFF00';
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
export const scriptOf = ([name, about, input, op, reads]) => `// core-ts touching tables check ${name} (CR-038 phase 0b): ${about}. Office JS's body.tables, each table's rowCount,
// nestingLevel, values, headerRowCount, style, shadingColor and range text${reads === 'cells' ? ', each row and cell' : reads === 'controls' ? ', each cell\'s tables and each control\'s' : ''},
// the paragraphs' tableNestingLevel and the body's blocks from getOoxml()${op ? ', before and after the write' : ''}; Word then saves the copy
// (the job's formats). Built by docx4j-core-ts's test/touching-tables/build-0b.mjs, 2026-12-21.
const out = document.getElementById('out');
document.getElementById('run').addEventListener('click', () => check().catch((e) => { out.value = String(e.stack || e); }));

const JOB = ${JSON.stringify({ name, about, input, op, reads })};
const VALUES = ${JSON.stringify(VALUES)};
${COMMON}`;

/** A job's input: a template built here, or one of gold-w19's probes. */
export async function inputOf(input) {
  return TEMPLATES[input] ? templateOf(input) : new Uint8Array(readFileSync(join(here, 'gold-w19', input)));
}

if (process.argv[1] && fileURLToPath(import.meta.url) === process.argv[1]) {
  const out = process.argv[2];
  if (!out || !existsSync(out) || readdirSync(out).length > 0) {
    console.error('usage: node test/touching-tables/build-0b.mjs <an empty directory>');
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
