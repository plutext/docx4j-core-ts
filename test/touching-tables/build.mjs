// CR-038 phase 0's Office JS round, core-ts-touching-tables: what Word 365's Office JS reports of touching tables, and what
// its own writers do beside a table, through the portfolio's Word bridge (the `check` verb, with `formats: ["docx"]` so Word
// saves the copy after the script's answer). Jason, 2026-12-13: "Yes, write and run it (Recommended)".
//
//   node test/touching-tables/build.mjs <an empty directory>
//
// writes tt-template.docx (the same bytes on every build) and the staging set: core-ts-touching-tables/<job>/ (job.json,
// check.html, check-script.js and the job's input), with the order and sha256 files.
//
// Two kinds of job:
// - a read (`tt-r-<variant>`) on each of docx4j CR-098's probes in gold-w19/ (gold-w19's 30 and gold-w19b's 6 untracked,
//   copied unedited with docx4j-76's leave): body.tables as Office JS lists them, each table's rowCount, nestingLevel and
//   values, the paragraphs with their tableNestingLevel, and the body's blocks as getOoxml() gives them;
// - a write (`tt-w<nn>-<op>`) on tt-template.docx (table A, an empty paragraph, table B, the final empty paragraph): one
//   Office JS writer beside a table, the same read before and after it.
import { readFileSync, writeFileSync, mkdirSync, existsSync, readdirSync } from 'node:fs';
import { dirname, join } from 'node:path';
import { fileURLToPath } from 'node:url';
import { createHash } from 'node:crypto';
import { unzipSync, zipSync, strToU8 } from 'fflate';
import { WordprocessingMLPackage } from '../../dist/index.mjs';

const here = dirname(fileURLToPath(import.meta.url));
const SET = 'core-ts-touching-tables';
const TEMPLATE = 'tt-template.docx';
// a fixed time makes the template the same on every build
// fflate writes the zip's local time fields, so the time is given in local fields (11:00, the UTC midnight it was first built at in Sydney's summer time) and the bytes are the same in any time zone
const MTIME = new Date(2026, 11, 14, 11);

// ------------------------------------------------------------------ the template

const XML = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>';
const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const BORDERS = '<w:tblBorders>' + ['top', 'left', 'bottom', 'right', 'insideH', 'insideV']
  .map((e) => `<w:${e} w:val="single" w:sz="4" w:space="0" w:color="auto"/>`).join('') + '</w:tblBorders>';
const LOOK = '<w:tblLook w:val="04A0" w:firstRow="1" w:lastRow="0" w:firstColumn="1" w:lastColumn="0" w:noHBand="0" w:noVBand="1"/>';
const para = (text) => (text ? `<w:p><w:r><w:t xml:space="preserve">${text}</w:t></w:r></w:p>` : '<w:p/>');
/** A table as gold-w19's base: 2 rows by 2 columns, 9026 twips fixed, single borders, no style, tblLook 04A0. */
export const tableXml = (label) => `<w:tbl><w:tblPr><w:tblW w:w="9026" w:type="dxa"/>${BORDERS}<w:tblLayout w:type="fixed"/>${LOOK}</w:tblPr>`
  + '<w:tblGrid><w:gridCol w:w="4513"/><w:gridCol w:w="4513"/></w:tblGrid>'
  + [0, 1].map((r) => `<w:tr>${[1, 2].map((c) => `<w:tc><w:tcPr><w:tcW w:w="4513" w:type="dxa"/></w:tcPr>${para(`${label}${r * 2 + c}`)}</w:tc>`).join('')}</w:tr>`).join('')
  + '</w:tbl>';
const PG = '<w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="708" w:footer="708" w:gutter="0"/>';
const DOCUMENT = `${XML}<w:document xmlns:w="${W}"><w:body>${tableXml('A')}${para('')}${tableXml('B')}${para('')}<w:sectPr>${PG}</w:sectPr></w:body></w:document>`;

/** The template: createPackage()'s parts, its main part table A, an empty paragraph, table B and the final paragraph. */
export async function template() {
  const files = unzipSync(await (await WordprocessingMLPackage.createPackage()).save());
  files['word/document.xml'] = strToU8(DOCUMENT);
  return zipSync(files, { mtime: MTIME });
}

// ------------------------------------------------------------------ the jobs

/** The reads: each probe in gold-w19/, by its variant. */
const PROBES = JSON.parse(readFileSync(join(here, 'gold-w19', 'manifest.json'), 'utf8')).files.map((f) => f.name);
const READS = PROBES.map((input) => [`tt-r-${input.replace(/^touching-tables-/, '').replace(/\.docx$/, '')}`,
  `body.tables on docx4j's ${input}`, input, null]);

/** Two touching tables, as Office JS's insertOoxml takes them: a flat OPC package. */
const OOXML = '<pkg:package xmlns:pkg="http://schemas.microsoft.com/office/2006/xmlPackage">'
  + '<pkg:part pkg:name="/_rels/.rels" pkg:contentType="application/vnd.openxmlformats-package.relationships+xml"><pkg:xmlData>'
  + '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" '
  + 'Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>'
  + '</pkg:xmlData></pkg:part>'
  + '<pkg:part pkg:name="/word/document.xml" pkg:contentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml">'
  + `<pkg:xmlData><w:document xmlns:w="${W}"><w:body>${tableXml('X')}${tableXml('Y')}</w:body></w:document></pkg:xmlData></pkg:part>`
  + '</pkg:package>';
const HTML = '<table border="1"><tr><td>H1</td><td>H2</td></tr><tr><td>H3</td><td>H4</td></tr></table>'
  + '<table border="1"><tr><td>J1</td><td>J2</td></tr><tr><td>J3</td><td>J4</td></tr></table>';

/** The writes, on the template: [name, about, op]. */
const WRITES = [
  ['tt-w01-body-start', 'body.insertTable(2, 2, "Start") with the body starting with table A', 'body-start'],
  ['tt-w02-body-end', 'body.insertTable(2, 2, "End") with the body ending in table B and its final paragraph', 'body-end'],
  ['tt-w03-a-after', 'table A.insertTable(2, 2, "After"), A followed by the empty paragraph', 'a-after'],
  ['tt-w04-b-before', 'table B.insertTable(2, 2, "Before"), B preceded by the empty paragraph', 'b-before'],
  ['tt-w05-b-after', 'table B.insertTable(2, 2, "After"), B followed by the final paragraph', 'b-after'],
  ['tt-w06-delete-between', 'table A.getParagraphAfter().delete(): the only paragraph between A and B, empty', 'delete-between'],
  ['tt-w07-insert-html', 'body.insertHtml of two adjacent <table>s at the End', 'html'],
  ['tt-w08-insert-ooxml', 'body.insertOoxml of a package holding two touching tables of one style at the End', 'ooxml'],
].map(([name, about, op]) => [name, about, TEMPLATE, op]);

export const JOBS = [...READS, ...WRITES];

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

// The text of an element's w:t descendants.
const textOf = (el) => Array.from(el.getElementsByTagNameNS(W, 't')).map((t) => t.textContent).join('');

// The body's blocks as getOoxml() gives them: a table as its row count and first cell's text, a paragraph as its text,
// anything else by its name.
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
      return { tbl: rows.length, first: rows.length > 0 ? textOf(rows[0]).slice(0, 20) : '' };
    }
    if (n.namespaceURI === W && n.localName === 'p') return { p: textOf(n).slice(0, 40) };
    return { other: n.localName };
  });
}

// What Office JS lists: the tables with their rows, nesting and values; the paragraphs with their table nesting; the blocks.
async function snapshot(context) {
  const r = {};
  try {
    const tables = context.document.body.tables;
    tables.load('items');
    await context.sync();
    r.tables = [];
    for (const t of tables.items) {
      r.tables.push({ rowCount: await read(context, t, 'rowCount'), nestingLevel: await read(context, t, 'nestingLevel'),
        values: await read(context, t, 'values') });
    }
  } catch (e) { r.tablesError = err(e); }
  try {
    const paragraphs = context.document.body.paragraphs;
    paragraphs.load('items/text,items/tableNestingLevel');
    await context.sync();
    r.paragraphs = paragraphs.items.map((p) => [p.tableNestingLevel, p.text]);
  } catch (e) { r.paragraphsError = err(e); }
  try { r.blocks = await blocks(context); } catch (e) { r.blocksError = err(e); }
  return r;
}

const VALUES = [['N1', 'N2'], ['N3', 'N4']];

// The job's one write.
async function operate(context, op) {
  const body = context.document.body;
  const tables = body.tables;
  tables.load('items');
  await context.sync();
  const [a, b] = tables.items;
  if (op === 'body-start') body.insertTable(2, 2, 'Start', VALUES);
  else if (op === 'body-end') body.insertTable(2, 2, 'End', VALUES);
  else if (op === 'a-after') a.insertTable(2, 2, 'After', VALUES);
  else if (op === 'b-before') b.insertTable(2, 2, 'Before', VALUES);
  else if (op === 'b-after') b.insertTable(2, 2, 'After', VALUES);
  else if (op === 'delete-between') a.getParagraphAfter().delete();
  else if (op === 'html') body.insertHtml(JOB.html, 'End');
  else if (op === 'ooxml') body.insertOoxml(JOB.ooxml, 'End');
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
export const scriptOf = ([name, about, input, op]) => `// core-ts touching tables check ${name} (CR-038 phase 0): ${about}. Office JS's body.tables, each table's rowCount, nestingLevel
// and values, the paragraphs' tableNestingLevel and the body's blocks from getOoxml()${op ? ', before and after the write' : ''}; Word then saves the copy
// (the job's formats). Built by docx4j-core-ts's test/touching-tables/build.mjs, 2026-12-14.
const out = document.getElementById('out');
document.getElementById('run').addEventListener('click', () => check().catch((e) => { out.value = String(e.stack || e); }));

const JOB = ${JSON.stringify({ name, about, input, op, ...(op === 'html' ? { html: HTML } : {}), ...(op === 'ooxml' ? { ooxml: OOXML } : {}) })};
${COMMON}`;

if (process.argv[1] && fileURLToPath(import.meta.url) === process.argv[1]) {
  const out = process.argv[2];
  if (!out || !existsSync(out) || readdirSync(out).length > 0) {
    console.error('usage: node test/touching-tables/build.mjs <an empty directory>');
    process.exit(1);
  }
  const tpl = await template();
  writeFileSync(join(out, TEMPLATE), tpl);
  const sha256 = (bytes) => createHash('sha256').update(bytes).digest('hex');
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
    put(`${name}/${input}`, input === TEMPLATE ? tpl : readFileSync(join(here, 'gold-w19', input)));
    put(`${name}/job.json`, strToU8(JSON.stringify({ verb: 'check', input, checkHtml: 'check.html', checkScript: 'check-script.js',
      formats: ['docx'], timeoutSeconds: 120 })));
  }
  writeFileSync(join(out, `${SET}.order.txt`), JOBS.map(([name]) => name).join('\n') + '\n');
  writeFileSync(join(out, `${SET}.sha256`), sums.join('\n') + '\n');
  console.log(`${TEMPLATE} ${sha256(tpl)}`);
  console.log(`${JOBS.length} jobs in ${SET}`);
}
