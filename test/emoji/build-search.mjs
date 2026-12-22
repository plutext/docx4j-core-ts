// CR-040 D7 (a): the Office JS round core-ts-emoji-search. Phase 0 (build.mjs, results/) found that Office JS reads each
// w16se:symEx as the two characters "12", as it reads a w:sym as "(". What a search for "12", "1" or "2" finds there, and
// what a delete of each hit does to the emoji, decides how this package's search and writers treat those two units
// (CR-040 section 5, D7). Through the portfolio's Word bridge (the `check` verb, `formats: ["docx"]`), as phase 0 was.
// Jason, 2026-12-22: "CR-040's decisions as recommended; commit" (D7 (a)) and "implement CR-040".
//
//   node test/emoji/build-search.mjs <an empty directory>
//
// writes the template (build.mjs's em-read.docx, the same bytes) and the staging set: core-ts-emoji-search/<job>/ (job.json,
// check.html, check-script.js and the job's input), with the order and sha256 files.
//
// Every job reads the body's text, each paragraph's text, and the hits of search("12"), search("1"), search("2") and
// search("21") over the body (each hit's text, code points, font name and paragraph's text); then it deletes every hit of
// its own query in paragraph 1 ("[😀]" in Word's form), tracking off, reads the same again with each paragraph's XML from
// getOoxml(), and Word saves the copy.
import { writeFileSync, mkdirSync, existsSync, readdirSync } from 'node:fs';
import { dirname, join } from 'node:path';
import { fileURLToPath } from 'node:url';
import { createHash } from 'node:crypto';
import { strToU8 } from 'fflate';
import { templateOf } from './build.mjs';

const SET = 'core-ts-emoji-search';
const INPUT = 'em-read.docx';

/** [name, about, query]. */
export const JOBS = [
  ['s01-search-12', 'paragraph 1 "[😀]" in Word\'s form: every hit of search("12") deleted, tracking off', '12'],
  ['s02-search-1', 'paragraph 1 "[😀]" in Word\'s form: every hit of search("1") deleted, tracking off', '1'],
  ['s03-search-2', 'paragraph 1 "[😀]" in Word\'s form: every hit of search("2") deleted, tracking off', '2'],
];

const CHECK_HTML = '<button id="run">Run the check</button>\n<p>Copy this back:</p>\n'
  + '<textarea id="out" rows="30" style="width: 100%; font-family: monospace;"></textarea>\n';

const COMMON = String.raw`
const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const PKG = 'http://schemas.microsoft.com/office/2006/xmlPackage';
const QUERIES = ['12', '1', '2', '21'];
const err = (e) => ({ name: e && e.name, code: e && e.code, message: String((e && e.message) || e),
  debugInfo: e && e.debugInfo ? { code: e.debugInfo.code, message: e.debugInfo.message, errorLocation: e.debugInfo.errorLocation } : undefined });
const codes = (s) => (typeof s === 'string' ? Array.from(s).map((c) => c.codePointAt(0).toString(16).toUpperCase()) : null);

// One property read in a sync of its own, so that one refusal doesn't hide the rest.
async function read(context, object, property) {
  try { object.load(property); await context.sync(); return { value: object[property] }; } catch (e) { return { error: err(e) }; }
}

async function items(context, collection) {
  collection.load('items');
  await context.sync();
  return collection.items;
}

// A text read with its UTF-16 length and code points.
async function textOf(context, object) {
  const r = await read(context, object, 'text');
  if ('value' in r) { r.length = r.value.length; r.codes = codes(r.value); }
  return r;
}

// Each paragraph's XML in the main part getOoxml() gives, its namespace declarations left out.
async function paragraphXml(context) {
  const flat = context.document.body.getOoxml();
  await context.sync();
  const doc = new DOMParser().parseFromString(flat.value, 'application/xml');
  const main = Array.from(doc.getElementsByTagNameNS(PKG, 'part')).find((p) => p.getAttribute('pkg:name') === '/word/document.xml');
  const body = main && main.getElementsByTagNameNS(W, 'body')[0];
  if (!body) return null;
  return Array.from(body.childNodes).filter((n) => n.nodeType === 1 && n.localName === 'p')
    .map((p) => new XMLSerializer().serializeToString(p).replace(/ xmlns:\w+="[^"]*"/g, ''));
}

// What a search finds in the body: each range's text, its font's name and its paragraph's text.
async function search(context, query) {
  try {
    const out = [];
    for (const r of await items(context, context.document.body.search(query, { matchCase: true }))) {
      out.push({ text: await textOf(context, r), font: await read(context, r.font, 'name'),
        paragraph: await textOf(context, r.paragraphs.getFirst()) });
    }
    return { count: out.length, ranges: out };
  } catch (e) { return { error: err(e) }; }
}

// What Office JS reads of the body.
async function snapshot(context, withXml) {
  const r = {};
  r.bodyText = await textOf(context, context.document.body);
  try {
    r.paragraphs = [];
    for (const p of await items(context, context.document.body.paragraphs)) r.paragraphs.push(await textOf(context, p));
  } catch (e) { r.paragraphsError = err(e); }
  r.search = {};
  for (const q of QUERIES) r.search[q] = await search(context, q);
  if (withXml) { try { r.xml = await paragraphXml(context); } catch (e) { r.xmlError = err(e); } }
  return r;
}

// The job's one write: every hit of its query in paragraph 1 deleted.
async function operate(context, report) {
  const p = (await items(context, context.document.body.paragraphs))[1];
  const hits = await items(context, p.search(JOB.query, { matchCase: true }));
  report.hits = hits.length;
  if (!hits.length) throw new Error('no hit for ' + JSON.stringify(JOB.query) + ' in paragraph 1');
  for (const h of hits) h.delete();
  await context.sync();
}

async function check() {
  const report = { job: JOB.name, about: JOB.about, input: JOB.input, host: Office.context.diagnostics, query: JOB.query,
    before: null, hits: null, done: null, after: null, errors: {} };
  await Word.run(async (context) => {
    try { report.changeTrackingMode = await read(context, context.document, 'changeTrackingMode'); } catch (e) { report.errors.mode = err(e); }
    try { report.before = await snapshot(context, false); } catch (e) { report.errors.before = err(e); }
    try { await operate(context, report); report.done = true; } catch (e) { report.done = false; report.errors.op = err(e); }
    try { report.after = await snapshot(context, true); } catch (e) { report.errors.after = err(e); }
  });
  out.value = JSON.stringify(report, null, 1);
}
`;

/** A job's script: the page's JOB and the common code. */
export const scriptOf = ([name, about, query]) => `// core-ts emoji search check ${name} (CR-040 D7): ${about}. Office JS's body text, each paragraph's text and code
// points, and the hits of search("12"), "1", "2" and "21" over the body, before and after the delete, and each paragraph's
// XML from getOoxml() after it; Word then saves the copy (the job's formats). Built by docx4j-core-ts's
// test/emoji/build-search.mjs, 2026-12-22.
const out = document.getElementById('out');
document.getElementById('run').addEventListener('click', () => check().catch((e) => { out.value = String(e.stack || e); }));

const JOB = ${JSON.stringify({ name, about, input: INPUT, query })};
${COMMON}`;

/** A job's input: build.mjs's template. */
export const inputOf = () => templateOf(INPUT);

if (process.argv[1] && fileURLToPath(import.meta.url) === process.argv[1]) {
  const out = process.argv[2];
  if (!out || !existsSync(out) || readdirSync(out).length > 0) {
    console.error('usage: node test/emoji/build-search.mjs <an empty directory>');
    process.exit(1);
  }
  const sha256 = (bytes) => createHash('sha256').update(bytes).digest('hex');
  const input = await inputOf();
  writeFileSync(join(out, INPUT), input);
  console.log(`${INPUT} ${sha256(input)}`);
  const sums = [];
  const put = (rel, bytes) => {
    mkdirSync(dirname(join(out, SET, rel)), { recursive: true });
    writeFileSync(join(out, SET, rel), bytes);
    sums.push(`${sha256(bytes)}  ${SET}/${rel}`);
  };
  for (const job of JOBS) {
    const [name] = job;
    put(`${name}/check.html`, strToU8(CHECK_HTML));
    put(`${name}/check-script.js`, strToU8(scriptOf(job)));
    put(`${name}/${INPUT}`, input);
    put(`${name}/job.json`, strToU8(JSON.stringify({ verb: 'check', input: INPUT, checkHtml: 'check.html', checkScript: 'check-script.js',
      formats: ['docx'], timeoutSeconds: 180 })));
  }
  writeFileSync(join(out, `${SET}.order.txt`), JOBS.map(([name]) => name).join('\n') + '\n');
  writeFileSync(join(out, `${SET}.sha256`), sums.join('\n') + '\n');
  console.log(`${JOBS.length} jobs in ${SET}`);
}
