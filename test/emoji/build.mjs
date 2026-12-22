// CR-040's Office JS round, core-ts-emoji: what Office JS reads of an emoji Word writes as w16se:symEx (WD 0.104's REQ-601),
// and what its writes do to one, for the emoji port. This package's readers drop the emoji (Paragraph.text "[]" for
// Word's "[😀]"), its tracked changes read it as "" and a Range.delete over one leaves it in place (CR-034 section 8,
// against docx4j 2238db2f2 and d9ed3e000). Through the portfolio's Word bridge (the `check` verb, `formats: ["docx"]`),
// as CR-038's rounds were. Jason, 2026-12-22: "The emoji port: Run a short Office JS round then write the CR".
//
//   node test/emoji/build.mjs <an empty directory>
//
// writes the templates (the same bytes on every build, in any time zone) and the staging set: core-ts-emoji/<job>/
// (job.json, check.html, check-script.js and the job's input), with the order and sha256 files.
//
// Word writes an emoji as an mc:AlternateContent in the run: a w16se:symEx in an mc:Choice Requires="w16se", the character
// as w:t in the mc:Fallback, and the run's w:rFonts in an mc:AlternateContent of its own in the w:rPr (symex1's s03 save).
// The templates:
// - em-read.docx: Word's form; two codes in one Choice; a Fallback holding other text ("#"); two emoji in one paragraph;
//   an emoji as plain w:t in a Segoe UI Emoji run, no mc:AlternateContent (what a writer that knows no symEx writes);
//   and a paragraph "[]" for the inserts.
// - em-bare.docx: a w16se:symEx as a run's own child, no mc:AlternateContent (a program's form, which docx4j and
//   docx4j-python read; Word unmeasured). Its own template, in case Word refuses it.
// - em-tracked.docx: an inserted emoji; a deleted one in Word's form (Fallback w:delText, docx4j's symex5) and with its
//   Fallback w:t (what docx4j's and python's deleters wrote); a moved one; two insertions either side of an untracked one.
// Every job reads the body (text, each paragraph's text and code points, search, ranges, fonts, tracked changes and each
// paragraph's XML from getOoxml()); a job with a write reads it again after.
import { writeFileSync, mkdirSync, existsSync, readdirSync } from 'node:fs';
import { dirname, join } from 'node:path';
import { fileURLToPath } from 'node:url';
import { createHash } from 'node:crypto';
import { unzipSync, zipSync, strToU8 } from 'fflate';
import { WordprocessingMLPackage } from '../../dist/index.mjs';

const SET = 'core-ts-emoji';
// fflate writes the zip's local time fields, so the time is given in local fields and the bytes are the same in any zone
const MTIME = new Date(2026, 11, 22, 16);

// ------------------------------------------------------------------ the templates

const XML = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>';
const NS = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" '
  + 'xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" '
  + 'xmlns:w16se="http://schemas.microsoft.com/office/word/2015/wordml/symex" mc:Ignorable="w16se"';
const D = ' w:author="Probe A" w:date="2026-12-22T00:00:00Z"';
const FONTS = '<w:rFonts w:ascii="Segoe UI Emoji" w:eastAsia="Segoe UI Emoji" w:hAnsi="Segoe UI Emoji" w:cs="Segoe UI Emoji"/>';
/** Word's own run properties on an emoji run (symex1, s03's save). */
const RPR = `<w:rPr><mc:AlternateContent><mc:Choice Requires="w16se">${FONTS}</mc:Choice><mc:Fallback>${FONTS}</mc:Fallback></mc:AlternateContent></w:rPr>`;
const GRIN = '\u{1F600}';
const THUMB = '\u{1F44D}\u{1F3FD}';
const run = (text) => `<w:r><w:t xml:space="preserve">${text}</w:t></w:r>`;
const para = (text) => `<w:p>${run(text)}</w:p>`;
/** Word's emoji run: a w16se:symEx for each code, its Fallback a `tag` holding `fallback`. */
const emoji = (codes = '1F600', fallback = GRIN, tag = 't') => `<w:r>${RPR}<mc:AlternateContent><mc:Choice Requires="w16se">`
  + codes.split(' ').map((c) => `<w16se:symEx w16se:font="Segoe UI Emoji" w16se:char="${c}"/>`).join('')
  + `</mc:Choice><mc:Fallback><w:${tag}>${fallback}</w:${tag}></mc:Fallback></mc:AlternateContent></w:r>`;
const bracketed = (inner) => `<w:p>${run('[')}${inner}${run(']')}</w:p>`;
const PG = '<w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="708" w:footer="708" w:gutter="0"/>';
const documentOf = (name, blocks) => `${XML}<w:document ${NS}><w:body>${para(`core-ts emoji ${name}`)}${blocks}<w:sectPr>${PG}</w:sectPr></w:body></w:document>`;
const wrap = (kind, id, body) => `<w:${kind} w:id="${id}"${D}>${body}</w:${kind}>`;

/** Each template's paragraphs after its title. */
const TEMPLATES = {
  'em-read.docx': [
    bracketed(emoji()),
    bracketed(emoji('1F44D 1F3FD', THUMB)),
    bracketed(emoji('1F600', '#')),
    `<w:p>${run('a')}${emoji()}${run('b')}${emoji()}${run('c')}</w:p>`,
    bracketed(`<w:r><w:rPr>${FONTS}</w:rPr><w:t>${GRIN}</w:t></w:r>`),
    bracketed(''),
  ],
  'em-bare.docx': [
    bracketed('<w:r><w16se:symEx w16se:font="Segoe UI Emoji" w16se:char="1F600"/></w:r>'),
  ],
  'em-tracked.docx': [
    bracketed(wrap('ins', 1, emoji())),
    bracketed(wrap('del', 2, emoji('1F600', GRIN, 'delText'))),
    bracketed(wrap('del', 3, emoji())),
    bracketed(`<w:moveFromRangeStart w:id="4"${D} w:name="move1"/>${wrap('moveFrom', 5, emoji())}<w:moveFromRangeEnd w:id="4"/>`),
    bracketed(`<w:moveToRangeStart w:id="6"${D} w:name="move1"/>${wrap('moveTo', 7, emoji())}<w:moveToRangeEnd w:id="6"/>`),
    bracketed(`${wrap('ins', 8, run('a'))}${emoji()}${wrap('ins', 9, run('b'))}`),
  ],
};

let base;
/** A template's bytes: createPackage()'s parts, its main part the template's paragraphs. */
export async function templateOf(name) {
  base ??= unzipSync(await (await WordprocessingMLPackage.createPackage()).save());
  return zipSync({ ...base, 'word/document.xml': strToU8(documentOf(name, TEMPLATES[name].join(''))) }, { mtime: MTIME });
}

// ------------------------------------------------------------------ the jobs

/** [name, about, input, op]. Paragraph numbers count from 0, the title paragraph 0. */
export const JOBS = [
  ['e01-read', "Word's emoji forms read: text, search, ranges, fonts and getOoxml", 'em-read.docx', null],
  ['e02-bare', 'a w16se:symEx as a run\'s own child, no mc:AlternateContent, read', 'em-bare.docx', null],
  ['e03-tracked', 'an inserted, deleted (w:delText and w:t Fallbacks), moved emoji, and an untracked one between two insertions: the tracked changes', 'em-tracked.docx', null],
  ['e04-delete', 'paragraph 1 "[😀]": the range from "[" to "]" deleted, tracking off', 'em-read.docx', 'delete-span'],
  ['e05-delete-tracked', 'paragraph 1 "[😀]": the range from "[" to "]" deleted, tracking on', 'em-read.docx', 'delete-span-tracked'],
  ['e06-delete-emoji-tracked', 'paragraph 1: search("😀")\'s first range deleted, tracking on', 'em-read.docx', 'delete-emoji-tracked'],
  ['e07-replace-emoji', 'paragraph 1: search("😀")\'s first range replaced by "x", tracking off', 'em-read.docx', 'replace-emoji'],
  ['e08-reject-all', 'every tracked change rejected', 'em-tracked.docx', 'reject-all'],
  ['e09-accept-all', 'every tracked change accepted', 'em-tracked.docx', 'accept-all'],
  ['e10-insert', 'paragraph 6 "[]": insertText("😀") after "[", tracking off', 'em-read.docx', 'insert'],
  ['e11-insert-tracked', 'paragraph 6 "[]": insertText("😀") after "[", tracking on', 'em-read.docx', 'insert-tracked'],
  ['e12-bold-span', 'paragraph 1 "[😀]": the range from "[" to "]" made bold, tracking off', 'em-read.docx', 'bold-span'],
];

const CHECK_HTML = '<button id="run">Run the check</button>\n<p>Copy this back:</p>\n'
  + '<textarea id="out" rows="30" style="width: 100%; font-family: monospace;"></textarea>\n';

const COMMON = String.raw`
const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const PKG = 'http://schemas.microsoft.com/office/2006/xmlPackage';
const GRIN = '\u{1F600}';
const THUMB = '\u{1F44D}\u{1F3FD}';
const err = (e) => ({ name: e && e.name, code: e && e.code, message: String((e && e.message) || e),
  debugInfo: e && e.debugInfo ? { code: e.debugInfo.code, message: e.debugInfo.message, errorLocation: e.debugInfo.errorLocation } : undefined });
const codes = (s) => (typeof s === 'string' ? Array.from(s).map((c) => c.codePointAt(0).toString(16).toUpperCase()) : null);

// One property read in a sync of its own, so that one refusal doesn't hide the rest.
async function read(context, object, property) {
  try { object.load(property); await context.sync(); return { value: object[property] }; } catch (e) { return { error: err(e) }; }
}

// The items of a collection, or an error where loading it fails.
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

// What a search finds in the body: each range's text, its paragraph's text, and its font's name.
async function search(context, query, options) {
  try {
    const out = [];
    for (const r of await items(context, context.document.body.search(query, options || {}))) {
      out.push({ text: await textOf(context, r), font: await read(context, r.font, 'name') });
    }
    return { count: out.length, ranges: out };
  } catch (e) { return { error: err(e) }; }
}

// The range from the first "[" to the first "]" in paragraph n.
async function bracketRange(context, n) {
  const p = (await items(context, context.document.body.paragraphs))[n];
  const open = p.search('[', { matchCase: true }).getFirst();
  const close = p.search(']', { matchCase: true }).getFirst();
  return open.expandTo(close);
}

// What Office JS reads of the body.
async function snapshot(context) {
  const r = {};
  r.bodyText = await textOf(context, context.document.body);
  try {
    r.paragraphs = [];
    for (const p of await items(context, context.document.body.paragraphs)) {
      r.paragraphs.push({ text: await textOf(context, p), whole: await textOf(context, p.getRange('Whole')) });
    }
  } catch (e) { r.paragraphsError = err(e); }
  try {
    r.trackedChanges = [];
    for (const c of await items(context, context.document.body.getTrackedChanges())) {
      r.trackedChanges.push({ type: await read(context, c, 'type'), text: await textOf(context, c), author: await read(context, c, 'author') });
    }
  } catch (e) { r.trackedChangesError = err(e); }
  r.search = { grin: await search(context, GRIN), thumb: await search(context, THUMB), hash: await search(context, '#'),
    wildcard: await search(context, '\\[?\\]', { matchWildcards: true }) };
  try {
    const range = await bracketRange(context, 1);
    r.bracketRange = { text: await textOf(context, range), font: await read(context, range.font, 'name') };
  } catch (e) { r.bracketRangeError = err(e); }
  try { r.xml = await paragraphXml(context); } catch (e) { r.xmlError = err(e); }
  return r;
}

// The job's one write.
async function operate(context, op) {
  const doc = context.document;
  if (op.endsWith('-tracked')) { doc.changeTrackingMode = 'TrackAll'; await context.sync(); }
  const body = doc.body;
  if (op === 'delete-span' || op === 'delete-span-tracked') (await bracketRange(context, 1)).delete();
  else if (op === 'delete-emoji-tracked' || op === 'replace-emoji') {
    const p = (await items(context, body.paragraphs))[1];
    const hits = await items(context, p.search(GRIN));
    if (!hits.length) throw new Error('no hit for the emoji in paragraph 1');
    if (op === 'replace-emoji') hits[0].insertText('x', 'Replace'); else hits[0].delete();
  } else if (op === 'reject-all') body.getTrackedChanges().rejectAll();
  else if (op === 'accept-all') body.getTrackedChanges().acceptAll();
  else if (op === 'insert' || op === 'insert-tracked') {
    const p = (await items(context, body.paragraphs))[6];
    p.search('[', { matchCase: true }).getFirst().insertText(GRIN, 'After');
  } else if (op === 'bold-span') (await bracketRange(context, 1)).font.bold = true;
  else throw new Error('op: ' + op);
  await context.sync();
}

async function check() {
  const report = { job: JOB.name, about: JOB.about, input: JOB.input, host: Office.context.diagnostics, op: JOB.op,
    before: null, done: null, after: null, errors: {} };
  await Word.run(async (context) => {
    try { report.changeTrackingMode = await read(context, context.document, 'changeTrackingMode'); } catch (e) { report.errors.mode = err(e); }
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
export const scriptOf = ([name, about, input, op]) => `// core-ts emoji check ${name} (CR-040): ${about}. Office JS's body text, each paragraph's text and code points, search for
// the emoji, the range from "[" to "]" in paragraph 1, the fonts, the tracked changes and each paragraph's XML from
// getOoxml()${op ? ', before and after the write' : ''}; Word then saves the copy (the job's formats). Built by docx4j-core-ts's
// test/emoji/build.mjs, 2026-12-22.
const out = document.getElementById('out');
document.getElementById('run').addEventListener('click', () => check().catch((e) => { out.value = String(e.stack || e); }));

const JOB = ${JSON.stringify({ name, about, input, op })};
${COMMON}`;

/** A job's input: a template built here. */
export const inputOf = (input) => templateOf(input);

if (process.argv[1] && fileURLToPath(import.meta.url) === process.argv[1]) {
  const out = process.argv[2];
  if (!out || !existsSync(out) || readdirSync(out).length > 0) {
    console.error('usage: node test/emoji/build.mjs <an empty directory>');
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
