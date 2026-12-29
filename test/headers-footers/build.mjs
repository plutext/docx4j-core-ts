// CR-002 section 69's Office JS round, core-ts-headers: what Word 365's section.getHeader and getFooter give and write, through
// the portfolio's Word bridge (the `check` verb, with `formats: ["docx"]` so Word saves the copy after the script's answer).
//   node test/headers-footers/build.mjs test/table-shading/base/shd1-style-forms-word365.docx <an empty directory>
// The base is the one core-ts-table-shading used (Word 365's own save, compatibility mode 15). Its document.xml is replaced and
// headers and footers are added; every other part is kept as Word wrote it, but settings.xml, given w:evenAndOddHeaders where a
// template asks for it. Writes the templates and the staging set: core-ts-headers/<job>/ (job.json, check.html, check-script.js,
// the job's template), the order and sha256 files. Purpose-built throughout: no corpus document.
import { readFileSync, writeFileSync, mkdirSync, existsSync, readdirSync } from 'node:fs';
import { join } from 'node:path';
import { createHash } from 'node:crypto';
import { unzipSync, zipSync, strFromU8, strToU8 } from 'fflate';

const [base, out] = process.argv.slice(2);
if (!base || !out || !existsSync(out) || readdirSync(out).length > 0) {
  console.error('usage: node test/headers-footers/build.mjs <base.docx> <an empty directory>');
  process.exit(1);
}
const SET = 'core-ts-headers';

// ------------------------------------------------------------------ the templates

const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const baseParts = unzipSync(readFileSync(base));
const baseDocument = strFromU8(baseParts['word/document.xml']);
const ROOT = baseDocument.match(/^[\s\S]*?<w:document\b[^>]*>/)[0];
const PAGE = '<w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="708" w:footer="708" w:gutter="0"/><w:cols w:space="708"/><w:docGrid w:linePitch="360"/>';
if (/<w:(?:header|footer)Reference\b/.test(baseDocument) || /evenAndOddHeaders/.test(strFromU8(baseParts['word/settings.xml']))) throw new Error('the base has headers of its own');

const para = (text, pPr = '') => `<w:p>${pPr}<w:r><w:t xml:space="preserve">${text}</w:t></w:r></w:p>`;

/**
 * A template: `sections`, each { text, titlePg, refs } with refs a list of [kind, type, text], kind 'header' or 'footer', type
 * 'default', 'first' or 'even'; `even` for w:evenAndOddHeaders. Each reference has a part of its own. A section's last paragraph
 * holds its break; the last section's properties are the body's.
 */
function template(sections, { even = false } = {}) {
  const parts = { ...baseParts };
  const count = { header: 0, footer: 0 };
  let rels = '';
  let types = '';
  let body = '';
  sections.forEach(({ text, titlePg = false, refs = [] }, i) => {
    const references = refs.map(([kind, type, words]) => {
      const file = `${kind}${++count[kind]}.xml`;
      const id = `rIdHF${count.header + count.footer}`;
      const local = kind === 'header' ? 'hdr' : 'ftr';
      parts[`word/${file}`] = strToU8(`<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<w:${local} xmlns:w="${W}" xmlns:r="${R}">${para(words)}</w:${local}>`);
      rels += `<Relationship Id="${id}" Type="${R}/${kind}" Target="${file}"/>`;
      types += `<Override PartName="/word/${file}" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.${kind}+xml"/>`;
      return `<w:${kind}Reference w:type="${type}" r:id="${id}"/>`;
    }).join('');
    const pgSz = PAGE.replace('<w:docGrid', `${titlePg ? '<w:titlePg/>' : ''}<w:docGrid`);
    const sectPr = `<w:sectPr>${references}${pgSz}</w:sectPr>`;
    body += para(`${text} first paragraph`);
    body += i === sections.length - 1 ? para(`${text} last paragraph`) + sectPr : para(`${text} last paragraph`, `<w:pPr>${sectPr}</w:pPr>`);
  });
  const edit = (name, fn) => { parts[name] = strToU8(fn(strFromU8(parts[name]))); };
  parts['word/document.xml'] = strToU8(`${ROOT}<w:body>${body}</w:body></w:document>`);
  edit('word/_rels/document.xml.rels', (s) => s.replace('</Relationships>', `${rels}</Relationships>`));
  edit('[Content_Types].xml', (s) => s.replace('</Types>', `${types}</Types>`));
  // CT_Settings' order: w:evenAndOddHeaders comes after w:defaultTabStop and before w:characterSpacingControl
  if (even) {
    edit('word/settings.xml', (s) => {
      if (!s.includes('<w:characterSpacingControl')) throw new Error('no w:characterSpacingControl in the base\'s settings');
      return s.replace('<w:characterSpacingControl', '<w:evenAndOddHeaders/><w:characterSpacingControl');
    });
  }
  // a local time: fflate writes a zip's times by the local clock, so this one gives the same bytes in any time zone
  return zipSync(parts, { level: 6, mtime: new Date(2026, 11, 29) });
}

const TYPES = ['default', 'first', 'even'];
const own = (tag) => [...TYPES.map((t) => ['header', t, `${tag} header ${t}`]), ...TYPES.map((t) => ['footer', t, `${tag} footer ${t}`])];
const TEMPLATES = {
  // one section with no header or footer, and neither switch
  'hf-none.docx': template([{ text: 'S1' }]),
  // two sections, neither with a header or footer
  'hf-none-two.docx': template([{ text: 'S1' }, { text: 'S2' }]),
  // three sections: the first with a default header and footer, the second with none, so inheriting, the third with a header only
  'hf-inherit.docx': template([
    { text: 'S1', refs: [['header', 'default', 'S1 header'], ['footer', 'default', 'S1 footer']] },
    { text: 'S2' },
    { text: 'S3', refs: [['header', 'default', 'S3 header']] }]),
  // every type, and both switches on
  'hf-types.docx': template([{ text: 'S1', titlePg: true, refs: own('S1') }], { even: true }),
  // every type, and neither switch: the first-page and even-page ones are stored and not shown
  'hf-stored.docx': template([{ text: 'S1', refs: own('S1') }]),
};

// ------------------------------------------------------------------ the jobs

// A step names its section (0-based), `part` ('Header' or 'Footer'), `type` (Office JS's), and what to call on the body: `call`, a
// member name and its arguments. `track` turns change tracking on first. Every job reads every section's headers and footers
// before and after, but where `read` is false: then nothing is read, so that a write is the first thing to touch the header.
const step = (section, part, type, ...call) => ({ section, part, type, call });
const JOBS = [
  ['h00-control', 'hf-none.docx', 'nothing asked of the sections at all: the control for h02', { bare: true, read: false, steps: [] }],
  ['h01-read-none', 'hf-none.docx', 'every header and footer read where there is none, nothing written: does reading make one?', { steps: [] }],
  ['h02-untouched', 'hf-none.docx', 'the sections alone read, no header or footer asked for: the control for h01', { read: false, steps: [] }],
  ['h03-primary', 'hf-none.docx', 'a Primary header and footer written where there is none', { read: false, steps: [
    step(0, 'Header', 'Primary', 'insertParagraph', 'NEW header', 'End'), step(0, 'Footer', 'Primary', 'insertText', 'NEW footer', 'Start')] }],
  ['h04-first', 'hf-none.docx', 'a FirstPage header written with w:titlePg off: is it switched on?', { read: false, steps: [
    step(0, 'Header', 'FirstPage', 'insertParagraph', 'NEW first', 'End')] }],
  ['h05-even', 'hf-none.docx', 'an EvenPages header written with w:evenAndOddHeaders off: is it switched on?', { read: false, steps: [
    step(0, 'Header', 'EvenPages', 'insertParagraph', 'NEW even', 'End')] }],
  ['h06-inherit-read', 'hf-inherit.docx', 'three sections read: what an inheriting section gives', { steps: [] }],
  ['h07-inherit-write', 'hf-inherit.docx', "the second section's inherited header written: whose changes?", { read: false, steps: [
    step(1, 'Header', 'Primary', 'insertParagraph', 'WROTE S2', 'End')] }],
  ['h08-inherit-write-far', 'hf-inherit.docx', "the third section's footer, inherited through the second, and a FirstPage header no section has", { read: false, steps: [
    step(2, 'Footer', 'Primary', 'insertParagraph', 'WROTE S3 footer', 'End'), step(2, 'Header', 'FirstPage', 'insertParagraph', 'WROTE S3 first', 'End')] }],
  ['h09-none-two', 'hf-none-two.docx', "the second of two sections with no header written: does the first get one?", { read: false, steps: [
    step(1, 'Header', 'Primary', 'insertParagraph', 'WROTE S2', 'End')] }],
  ['h10-types-read', 'hf-types.docx', 'every type read, both switches on', { steps: [] }],
  ['h11-stored-read', 'hf-stored.docx', 'every type read, neither switch on: is a stored first-page header given?', { steps: [] }],
  ['h12-stored-write', 'hf-stored.docx', 'a stored FirstPage header and EvenPages footer written, neither switch on', { read: false, steps: [
    step(0, 'Header', 'FirstPage', 'insertParagraph', 'WROTE first', 'End'), step(0, 'Footer', 'EvenPages', 'insertParagraph', 'WROTE even', 'End')] }],
  ['h13-clear', 'hf-inherit.docx', "the first section's header cleared, and its footer replaced", { steps: [
    step(0, 'Header', 'Primary', 'clear'), step(0, 'Footer', 'Primary', 'insertText', 'REPLACED', 'Replace')] }],
  ['h14-tracked', 'hf-none.docx', 'a header and footer written where there is none, change tracking on', { track: true, read: false, steps: [
    step(0, 'Header', 'Primary', 'insertParagraph', 'TRACKED header', 'End'), step(0, 'Footer', 'Primary', 'insertText', 'TRACKED footer', 'Start')] }],
  ['h15-tracked-inherit', 'hf-inherit.docx', "an inherited header written, change tracking on", { track: true, read: false, steps: [
    step(1, 'Header', 'Primary', 'insertParagraph', 'TRACKED S2', 'End')] }],
  ['h16-types-names', 'hf-types.docx', 'the type given in other spellings, and none', { read: false, names: ['primary', 'firstPage', 'PRIMARY', 'First', 'Default', '', null], steps: [] }],
];

const CHECK_HTML = '<button id="run">Run the check</button>\n<p>Copy this back:</p>\n'
  + '<textarea id="out" rows="30" style="width: 100%; font-family: monospace;"></textarea>\n';

const COMMON = String.raw`
const TYPES = ['Primary', 'FirstPage', 'EvenPages'];
const err = (e) => ({ name: e && e.name, code: e && e.code, message: String((e && e.message) || e),
  debugInfo: e && e.debugInfo ? { code: e.debugInfo.code, message: e.debugInfo.message, errorLocation: e.debugInfo.errorLocation } : undefined });

// Something asked of Word in a sync of its own, so that one refusal doesn't hide the rest.
async function attempt(context, fn) {
  try { return { value: await fn() }; } catch (e) { return { error: err(e) }; }
}
const property = (context, object, name) => attempt(context, async () => { object.load(name); await context.sync(); return object[name]; });

async function sectionsOf(context) {
  const sections = context.document.sections;
  sections.load('items');
  await context.sync();
  return sections.items;
}

const paragraphsOf = (context, body) => attempt(context, async () => {
  body.paragraphs.load('items/text,items/style,items/isListItem');
  await context.sync();
  return body.paragraphs.items.map((p) => ({ text: p.text, style: p.style }));
});

// One body as Office JS gives it: a section's own, a header or a footer.
async function readBody(context, body) {
  return { text: await property(context, body, 'text'), type: await property(context, body, 'type'), style: await property(context, body, 'style'),
    paragraphs: await paragraphsOf(context, body) };
}

// The sections themselves, no header or footer asked for.
async function readSections(context) {
  const result = [];
  for (const section of await sectionsOf(context)) {
    const r = { body: await readBody(context, section.body) };
    r.pageSetup = await attempt(context, async () => {
      section.pageSetup.load('differentFirstPageHeaderFooter,oddAndEvenPagesHeaderFooter');
      await context.sync();
      return { first: section.pageSetup.differentFirstPageHeaderFooter, oddAndEven: section.pageSetup.oddAndEvenPagesHeaderFooter };
    });
    r.next = await attempt(context, async () => {
      const next = section.getNextOrNullObject();
      next.load('isNullObject');
      await context.sync();
      return next.isNullObject ? null : 'a section';
    });
    r.nextThrows = await attempt(context, async () => { const next = section.getNext(); next.body.load('text'); await context.sync(); return next.body.text; });
    result.push(r);
  }
  return result;
}

// Every section's headers and footers, one at a time.
async function readHeaders(context) {
  const result = [];
  for (const section of await sectionsOf(context)) {
    const r = {};
    for (const part of ['Header', 'Footer']) {
      r[part] = {};
      for (const type of TYPES) {
        const got = await attempt(context, async () => { const body = section['get' + part](type); await context.sync(); return body; });
        r[part][type] = got.error ? got : await readBody(context, got.value);
      }
    }
    result.push(r);
  }
  return result;
}

async function check() {
  const report = { job: JOB.name, about: JOB.about, host: Office.context.diagnostics, track: !!JOB.track, sections: null, before: null, names: [],
    steps: [], after: null, sectionsAfter: null, bodyText: null, errors: {} };
  await Word.run(async (context) => {
    const keep = async (key, fn) => { try { report[key] = await fn(); } catch (e) { report.errors[key] = err(e); } };
    if (!JOB.bare) await keep('sections', () => readSections(context));
    if (JOB.read !== false) await keep('before', () => readHeaders(context));
    if (JOB.track) {
      await keep('trackingMode', async () => {
        context.document.changeTrackingMode = 'TrackAll';
        context.document.load('changeTrackingMode');
        await context.sync();
        return context.document.changeTrackingMode;
      });
    }
    for (const name of JOB.names || []) {
      report.names.push({ name, header: await attempt(context, async () => {
        const body = (await sectionsOf(context))[0].getHeader(name);
        body.load('text');
        await context.sync();
        return body.text;
      }) });
    }
    for (const s of JOB.steps) {
      const r = { step: s };
      try {
        const body = (await sectionsOf(context))[s.section]['get' + s.part](s.type);
        const [member, ...args] = s.call;
        body[member](...args);
        await context.sync();
        r.done = true;
        if (JOB.readAfter !== false) r.readBack = await readBody(context, body);
      } catch (e) { r.error = err(e); }
      report.steps.push(r);
    }
    // the headers are read again only where the job wrote, so that a control's save shows what reading alone does
    if (JOB.steps.length > 0 && JOB.readAfter !== false) await keep('after', () => readHeaders(context));
    if (!JOB.bare) await keep('sectionsAfter', () => readSections(context));
    await keep('bodyText', async () => { context.document.body.load('text'); await context.sync(); return context.document.body.text; });
  });
  out.value = JSON.stringify(report, null, 1);
}
`;

// Each writing job has a twin that reads nothing afterwards (`w`), so that its save shows the write alone: h01 against h02 says
// whether reading a header makes one, and a reading after a write would hide that in every other job.
const TWINS = ['h03-primary', 'h04-first', 'h05-even', 'h07-inherit-write', 'h09-none-two'];
const ALL = JOBS.flatMap(([name, input, about, job]) => {
  const whole = { name, input, about, ...job };
  return TWINS.includes(name) ? [whole, { ...whole, name: `${name}-w`, about: `${about} (the write alone, nothing read after)`, readAfter: false }] : [whole];
});

const scriptOf = ({ input, ...job }) => `// core-ts headers and footers check ${job.name} (CR-002 section 69): ${job.about}
// Office JS's section.getHeader and getFooter on ${input}; Word then saves the copy (the job's formats).
// Built by docx4j-core-ts's test/headers-footers/build.mjs, 2026-12-29.
const out = document.getElementById('out');
document.getElementById('run').addEventListener('click', () => check().catch((e) => { out.value = String(e.stack || e); }));

const JOB = ${JSON.stringify(job)};
${COMMON}`;

const sums = [];
const sha = (bytes) => createHash('sha256').update(bytes).digest('hex');
const put = (rel, bytes) => {
  const path = join(out, SET, rel);
  mkdirSync(join(path, '..'), { recursive: true });
  writeFileSync(path, bytes);
  sums.push(`${sha(bytes)}  ${SET}/${rel}`);
};
for (const [name, bytes] of Object.entries(TEMPLATES)) {
  writeFileSync(join(out, name), bytes);
  console.log(`${name} ${sha(bytes)}`);
}
for (const job of ALL) {
  put(`${job.name}/check.html`, strToU8(CHECK_HTML));
  put(`${job.name}/check-script.js`, strToU8(scriptOf(job)));
  put(`${job.name}/${job.input}`, TEMPLATES[job.input]);
  put(`${job.name}/job.json`, strToU8(JSON.stringify({ verb: 'check', input: job.input, checkHtml: 'check.html', checkScript: 'check-script.js',
    formats: ['docx'], timeoutSeconds: 120 })));
}
writeFileSync(join(out, `${SET}.order.txt`), ALL.map(({ name }) => name).join('\n') + '\n');
writeFileSync(join(out, `${SET}.sha256`), sums.join('\n') + '\n');
console.log(`${ALL.length} jobs in ${SET}`);
