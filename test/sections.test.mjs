// CR-002 section 69: Office JS's sections, getHeader and getFooter, held to Word 365. test/headers-footers/ has the
// portfolio's bridge round core-ts-headers: build.mjs writes every input and script (results/core-ts-headers.sha256 is what
// Word was given), and results/ is what Word answered and saved, copied unedited with a SHA-1 manifest. Each job's own script
// runs here through the Word shim on the same template, and its report and its save are held to Word's.
import { test, before, after } from 'node:test';
import assert from 'node:assert/strict';
import { readFileSync, mkdtempSync, rmSync, existsSync } from 'node:fs';
import { createHash } from 'node:crypto';
import { execFileSync } from 'node:child_process';
import { fileURLToPath } from 'node:url';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { unzipSync, zipSync, strFromU8, strToU8 } from 'fflate';
import { WordprocessingMLPackage, parseXml } from '../dist/index.mjs';
import { Word } from '../dist/office-js/index.mjs';

const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const here = new URL('./headers-footers/', import.meta.url);
const result = (name) => readFileSync(new URL(`results/${name}`, here));
const JOBS = ['h00-control', 'h01-read-none', 'h02-untouched', 'h03-primary', 'h03-primary-w', 'h04-first', 'h04-first-w', 'h05-even', 'h05-even-w',
  'h06-inherit-read', 'h07-inherit-write', 'h07-inherit-write-w', 'h08-inherit-write-far', 'h09-none-two', 'h09-none-two-w', 'h10-types-read',
  'h11-stored-read', 'h12-stored-write', 'h13-clear', 'h14-tracked', 'h15-tracked-inherit', 'h16-types-names'];
const TYPES = ['Primary', 'FirstPage', 'EvenPages'];

let set;   // the round as build.mjs writes it
before(() => {
  set = mkdtempSync(join(tmpdir(), 'core-ts-headers-'));
  execFileSync(process.execPath, [fileURLToPath(new URL('build.mjs', here)), fileURLToPath(new URL('./table-shading/base/shd1-style-forms-word365.docx', import.meta.url)), set]);
});
after(() => rmSync(set, { recursive: true, force: true }));

const template = (name) => new Uint8Array(readFileSync(join(set, name)));
const load = (name) => WordprocessingMLPackage.load(template(name));
const inputOf = (job) => JSON.parse(readFileSync(join(set, 'core-ts-headers', job, 'job.json'), 'utf8')).input;

/** A job's own script run through the Word shim: its report, and the package after it. */
async function runJob(job) {
  const pkg = await load(inputOf(job));
  let click;
  const out = { value: '' };
  const document = { getElementById: (id) => (id === 'out' ? out : { addEventListener: (_, f) => { click = f; } }) };
  new Function('document', 'Word', 'Office', readFileSync(join(set, 'core-ts-headers', job, 'check-script.js'), 'utf8'))(
    document, { run: (fn) => Word.run(pkg, fn) }, { context: { diagnostics: {} } });
  click();
  for (let i = 0; i < 2000 && !out.value; i++) await new Promise((r) => setTimeout(r, 5));
  return { report: JSON.parse(out.value), pkg };
}

const child = (e, name) => e && [...e.childNodes].find((n) => n.nodeType === 1 && n.namespaceURI === W && n.localName === name);
const all = (e, name) => [...e.getElementsByTagNameNS(W, name)];
const isOn = (e) => e !== undefined && !['0', 'false', 'off'].includes(e.getAttributeNS(W, 'val') ?? '');

/** What a saved document holds of its headers and footers: each section's own references as the content they name, and the switches. */
function headersOf(docx) {
  const files = unzipSync(docx);
  const xml = (name) => parseXml(strFromU8(files[name]));
  const targets = new Map([...xml('word/_rels/document.xml.rels').getElementsByTagName('Relationship')].map((r) => [r.getAttribute('Id'), r.getAttribute('Target')]));
  const paragraphs = (part) => all(xml(`word/${part}`).documentElement, 'p').map((p) => {
    const pPr = child(p, 'pPr');
    return [child(pPr, 'pStyle')?.getAttributeNS(W, 'val') ?? '', all(p, 't').map((t) => t.textContent).join(''),
      all(p, 'ins').some((i) => all(i, 't').length > 0) ? 'inserted' : ''].join('|');
  });
  return {
    sections: all(xml('word/document.xml').documentElement, 'sectPr').map((sectPr) => ({
      titlePg: isOn(child(sectPr, 'titlePg')),
      own: Object.fromEntries([...all(sectPr, 'headerReference'), ...all(sectPr, 'footerReference')].map((ref) =>
        [`${ref.localName.slice(0, 6)} ${ref.getAttributeNS(W, 'type')}`, paragraphs(targets.get(ref.getAttributeNS(R, 'id')))])),
    })),
    evenAndOdd: isOn(child(xml('word/settings.xml').documentElement, 'evenAndOddHeaders')),
    styles: all(xml('word/styles.xml').documentElement, 'style').map((s) => s.getAttributeNS(W, 'styleId')).filter((id) => /^(Header|Footer)(Char)?$/.test(id)).sort(),
    parts: Object.keys(files).filter((n) => /^word\/(header|footer)\d+\.xml$/.test(n)).length,
  };
}
const EMPTY = { header: ['Header||'], footer: ['Footer||'] };
const isEmptyMade = (key, paragraphs) => JSON.stringify(paragraphs) === JSON.stringify(EMPTY[key.slice(0, 6)]);

test('the round: build.mjs writes what Word was given, byte for byte, and the results are as they came back', () => {
  const manifest = JSON.parse(result('manifest.json'));
  assert.equal(Object.keys(manifest.files).length, 67);
  for (const [name, hash] of Object.entries(manifest.files)) assert.equal(createHash('sha1').update(result(name)).digest('hex'), hash, name);
  const sums = result('core-ts-headers.sha256').toString('utf8');
  assert.equal(readFileSync(join(set, 'core-ts-headers.sha256'), 'utf8'), sums);
  for (const line of sums.trim().split('\n')) {
    const [hash, name] = line.split('  ');
    assert.equal(createHash('sha256').update(readFileSync(join(set, name))).digest('hex'), hash, name);
  }
  for (const job of JOBS) assert.equal(JSON.parse(result(`${job}.result.json`)).opened, 'silent', job);
});

test('every fact Office JS reports, of every job, is Word\'s, but for an error\'s wording and the character a section ends with in body.text', async () => {
  const facts = (value, at = '', out = {}) => {
    if (value === null || typeof value !== 'object') { out[at] = value; return out; }
    if (Object.keys(value).length === 0) out[at] = Array.isArray(value) ? '[]' : '{}';
    for (const [key, inner] of Object.entries(value)) {
      if (at === '' && key === 'host') continue;
      // the code is held; the name and the message are the host's own
      if (key === 'error' && inner !== null && typeof inner === 'object') out[`${at}.error`] = inner.code;
      else facts(inner, at === '' ? key : `${at}.${key}`, out);
    }
    return out;
  };
  let held = 0;
  for (const job of JOBS) {
    const word = facts(JSON.parse(result(`${job}.check-result.json`)));
    const mine = facts((await runJob(job)).report);
    // a known difference, older than this section: Word's body.text ends a section with U+000C, where this gives \r
    assert.equal(mine.bodyText, word.bodyText.replaceAll('\f', '\r'), job);
    delete word.bodyText;
    delete mine.bodyText;
    assert.deepEqual(mine, word, job);
    held += Object.keys(word).length;
  }
  assert.ok(held > 1500, String(held));
});

test('every save holds the headers and footers of Word\'s, but for the empty ones Word makes on asking; and no switch is turned on', async () => {
  for (const job of JOBS) {
    const word = headersOf(result(`${job}.${inputOf(job).replace('.docx', '.word.docx')}`));
    const mine = headersOf(await (await runJob(job)).pkg.save());
    const wrote = JSON.stringify(word.sections).includes('NEW') || JSON.stringify(word.sections).includes('WROTE S3 first') || JSON.stringify(word.sections).includes('TRACKED header')
      || (job.startsWith('h09') && JSON.stringify(word.sections).includes('WROTE S2'));
    // Word makes all six in the first section when any one is asked for, and saves them; this saves the one written to
    for (const section of word.sections) for (const [key, paragraphs] of Object.entries(section.own)) if (isEmptyMade(key, paragraphs)) delete section.own[key];
    assert.deepEqual(mine.sections, word.sections, job);
    assert.equal(mine.evenAndOdd, word.evenAndOdd, job);
    if (wrote) for (const id of mine.styles) assert.ok(word.styles.includes(id), `${job}: ${id}`);
    assert.equal(mine.styles.length > 0, wrote, `${job}: the style of what was made comes with it`);
  }
  // Word's own save after a read alone, which this one's departs from: six parts, all empty
  assert.equal(headersOf(result('h01-read-none.hf-none.word.docx')).parts, 6);
});

// ---- the API itself

test('getSections, then getHeader and getFooter at once: made in the document\'s first section, shown by all, written and reloaded', async () => {
  const pkg = await load('hf-none-two.docx');
  assert.throws(() => pkg.sections, /await pkg\.getSections\(\) first/);
  const [first, second] = await pkg.getSections();
  assert.equal(pkg.sections.length, 2);
  const header = second.getHeader('Primary');
  assert.equal(header, first.getHeader(), 'the one Body, Primary by default');
  assert.equal(header.type, 'Header');
  assert.equal(header.style, 'Header');
  assert.equal(header.insertParagraph('Confidential', 'End').style, 'Header', 'the empty paragraph\'s style');
  first.getFooter('EvenPages').insertText('even', 'Replace');
  const saved = await pkg.save();
  const again = await WordprocessingMLPackage.load(saved);
  const [s1, s2] = await again.getSections();
  assert.equal(s1.getHeader('Primary').text, 'Confidential\r');
  assert.equal(s2.getHeader('Primary').text, 'Confidential\r');
  assert.equal(s2.getFooter('EvenPages').text, 'even');
  assert.equal(s2.getFooter('EvenPages').style, 'Footer', 'Replace in an empty footer keeps its style');
  const held = headersOf(saved);
  assert.equal(held.parts, 2);
  assert.deepEqual(held.styles, ['Footer', 'FooterChar', 'Header', 'HeaderChar'], 'the styles the document lacked come with them');
  assert.deepEqual(Object.keys(held.sections[1].own), []);
});

test('asking for a header and writing nothing leaves the file as it was; the Body is still there to write to after the save', async () => {
  const pkg = await load('hf-none.docx');
  const before = unzipSync(template('hf-none.docx'));
  const [section] = await pkg.getSections();
  const bodies = TYPES.flatMap((type) => [section.getHeader(type), section.getFooter(type)]);
  assert.deepEqual(bodies.map((b) => b.text), ['', '', '', '', '', '']);
  const saved = unzipSync(await pkg.save());
  assert.deepEqual(Object.keys(saved).sort(), Object.keys(before).sort(), 'no part added');
  assert.equal(strFromU8(saved['word/styles.xml']), strFromU8(before['word/styles.xml']), 'and no style');
  assert.doesNotMatch(strFromU8(saved['[Content_Types].xml']), /header|footer/);
  assert.doesNotMatch(strFromU8(saved['word/_rels/document.xml.rels']), /header|footer/);
  assert.doesNotMatch(strFromU8(saved['word/document.xml']), /headerReference|footerReference/);
  assert.equal(section.getHeader('FirstPage'), bodies[2], 'the same one, not a second');
  bodies[2].insertText('late', 'Start');
  const held = headersOf(await pkg.save());
  assert.deepEqual(held.sections[0].own, { 'header first': ['Header|late|'] });
  assert.equal(held.parts, 1);
  assert.equal((await (await pkg.clone()).getSections())[0].getHeader('FirstPage').text, 'late');
});

test('any change to one made is a write: its paragraph\'s properties, another paragraph, its text', async () => {
  for (const write of [(b) => { b.paragraphs[0].alignment = 'Centered'; }, (b) => b.insertParagraph('', 'Start'), (b) => b.insertText('x', 'End')]) {
    const pkg = await load('hf-none.docx');
    write((await pkg.getSections())[0].getHeader('Primary'));
    assert.equal(headersOf(await pkg.save()).parts, 1, String(write));
  }
});

test('reading the sections rewrites no header: each part nothing changed is copied byte for byte, and one changed is not', async () => {
  const before = unzipSync(template('hf-types.docx'));
  const pkg = await load('hf-types.docx');
  const [section] = await pkg.getSections();
  for (const type of TYPES) assert.notEqual(section.getHeader(type).text + section.getFooter(type).text, '');
  section.getHeader('FirstPage').insertText('!', 'End');
  const saved = unzipSync(await pkg.save());
  const changed = Object.keys(before).filter((n) => /header|footer/.test(n) && Buffer.compare(Buffer.from(before[n]), Buffer.from(saved[n])) !== 0);
  assert.equal(changed.length, 1);
  assert.match(strFromU8(saved[changed[0]]), /S1 header first/);
  // and so with the Word shim, which reads them before every run
  const quiet = await load('hf-types.docx');
  await Word.run(quiet, async (context) => { context.document.body.load('text'); await context.sync(); });
  const after = unzipSync(await quiet.save());
  for (const name of Object.keys(before).filter((n) => /header|footer/.test(n))) assert.deepEqual(after[name], before[name], name);
});

test('the two switches: read, and turned on and off, whether or not the settings part is unmarshalled', async () => {
  const pkg = await load('hf-stored.docx');
  const [section] = await pkg.getSections();
  const settings = pkg.getMainDocumentPart().documentSettingsPart;
  assert.equal(settings.isUnmarshalled, false, 'read privately');
  assert.equal(section.pageSetup.differentFirstPageHeaderFooter, false);
  assert.equal(section.pageSetup.oddAndEvenPagesHeaderFooter, false);
  section.pageSetup.differentFirstPageHeaderFooter = true;
  section.pageSetup.oddAndEvenPagesHeaderFooter = true;
  assert.equal(section.pageSetup.oddAndEvenPagesHeaderFooter, true, 'before the save that writes it');
  await pkg.getSections();
  assert.equal(section.pageSetup.oddAndEvenPagesHeaderFooter, true, 'and a second reading keeps it');
  const on = headersOf(await pkg.save());
  assert.equal(on.sections[0].titlePg, true);
  assert.equal(on.evenAndOdd, true);
  section.pageSetup.differentFirstPageHeaderFooter = false;
  section.pageSetup.oddAndEvenPagesHeaderFooter = false;   // the settings part is live now
  const off = headersOf(await pkg.save());
  assert.equal(off.sections[0].titlePg, false);
  assert.equal(off.evenAndOdd, false);

  const types = await load('hf-types.docx');
  const [one] = await types.getSections();
  assert.equal(one.pageSetup.differentFirstPageHeaderFooter, true);
  assert.equal(one.pageSetup.oddAndEvenPagesHeaderFooter, true);
});

test('a paragraph id on what is made, where the document has them (CR-002 section 66)', async () => {
  const plainly = (await (await load('hf-none.docx')).getSections())[0].getHeader('Primary');
  assert.equal(plainly.paragraphs[0].p.paraId, undefined, 'this template has none');
  const files = unzipSync(template('hf-none.docx'));
  files['word/document.xml'] = strToU8(strFromU8(files['word/document.xml']).replace('<w:p>', '<w:p w14:paraId="1A2B3C4D">'));
  assert.match(strFromU8(files['word/document.xml']), /1A2B3C4D/);
  const pkg = await WordprocessingMLPackage.load(zipSync(files));
  const header = (await pkg.getSections())[0].getHeader('Primary');
  const added = header.insertParagraph('x', 'End');
  for (const p of [added, header.paragraphs[1]]) assert.match(p.p.paraId, /^[0-9A-F]{8}$/);
  assert.notEqual(added.p.paraId, header.paragraphs[1].p.paraId);
});

test('a section with its own header is given its own; the type in any case, and what isn\'t one refused; after the last, no next', async () => {
  const [first, second, third] = await (await load('hf-inherit.docx')).getSections();
  assert.equal(third.getHeader('Primary').text, 'S3 header');
  assert.equal(second.getHeader('primary').text, 'S1 header');
  assert.equal(second.getHeader(null).text, 'S1 header');
  assert.throws(() => first.getHeader('Default'), (e) => e.code === 'InvalidArgument');
  assert.equal(first.getNext().getNext().getHeader().text, 'S3 header');
  assert.throws(() => third.getNext(), (e) => e.code === 'ItemNotFound');
  assert.equal(third.getNextOrNullObject().isNullObject, true);
  assert.equal(second.body.text, 'S2 first paragraph\rS2 last paragraph');
  second.body.paragraphs[0].insertText('!', 'End');
  assert.equal(second.body.text, 'S2 first paragraph!\rS2 last paragraph', 'its paragraphs are the document\'s, to write');
});

test('a created document: its first header; a body with no w:sectPr is given one', async () => {
  const pkg = await WordprocessingMLPackage.createPackage();
  (await pkg.getSections())[0].getHeader('Primary').insertText('created', 'Start');
  assert.equal((await (await WordprocessingMLPackage.load(await pkg.save())).getSections())[0].getHeader('Primary').text, 'created');

  const files = unzipSync(template('hf-none.docx'));
  files['word/document.xml'] = strToU8(strFromU8(files['word/document.xml']).replace(/<w:sectPr\b.*<\/w:sectPr>/s, ''));
  const bare = await WordprocessingMLPackage.load(zipSync(files));
  const [section] = await bare.getSections();
  assert.equal(section.sectPr, undefined);
  assert.equal(section.pageSetup.differentFirstPageHeaderFooter, false);
  assert.equal(section.body.type, 'MainDoc');
  section.getFooter('Primary').insertText('made', 'Start');
  section.pageSetup.differentFirstPageHeaderFooter = true;
  const held = headersOf(await bare.save());
  assert.deepEqual(held.sections, [{ titlePg: true, own: { 'footer default': ['Footer|made|'] } }]);
});

test('a header or footer always keeps a paragraph: cleared, or its only one deleted, tracked or not (h13, and a cell\'s rule)', async () => {
  for (const [empty, tracked] of [[(b) => b.clear(), false], [(b) => b.paragraphs[0].delete(), false], [(b) => b.clear(), true], [(b) => b.paragraphs[0].delete(), true]]) {
    const pkg = await load('hf-inherit.docx');
    if (tracked) await pkg.setChangeTrackingMode('TrackAll');
    empty((await pkg.getSections())[0].getHeader('Primary'));
    if (tracked) await pkg.acceptAllRevisions();
    const held = headersOf(await pkg.save()).sections[0].own['header default'];
    assert.deepEqual(held, ['||'], `${String(empty)} ${tracked}`);
  }
});

test('a header that can\'t be read is refused when it is asked for, and nothing else is', async () => {
  const files = unzipSync(template('hf-inherit.docx'));
  const name = Object.keys(files).find((n) => /^word\/header\d+\.xml$/.test(n) && strFromU8(files[n]).includes('S1 header'));
  files[name] = strToU8(strFromU8(files[name]).replace('</w:hdr>', ''));
  const pkg = await WordprocessingMLPackage.load(zipSync(files));
  const [first, , third] = await pkg.getSections();
  assert.throws(() => first.getHeader('Primary'), (e) => e.message.includes(name) && !/not unmarshalled/.test(e.message), 'the part\'s own fault');
  assert.equal(first.getFooter('Primary').text, 'S1 footer');
  assert.equal(third.getHeader('Primary').text, 'S3 header');
  assert.equal(await Word.run(pkg, async (context) => { context.document.body.load('text'); await context.sync(); return context.document.sections.items.length; }), 3);
});

test('Word.run on a document whose sections can\'t be read: a script that doesn\'t ask for them runs, and one that does is told why', async () => {
  const files = unzipSync(template('hf-none.docx'));
  files['word/styles.xml'] = strToU8(strFromU8(files['word/styles.xml']).replace('</w:styles>', ''));
  const pkg = await WordprocessingMLPackage.load(zipSync(files));
  assert.equal(await Word.run(pkg, async (context) => { context.document.properties.load('title'); await context.sync(); return 'ran'; }), 'ran');
  await assert.rejects(Word.run(pkg, async (context) => context.document.sections.items), /styles part could not be read/);
  await assert.rejects(pkg.getSections(), /styles part could not be read/);
});

test('a tracked write: rejected, the header made for it is the empty paragraph again', async () => {
  const pkg = await load('hf-none.docx');
  await pkg.setChangeTrackingMode('TrackAll');
  (await pkg.getSections())[0].getHeader('Primary').insertParagraph('tracked', 'End');
  const again = await WordprocessingMLPackage.load(await pkg.save());
  assert.equal((await again.getAllTrackedChanges()).length > 0, true);
  await again.rejectAllRevisions();
  assert.equal((await again.getSections())[0].getHeader('Primary').text, '');
  assert.ok(existsSync(set));
});
