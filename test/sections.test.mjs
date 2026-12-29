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

// ---- section 71: linked to the previous section, or its own. Word's answers are the script round core-ts-header-link's
// (headers-footers/link/README.md the script's spec, headers-footers/results-link/ its results)

const linkResult = (name) => readFileSync(new URL(`results-link/${name}`, here));
let linkSet;
/** The round's inputs, as build-link.mjs writes them. */
function linkInput(name) {
  if (linkSet === undefined) {
    linkSet = mkdtempSync(join(tmpdir(), 'core-ts-header-link-'));
    execFileSync(process.execPath, [fileURLToPath(new URL('build-link.mjs', here)), fileURLToPath(new URL('./table-shading/base/shd1-style-forms-word365.docx', import.meta.url)), linkSet]);
  }
  return new Uint8Array(readFileSync(join(linkSet, 'core-ts-header-link', 'hl01', name)));
}
after(() => { if (linkSet !== undefined) rmSync(linkSet, { recursive: true, force: true }); });

/** The rows of cases.tsv, each step's readings by section and kind: `{ '2.H1': { linked, exists, text } }`. */
const linkRows = () => linkResult('cases.tsv').toString('utf8').replace(/^\ufeff/, '').split(/\r?\n/).filter((l) => l && !l.startsWith('#')).slice(1).map((line) => {
  const [name, file, input, step, error, before_, after_] = line.split('\t');
  const reading = (s) => Object.fromEntries((s ?? '').split(' ; ').filter((x) => x.includes('=')).map((x) => {
    const [key, linked, exists, text] = x.match(/^(\d\.[HF]\d)=(True|False)\|(True|False)\|(.*)$/).slice(1);
    return [key, { linked: linked === 'True', exists: exists === 'True', text }];
  }));
  return { name, file, input, step, error, before: reading(before_), after: reading(after_) };
});
const isLinked = (section, kind, k) => (kind === 'H' ? section.isHeaderLinked(TYPES[k - 1]) : section.isFooterLinked(TYPES[k - 1]));
const given = (section, kind, k) => (kind === 'H' ? section.getHeader(TYPES[k - 1]) : section.getFooter(TYPES[k - 1]));
/** Takes one step of the script. False for linking again, which this API doesn't offer. */
function takeStep(sections, step) {
  const [, n, kind, k, what] = step.match(/^S(\d)\.(Header|Footer)s\((\d)\)\.(.*)$/);
  const section = sections[n - 1];
  if (what === 'LinkToPrevious = False') { section[`unlink${kind}`](TYPES[k - 1]); return true; }
  if (what === 'Range.InsertBefore "TWO "') { given(section, kind[0], k).paragraphs[0].insertText('TWO ', 'Start'); return true; }
  assert.equal(what, 'LinkToPrevious = True');
  return false;
}

test('section 71\'s round: build-link.mjs writes what Word was given, and the results are as they came back', () => {
  const manifest = JSON.parse(linkResult('manifest.json'));
  assert.equal(Object.keys(manifest.files).length, 35);
  for (const [name, hash] of Object.entries(manifest.files)) assert.equal(createHash('sha1').update(linkResult(name)).digest('hex'), hash, name);
  for (const line of linkResult('core-ts-header-link.sha256').toString('utf8').trim().split('\n')) {
    const [hash, name] = line.split('  ');
    assert.equal(createHash('sha256').update(linkInput(name.split('/').pop())).digest('hex'), hash, name);
  }
  assert.equal(linkRows().filter((r) => r.error !== '').length, 0);
});

test('linked or not, and what each section then shows, is Word\'s at every step of every case that unlinks', async () => {
  let held = 0;
  const cases = Map.groupBy ? Map.groupBy(linkRows(), (r) => r.file) : linkRows().reduce((m, r) => m.set(r.file, [...(m.get(r.file) ?? []), r]), new Map());
  for (const [file, rows] of cases) {
    if (file.includes('-bare')) continue;
    const pkg = await WordprocessingMLPackage.load(linkInput(rows[0].input));
    const hold = (sections, reading, at) => {
      for (const [key, word] of Object.entries(reading)) {
        const [n, kind, k] = [key[0], key[2], key[3]];
        assert.equal(isLinked(sections[n - 1], kind, k), word.linked, `${at} ${key}`);
        // the rich header's reading holds Word's own characters for a picture and a cell, and its field counted again
        if (word.exists && rows[0].input !== 'link-rich.docx') assert.equal(`${given(sections[n - 1], kind, k).text.replaceAll('\r', '¶')}¶`, word.text, `${at} ${key}`);
        held++;
      }
    };
    for (const row of rows) {
      const sections = await pkg.getSections();
      hold(sections, row.before, `${file} before ${row.step}`);
      if (row.step === '') continue;
      // the first section's is never linked, so linking it is nothing in Word too (l14); the others are left out: l10, l13 and l16
      if (!takeStep(sections, row.step) && row.step[1] !== '1') break;
      hold(await pkg.getSections(), row.after, `${file} after ${row.step}`);
    }
  }
  assert.ok(held > 400, String(held));
});

test('every save of a case that unlinks holds the headers and footers of Word\'s, but for the empty ones Word makes in the first section', async () => {
  const rows = linkRows();
  for (const file of new Set(rows.map((r) => r.file))) {
    const steps = rows.filter((r) => r.file === file && r.step !== '').map((r) => r.step);
    if (steps.some((s) => s.endsWith('True') && s[1] !== '1')) continue;
    const { input } = rows.find((r) => r.file === file);
    const pkg = await WordprocessingMLPackage.load(linkInput(input));
    for (const step of steps) takeStep(await pkg.getSections(), step);
    const mine = headersOf(await pkg.save());
    const word = headersOf(linkResult(file));
    const [first] = word.sections;
    for (const [key, paragraphs] of Object.entries(first.own)) if (isEmptyMade(key, paragraphs)) delete first.own[key];
    if (input === 'link-rich.docx') for (const { own } of [...mine.sections, ...word.sections]) for (const list of Object.values(own)) list.forEach((p, i) => { list[i] = p.replace(/^\|/, '').replace(/\|$/, ''); });
    assert.deepEqual(mine.sections, word.sections, file);
  }
});

test('unlinking: from then on a write stays in the section and those after it, through a save; a Body taken before is still the shared one', async () => {
  const pkg = await WordprocessingMLPackage.load(linkInput('link-three.docx'));
  const [one, two, three] = await pkg.getSections();
  const shared = two.getHeader('Primary');
  assert.equal(shared, one.getHeader('Primary'));
  two.unlinkHeader('Primary');
  assert.notEqual(two.getHeader('Primary'), shared);
  assert.equal(three.getHeader('Primary'), two.getHeader('Primary'));
  two.getHeader('Primary').paragraphs[0].insertText('TWO ', 'Start');
  shared.paragraphs[0].insertText('ONE ', 'Start');
  const own = two.getHeader('Primary');
  two.unlinkHeader();   // it has its own
  one.unlinkHeader();   // the first never is linked
  assert.equal(two.getHeader('Primary'), own);
  const texts = async (p) => (await p.getSections()).map((s) => [s.getHeader('Primary').text, s.isHeaderLinked('Primary'), s.isFooterLinked('Primary')]);
  const expected = [['ONE S1 header', false, false], ['TWO S1 header', false, true], ['TWO S1 header', true, true]];
  assert.deepEqual(await texts(pkg), expected);
  assert.deepEqual(await texts(await WordprocessingMLPackage.load(await pkg.save())), expected);
  assert.throws(() => two.isHeaderLinked('Default'), (e) => e.code === 'InvalidArgument');
  assert.throws(() => two.unlinkFooter('First'), (e) => e.code === 'InvalidArgument');
});

test('unlinked where no section has a header, it is empty and saved, so that one the first is given later isn\'t shown there', async () => {
  for (const asked of [false, true]) {
    const pkg = await WordprocessingMLPackage.load(linkInput('link-none.docx'));
    const [one, two] = await pkg.getSections();
    if (asked) two.getHeader('Primary');   // made in the first section, and never written to
    assert.equal(two.isHeaderLinked('Primary'), true);
    two.unlinkHeader('Primary');
    assert.equal(two.isHeaderLinked('Primary'), false);
    const saved = headersOf(await pkg.save());
    assert.deepEqual(saved.sections.map((s) => s.own), [{}, { 'header default': EMPTY.header }], 'the first\'s, made on asking alone, is not saved');
    assert.ok(saved.styles.includes('Header'));
    one.getHeader('Primary').insertText('ONE', 'Start');
    const [a, b] = await (await WordprocessingMLPackage.load(await pkg.save())).getSections();
    assert.deepEqual([a.getHeader().text, b.getHeader().text], ['ONE', '']);
  }
});

test('a copied header is Word\'s copy: its picture\'s file shared, no bookmark, its links, and ids of its own; and each is changed apart', async () => {
  const pkg = await WordprocessingMLPackage.load(linkInput('link-rich.docx'));
  const [one, two] = await pkg.getSections();
  two.unlinkHeader('Primary');
  assert.equal(two.getHeader().text, one.getHeader().text);
  const facts = (docx) => {
    const files = unzipSync(docx);
    const main = parseXml(strFromU8(files['word/document.xml']));
    const targetsOf = (rels) => new Map([...parseXml(strFromU8(files[rels])).getElementsByTagName('Relationship')].map((r) => [r.getAttribute('Id'), r.getAttribute('Target')]));
    const targets = targetsOf('word/_rels/document.xml.rels');
    return all(main.documentElement, 'headerReference').filter((r) => r.getAttributeNS(W, 'type') === 'default').map((ref) => {
      const part = targets.get(ref.getAttributeNS(R, 'id'));
      const xml = strFromU8(files[`word/${part}`]);
      const rels = targetsOf(`word/_rels/${part}.rels`);
      const ids = (pattern) => [...xml.matchAll(pattern)].map((m) => m[1]);
      return {
        image: rels.get(ids(/r:embed="([^"]+)"/g)[0]), bookmarks: ids(/<w:bookmarkStart [^>]*w:name="([^"]+)"/g), ends: ids(/<w:bookmarkEnd ([^>]*)/g).length,
        control: ids(/<w:id w:val="([^"]+)"/g), tag: ids(/<w:tag w:val="([^"]+)"/g), drawing: ids(/<wp:docPr [^>]*?\bid="([^"]+)"/g), revision: ids(/<w:ins [^>]*?w:id="([^"]+)"/g),
        paras: ids(/<w:(?:p|tr) [^>]*?w14:paraId="([^"]+)"/g), link: xml.includes('https://example.com/') || [...rels.values()].includes('https://example.com/'),
      };
    });
  };
  const mine = facts(await pkg.save());
  for (const [who, [source, copy]] of [['Word', facts(linkResult('l09-bare.docx'))], ['here', mine]]) {
    assert.equal(copy.image, source.image, `${who}: one file`);
    assert.ok(copy.image && source.link && copy.link, who);
    assert.deepEqual([source.bookmarks, copy.bookmarks, copy.ends], [['RichMark'], [], 0], `${who}: a bookmark's name is the document's one`);
    assert.deepEqual(copy.tag, source.tag, who);
    for (const id of ['control', 'drawing', 'revision', 'paras']) {
      assert.equal(copy[id].length > 0 && source[id].length > 0, true, `${who} ${id}`);
      assert.deepEqual(copy[id].filter((x) => source[id].includes(x)), [], `${who}: ${id} ids of its own`);
    }
  }
  assert.equal(mine[1].paras.length, 7, 'every paragraph and row of the copy has one');
  // a picture deleted from one is still the other's, and its file stays; deleted from both, the file goes
  one.getHeader().inlinePictures[0].delete();
  let files = unzipSync(await pkg.save());
  assert.deepEqual(Object.keys(files).filter((n) => n.includes('media')), ['word/media/red.png']);
  assert.equal(two.getHeader().inlinePictures.length, 1);
  two.getHeader().inlinePictures[0].delete();
  files = unzipSync(await pkg.save());
  assert.deepEqual(Object.keys(files).filter((n) => n.includes('media')), []);
});

test('a header whose read dropped content: its copy lacks it too, so the save is refused as CR-025 has it, unless told otherwise', async () => {
  const files = unzipSync(linkInput('link-three.docx'));
  const header = Object.keys(files).find((n) => /^word\/header\d+\.xml$/.test(n));
  const withContent = (xml) => WordprocessingMLPackage.load(zipSync({ ...files, [header]: strToU8(strFromU8(files[header]).replace('<w:p>', `${xml}<w:p>`)) }));
  // an element in a namespace Word doesn't know, not ignorable: Word won't open a document holding one
  let pkg = await withContent('<x:kept xmlns:x="urn:x"/>');
  (await pkg.getSections())[1].unlinkHeader();
  await assert.rejects(pkg.save(), (e) => {
    assert.equal(e.code, 'save.content_lost');
    assert.deepEqual(e.losses.map((l) => l.count), [1], 'the copy alone: the original is copied from its source');
    assert.notEqual(e.losses[0].partName, `/${header}`);
    return true;
  });
  pkg.checkLossOnSave = false;
  const saved = unzipSync(await pkg.save());
  assert.match(strFromU8(saved[header]), /urn:x/);
  assert.equal(pkg.lastSave.lost.length, 1);
});

test('unlinked where the section\'s own reference names no part: the reference goes, and the copy\'s takes its place', async () => {
  const files = unzipSync(linkInput('link-own.docx'));
  const rels = strFromU8(files['word/_rels/document.xml.rels']);
  const broken = rels.replace(/<Relationship Id="rIdHF2"[^>]*\/>/, '');
  assert.notEqual(broken, rels);
  const pkg = await WordprocessingMLPackage.load(zipSync({ ...files, 'word/_rels/document.xml.rels': strToU8(broken) }));
  const [, two] = await pkg.getSections();
  assert.equal(two.isHeaderLinked(), true);
  assert.equal(two.getHeader().text, 'S1 header');
  two.unlinkHeader();
  assert.equal(two.sectPr.egHdrFtrReferences.length, 1);
  assert.equal(two.isHeaderLinked(), false);
});

test('in Word.run too, though Office JS has neither: a script written for both has to do without them', async () => {
  const pkg = await WordprocessingMLPackage.load(linkInput('link-three.docx'));
  await Word.run(pkg, async (context) => {
    const { sections } = context.document;
    sections.load('items');
    await context.sync();
    sections.items[1].unlinkHeader('Primary');
    sections.items[1].getHeader('Primary').insertText(' own', 'End');
    await context.sync();
  });
  assert.deepEqual((await pkg.getSections()).map((s) => s.getHeader().text), ['S1 header', 'S1 header own', 'S1 header own']);
});
