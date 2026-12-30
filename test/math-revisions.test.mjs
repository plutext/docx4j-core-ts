// CR-041: a deletion inside an insertion in an equation, Word's form for inserted math another author deleted, kept, listed,
// resolved and read as docx4j does (its 28b5a4e91 and c8c09a13d, released in no docx4j yet). In a math run it is
// <m:r><w:ins><w:del>...</w:del></w:ins></m:r> (round mathrev-w1); in a structure, the structure's m:ctrlPr w:ins holding a
// w:del (round mathrev-w2, ECMA-376's CT_MathCtrlIns). The objects package keeps both since its 0.10.0 (its CR-025, regenerated
// from docx4j c8c09a13d); before, the load skipped the w:del and its text. Neither view has what such a deletion holds; Accept
// All and Reject All both take it away; each change resolves alone as docx4j's MathNestedRevisionTest and
// MathStructureNestedRevisionTest have it, mirrored here with their LaTeX halves (this package has no MathML converter).
// The rounds are in test/math-revisions/: docx4j-76's mathrev-w1 and mathrev-w2 (each input, Word's save and Word's PDF), and
// docx4j 17.3.10's listing, Accept All and Reject All of each (docx4j/, made by its MathRevProbes.java), each with a SHA-1
// manifest.
import { test } from 'node:test';
import assert from 'node:assert/strict';
import { readFileSync, readdirSync } from 'node:fs';
import { createHash } from 'node:crypto';
import { dirname, join } from 'node:path';
import { fileURLToPath } from 'node:url';
import { unzipSync } from 'fflate';
import { WordprocessingMLPackage, Texts, PlainText, OmmlToLatex } from '../dist/index.mjs';
import { bytesEqual } from './helpers.mjs';

// A part or a change is compared by identity, or by a string drawn from it, never by assert.equal on the object: a failing
// assertion would print it, and so its whole package graph (21 GB on 2026-12-23).

const here = dirname(fileURLToPath(import.meta.url));
const dir = join(here, 'math-revisions');
const sha1 = (bytes) => createHash('sha1').update(bytes).digest('hex');
const bytesOf = (path) => new Uint8Array(readFileSync(join(dir, path)));

const NS = 'xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math" xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"';
const RPR = '<w:rPr><w:rFonts w:ascii="Cambria Math" w:hAnsi="Cambria Math"/></w:rPr>';
const r = (t) => `<m:r>${RPR}<m:t>${t}</m:t></m:r>`;
const insDel = (id, content, date) => `<w:ins w:id="${id}" w:author="Probe B" w:date="${date}"><w:del w:id="${id + 1}" w:author="Probe A" w:date="${date}">${content}</w:del></w:ins>`;

/** docx4j MathNestedRevisionTest's paragraph: x= and +1 as they were; y inserted by Probe B, then deleted by Probe A. */
const P_RUN = `<w:p><w:r><w:t xml:space="preserve">Case: </w:t></w:r><m:oMath>${r('x=')}<m:r>${insDel(16, `${RPR}<m:t>y</m:t>`, '2026-12-20T00:00:00Z')}</m:r>${r('+1')}</m:oMath></w:p>`;
/** docx4j MathStructureNestedRevisionTest's S1, Word's re-save: the fraction and its runs, each inserted by Probe B then deleted by Probe A. */
const S1 = `<w:p><w:r><w:t xml:space="preserve">Case: </w:t></w:r><m:oMath>${r('q=')}<m:f><m:fPr><m:ctrlPr>${insDel(5, RPR, '2026-12-22T00:00:00Z')}</m:ctrlPr></m:fPr>`
  + `<m:num><m:r>${insDel(7, `${RPR}<m:t>a</m:t>`, '2026-12-22T00:00:00Z')}</m:r></m:num><m:den><m:r>${insDel(9, `${RPR}<m:t>b</m:t>`, '2026-12-22T00:00:00Z')}</m:r></m:den></m:f></m:oMath></w:p>`;
/** Its S2: the fraction alone inserted and then deleted, its runs plain. */
const S2 = `<w:p><w:r><w:t xml:space="preserve">Case: </w:t></w:r><m:oMath>${r('q=')}<m:f><m:fPr><m:ctrlPr>${insDel(5, RPR, '2026-12-22T00:00:00Z')}</m:ctrlPr></m:fPr>`
  + `<m:num>${r('a')}</m:num><m:den>${r('b')}</m:den></m:f></m:oMath></w:p>`;

async function pkgOf(p) {
  const pkg = await WordprocessingMLPackage.createPackage();
  pkg.getMainDocumentPart().setXml(`<w:document ${NS}><w:body>${p}</w:body></w:document>`);
  await pkg.getBody();
  return pkg;
}
/** A package loaded with its main part read, so `pkg.body` reads synchronously. */
async function load(bytes, options) {
  const pkg = await WordprocessingMLPackage.load(bytes, options);
  await pkg.getBody();
  return pkg;
}
const bodyXml = async (pkg) => pkg.getMainDocumentPart().getXml();
const count = (s, of) => s.split(of).length - 1;
const changes = (pkg) => pkg.body.getTrackedChanges();
const by = (pkg, author) => changes(pkg).find((c) => c.author === author);
const skipped = (pkg) => pkg.getMainDocumentPart().warnings.filter((w) => w.code === 'part.skipped').length;
const viewText = async (pkg, view) => PlainText.of(await Texts.of(pkg, { view })).replace(/ /g, '');
const reloaded = async (pkg) => load(await pkg.save());

test('CR-041: the rounds and docx4j\'s answers are as their manifests have them', () => {
  for (const d of ['mathrev-w1', 'mathrev-w2', 'docx4j']) {
    const manifest = JSON.parse(readFileSync(join(dir, d, 'manifest.json'), 'utf8'));
    for (const f of manifest.files) assert.equal(sha1(readFileSync(join(dir, d, f.name))), f.sha1, `${d}/${f.name}`);
    assert.deepEqual(readdirSync(join(dir, d)).filter((n) => n !== 'manifest.json').sort(), manifest.files.map((f) => f.name).sort(), d);
  }
});

// --- docx4j's MathNestedRevisionTest (28b5a4e91) ------------------------------------------------------------------------

test('CR-041, a math run: loading keeps the w:del and its text, and a save and reload keep them in Word\'s form', async () => {
  const pkg = await pkgOf(P_RUN);
  assert.match(await bodyXml(pkg), /<w:ins [^>]*w:author="Probe B"[^>]*><w:del [^>]*w:author="Probe A".*<m:t>y<\/m:t><\/w:del><\/w:ins>/s);
  assert.equal(skipped(pkg), 0, 'objects 0.9.1 skipped the w:del and its m:t (part.skipped, lost)');
  const again = await reloaded(pkg);
  assert.ok((await bodyXml(again)).includes('<m:t>y</m:t></w:del></w:ins>'));
  assert.equal(skipped(again), 0);
});

test('CR-041, a math run: Accept All and Reject All both leave x=+1, no wrapper and no empty m:r', async () => {
  for (const what of ['acceptAll', 'rejectAll']) {
    const pkg = await pkgOf(P_RUN);
    pkg.body[what]();
    const xml = await bodyXml(pkg);
    assert.ok(!xml.includes('>y<'), what);
    assert.ok(!xml.includes('<w:ins') && !xml.includes('<w:del'), what);
    assert.equal(count(xml, '<m:r>'), 2, what);
    assert.equal(changes(pkg).length, 0, what);
  }
});

test('CR-041, a math run: the deletion is listed apart from the insertion, with its own author and y as its text', async () => {
  const pkg = await pkgOf(P_RUN);
  assert.deepEqual(changes(pkg).map((c) => [c.type, c.author, c.kind, c.text]),
    [['Added', 'Probe B', 'RUN_INSERTION', ''], ['Deleted', 'Probe A', 'RUN_DELETION', 'y']],
    'the insertion\'s text is what it holds accepted, which the deletion takes; before, the deletion was not listed');
});

test('CR-041, a math run: each change resolves alone, as docx4j\'s', async () => {
  let pkg = await pkgOf(P_RUN);
  assert.ok(by(pkg, 'Probe A').accept());
  let xml = await bodyXml(pkg);
  assert.ok(!xml.includes('>y<') && !xml.includes('<w:ins') && !xml.includes('<w:del'), 'the deletion accepted: y goes with its run');
  assert.equal(count(xml, '<m:r>'), 2);

  pkg = await pkgOf(P_RUN);
  assert.ok(by(pkg, 'Probe A').reject());
  xml = await bodyXml(pkg);
  assert.match(xml, /<m:r><w:ins [^>]*w:author="Probe B"[^>]*>.*<m:t>y<\/m:t><\/w:ins><\/m:r>/s, 'the deletion rejected: y is Probe B\'s insertion again');
  assert.ok(!xml.includes('<w:del'));

  pkg = await pkgOf(P_RUN);
  assert.ok(by(pkg, 'Probe B').accept());
  xml = await bodyXml(pkg);
  assert.match(xml, /<m:r><w:del [^>]*w:author="Probe A"[^>]*>.*<m:t>y<\/m:t><\/w:del><\/m:r>/s, 'the insertion accepted: the deletion is left in the run');
  assert.ok(!xml.includes('<w:ins'));
  assert.ok(by(pkg, 'Probe A').accept());
  xml = await bodyXml(pkg);
  assert.ok(!xml.includes('>y<') && !xml.includes('<w:del'));
  assert.equal(count(xml, '<m:r>'), 2);

  pkg = await pkgOf(P_RUN);
  assert.ok(by(pkg, 'Probe B').reject());
  xml = await bodyXml(pkg);
  assert.ok(!xml.includes('>y<') && !xml.includes('<w:ins') && !xml.includes('<w:del'), 'the insertion rejected: y goes with its run');
  assert.equal(count(xml, '<m:r>'), 2);

  // a view listed before another resolved the change it was listed for does nothing (CR-002 section 53)
  pkg = await pkgOf(P_RUN);
  const [insertion, deletion] = changes(pkg);
  assert.ok(insertion.reject());
  assert.equal(deletion.accept(), false, 'the deletion went with the insertion it was in');
});

test('CR-041, a math run: neither view has y, nor Office JS\'s text', async () => {
  const pkg = await pkgOf(P_RUN);
  assert.equal(pkg.body.paragraphs[0].text, 'Case: \u{1D465}=+1', 'Office JS\'s equation text, Word\'s drawing of it (check 48 case 17)');
  for (const view of ['accepted', 'original', 'markup']) {
    const text = await viewText(pkg, view);
    assert.ok(text.includes('x=+1') && !text.includes('y'), `${view}: ${text}`);
  }
  const oMath = pkg.getMainDocumentPart().contents.body.content[0].value.content.find((o) => o.name.localPart === 'oMath').value;
  assert.equal(new OmmlToLatex().convertOMath(oMath), 'x=+1');
});

// --- docx4j's MathStructureNestedRevisionTest (c8c09a13d) ---------------------------------------------------------------

const NESTED = /<m:ctrlPr><w:ins [^>]*w:author="Probe B"[^>]*><w:del [^>]*w:author="Probe A"[^>]*><w:rPr>.*<\/w:rPr><\/w:del><\/w:ins><\/m:ctrlPr>/s;

test('CR-041, a structure: loading keeps the w:del in the structure\'s w:ins, and a save and reload keep it in Word\'s form', async () => {
  for (const [name, p] of [['S1', S1], ['S2', S2]]) {
    const pkg = await pkgOf(p);
    assert.match(await bodyXml(pkg), NESTED, name);
    assert.equal(skipped(pkg), 0, `${name}: objects 0.9.1 skipped the w:del (part.skipped, lost)`);
    assert.match(await bodyXml(await reloaded(pkg)), NESTED, name);
  }
});

test('CR-041, a structure: Accept All and Reject All both take the fraction away, no marker left', async () => {
  for (const [name, p] of [['S1', S1], ['S2', S2]]) {
    for (const what of ['acceptAll', 'rejectAll']) {
      const pkg = await pkgOf(p);
      pkg.body[what]();
      const xml = await bodyXml(pkg);
      assert.ok(!xml.includes('<m:f>'), `${name} ${what}`);
      assert.ok(!xml.includes('<w:ins') && !xml.includes('<w:del'), `${name} ${what}`);
      assert.ok(xml.includes('<m:t>q=</m:t>'), `${name} ${what}`);
      assert.equal(changes(pkg).length, 0, `${name} ${what}`);
    }
  }
});

test('CR-041, a structure: listed as two changes, Probe B\'s insertion of it and Probe A\'s deletion', async () => {
  const pkg = await pkgOf(S2);
  assert.deepEqual(changes(pkg).map((c) => [c.type, c.author, c.kind]),
    [['Added', 'Probe B', 'MATH_STRUCTURE_INSERTION'], ['Deleted', 'Probe A', 'MATH_STRUCTURE_DELETION']]);
  // S1: the structure's two, then each run's two, every one apart
  assert.deepEqual(changes(await pkgOf(S1)).map((c) => [c.author, c.kind, c.text]), [
    ['Probe B', 'MATH_STRUCTURE_INSERTION', ''], ['Probe A', 'MATH_STRUCTURE_DELETION', ''],
    ['Probe B', 'RUN_INSERTION', ''], ['Probe A', 'RUN_DELETION', 'a'], ['Probe B', 'RUN_INSERTION', ''], ['Probe A', 'RUN_DELETION', 'b'],
  ]);
});

test('CR-041, a structure: each change resolves alone, as docx4j\'s', async () => {
  let pkg = await pkgOf(S2);
  assert.ok(by(pkg, 'Probe A').accept());
  let xml = await bodyXml(pkg);
  assert.ok(!xml.includes('<m:f>') && !xml.includes('<w:ins') && !xml.includes('<w:del'), 'the deletion accepted: the fraction goes');

  pkg = await pkgOf(S2);
  assert.ok(by(pkg, 'Probe A').reject());
  xml = await bodyXml(pkg);
  assert.match(xml, /<m:ctrlPr><w:ins [^>]*w:author="Probe B"[^>]*><w:rPr>.*<\/w:rPr><\/w:ins><\/m:ctrlPr>/s, 'rejected: Probe B\'s insertion, its run properties the deletion\'s');
  assert.ok(!xml.includes('<w:del'));
  assert.equal(changes(pkg).length, 1);

  pkg = await pkgOf(S2);
  assert.ok(by(pkg, 'Probe B').accept());
  xml = await bodyXml(pkg);
  assert.match(xml, /<m:ctrlPr><w:del [^>]*w:author="Probe A"[^>]*><w:rPr>.*<\/w:rPr><\/w:del><\/m:ctrlPr>/s, 'the insertion accepted: the fraction is Probe A\'s deletion');
  assert.ok(!xml.includes('<w:ins'));
  assert.ok(by(pkg, 'Probe A').accept());
  xml = await bodyXml(pkg);
  assert.ok(!xml.includes('<m:f>') && !xml.includes('<w:del'));

  pkg = await pkgOf(S2);
  assert.ok(by(pkg, 'Probe B').reject());
  xml = await bodyXml(pkg);
  assert.ok(!xml.includes('<m:f>') && !xml.includes('<w:ins') && !xml.includes('<w:del'), 'the insertion rejected: the fraction goes');
});

test('CR-041, a structure: in neither view of the text model, nor in Office JS\'s text', async () => {
  for (const [name, p] of [['S1', S1], ['S2', S2]]) {
    const pkg = await pkgOf(p);
    assert.equal(pkg.body.paragraphs[0].text, 'Case: \u{1D45E}=', `${name}: the structure Word draws deleted goes whole (CR-002 section 62.2's F2)`);
    for (const view of ['accepted', 'original', 'markup']) {
      const text = await viewText(pkg, view);
      assert.ok(text.includes('q=') && !(text.includes('a') && text.includes('b')), `${name} ${view}: ${text}`);
    }
  }
});

// --- the rounds, held to Word's saves and to docx4j 17.3.10 -------------------------------------------------------------

const JOBS = [
  ['mathrev-w1', 'mathrev-forms'], ['mathrev-w1', 'mathrev-wrappers'], ['mathrev-w1', 'mathrev-moves'],
  ['mathrev-w2', 'mathrev2-nested'], ['mathrev-w2', 'mathrev2-outer'],
];
const FILES = JOBS.flatMap(([round, stem]) => [[round, `${stem}.docx`], [round, `resaved__${stem}.docx`]]);
const ROUTES = [{}, { mcePreprocess: true }];

test('CR-041: every input and Word\'s save of it loads by both routes with nothing skipped, and an untouched save is byte for byte', async () => {
  for (const [round, name] of FILES) {
    const bytes = bytesOf(`${round}/${name}`);
    for (const options of ROUTES) {
      const pkg = await load(bytes, options);
      assert.equal(skipped(pkg), 0, `${name} ${JSON.stringify(options)}`);
    }
    const untouched = await WordprocessingMLPackage.load(bytes);
    assert.ok(bytesEqual(unzipSync(await untouched.save())['word/document.xml'], unzipSync(bytes)['word/document.xml']), name);
  }
});

/**
 * Where this package's listing differs from docx4j's: the text of a run-level w:ins, w:del or move around math. docx4j's
 * run change reads the math's m:t (its Trees.appendText since CR-043 phase 1, 062bd4a44); this package's reads `textOf`,
 * which takes no math. Not CR-041's (its section 6), and no revisions golden has the shape.
 */
const RUN_TEXT_WITHOUT_MATH = new Map([
  ['mathrev-moves.docx', [[0, 'moved '], [1, 'moved '], [2, ''], [3, '']]],
  ['mathrev-wrappers.docx', [[0, 'text '], [1, 'text '], [2, ''], [3, ''], [4, ''], [6, ''], [7, '']]],
  ['mathrev2-outer.docx', [[1, ''], [3, ''], [4, ''], [5, '']]],
  ['resaved__mathrev-moves.docx', [[0, 'moved  end'], [1, 'moved  end']]],
]);

test('CR-041: each file\'s tracked changes are docx4j 17.3.10\'s, but for the text of a run-level revision around math', async () => {
  const listing = readFileSync(join(dir, 'docx4j', 'listing.tsv'), 'utf8').trim().split('\n').map((l) => l.split('\t'));
  for (const [round, name] of FILES) {
    const pkg = await load(bytesOf(`${round}/${name}`));
    const ours = (await pkg.getAllTrackedChanges()).map((c) => [c.type.toUpperCase(), c.author, c.kind, c.text]);
    const theirs = listing.filter((l) => l[0] === name && !l[1].endsWith('All')).map(([, ...rest]) => rest);
    for (const [i, text] of RUN_TEXT_WITHOUT_MATH.get(name) ?? []) {
      assert.notEqual(theirs[i][3], text, `${name} [${i}]: docx4j's text has the math`);
      theirs[i][3] = text;
    }
    assert.deepEqual(ours, theirs, name);
  }
});

const paragraphTexts = async (bytes) => (await load(bytes)).body.paragraphs.map((p) => p.text);

test('CR-041: Accept All and Reject All of each file leave what docx4j 17.3.10\'s leave, read the same way', async () => {
  for (const [round, name] of FILES) {
    for (const what of ['accept', 'reject']) {
      const pkg = await load(bytesOf(`${round}/${name}`));
      if (what === 'accept') await pkg.acceptAllRevisions(); else await pkg.rejectAllRevisions();
      assert.equal((await pkg.getAllTrackedChanges()).length, 0, `${name} ${what}`);
      assert.deepEqual(await paragraphTexts(await pkg.save()), await paragraphTexts(bytesOf(`docx4j/${name.replace('.docx', `.${what}.docx`)}`)), `${name} ${what}`);
    }
  }
});

test('CR-041: each input reads as Word\'s save of it, where Word saved the nested forms', async () => {
  const read = async (bytes, options) => {
    const pkg = await load(bytes, options);
    const out = { text: pkg.body.paragraphs.map((p) => p.text) };
    for (const view of ['accepted', 'original', 'markup']) out[view] = PlainText.of(await Texts.of(pkg, { view }));
    for (const what of ['acceptAll', 'rejectAll']) {
      const resolved = await load(bytes, options);
      resolved.body[what]();
      out[what] = resolved.body.paragraphs.map((p) => p.text);
    }
    return out;
  };
  for (const [round, stem] of JOBS) {
    for (const options of ROUTES) {
      const input = await read(bytesOf(`${round}/${stem}.docx`), options);
      const word = await read(bytesOf(`${round}/resaved__${stem}.docx`), options);
      if (stem === 'mathrev-moves') {
        // Word's save rewrote the moves: M1's move takes " end", and M3's and M4's math runs are no longer moved (section 6)
        assert.notDeepEqual(input.accepted, word.accepted, stem);
        continue;
      }
      for (const key of ['text', 'accepted', 'original', 'acceptAll', 'rejectAll']) assert.deepEqual(input[key], word[key], `${stem} ${key} ${JSON.stringify(options)}`);
      // markup: a run-level w:ins or w:del around math in the input is docx4j 5762e6b30's rule, not CR-041's (section 6);
      // Word's saves of wrappers and outer write such markup as the nested forms
      if (stem === 'mathrev-forms' || stem === 'mathrev2-nested') assert.equal(input.markup, word.markup, `${stem} markup`);
    }
  }
});

test('CR-041: Word\'s saves of the outer forms, read in markup, show the nested deletion\'s structure in no view', async () => {
  const pkg = await load(bytesOf('mathrev-w2/resaved__mathrev2-outer.docx'));
  const lines = PlainText.of(await Texts.of(pkg, { view: 'markup' })).split('\n').filter((l) => /^S[346] /.test(l));
  assert.deepEqual(lines, [
    'S3 w:ins around the equation, a fraction inside deleted: {++$q=$++} end',
    'S4 w:ins around the equation, w:del around a fraction in it: {++$q=$++} end',
    'S6 w:ins around the equation, a radical inside deleted: {++$r=$++} end',
  ]);
});
