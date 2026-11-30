// CR-012 section 31: docx4j's PartNotReadTest (17.3.7, org.docx4j.textextraction), mirrored on its fixture,
// test/text-extraction/suite/part-not-read/ (WD REQ-801's part.not_read, copied unedited at CR-036 phase 0), and
// resolve-all over a package whose styles or numbering part cannot be read, which the content API refuses (CR-001
// section 26) and acceptAllRevisions and rejectAllRevisions read, as docx4j's do.
import { test } from 'node:test';
import assert from 'node:assert/strict';
import { readFileSync } from 'node:fs';
import { dirname, join } from 'node:path';
import { fileURLToPath } from 'node:url';
import { strFromU8, strToU8, unzipSync, zipSync } from 'fflate';
import { WordprocessingMLPackage, Texts, PlainText, TextOptions, TextOptionError, PartUnmarshalException } from '../dist/index.mjs';

const here = dirname(fileURLToPath(import.meta.url));
const dir = join(here, 'text-extraction', 'suite', 'part-not-read');
const VIEWS = ['accepted', 'original', 'markup'];
const LEAD = /^The document cannot be opened: its (styles|numbering) part could not be read/;

/** docx4j's options: list labels on, small capitals in capitals, the view. */
const options = (view) => TextOptions.of({ view, list_labels: true, small_caps: 'upper' });
const load = (fixture) => WordprocessingMLPackage.load(readFileSync(join(dir, fixture)));
const read = async (fixture, view) => Texts.of(await load(fixture), options(view));
/** docx4j's warnings(r): kind and selector, `; ` between two. */
const warnings = (r) => r.warnings.map((w) => `${w.kind} ${w.selector}`).join('; ');
const entry = (zip, name) => unzipSync(zip)[name];

test('PartNotReadTest eachFixtureReadsAsExpected: every fixture in every view, the warnings docx4j\'s and the text but for Word\'s default list', async () => {
  const rows = readFileSync(join(dir, 'expected-warnings.tsv'), 'utf8').split('\n').filter((l) => l !== '');
  assert.equal(rows[0], 'fixture\tview\twarnings');
  assert.equal(rows.length - 1, 8 * 3);
  const labelled = [];
  for (const row of rows.slice(1)) {
    const [fixture, view, expectedWarnings] = row.split('\t');
    const r = await read(fixture, view);
    const expected = readFileSync(join(dir, 'expected', `${fixture.replace('.docx', '')}.${view}.txt`), 'utf8');
    assert.equal(warnings(r), expectedWarnings, row);
    const text = PlainText.of(r);
    if (text === expected) continue;
    // A numbering part absent or not well formed: this package writes Word's default list (CR-012 section 28.5, WD 0.76,
    // the suite's WD 0.72 (2)), as Word 365 read broken-part/'s numbering files, the paragraphs numbered by their style
    // under one instance and those numbered directly under another; docx4j's expected texts have no labels. The text is
    // docx4j's otherwise (CR-012 section 31).
    const labels = [];
    const unlabelled = text.replace(/^(\d+\.)\t/gm, (_, label) => { labels.push(label); return ''; });
    assert.equal(unlabelled, expected, row);
    assert.deepEqual(labels, ['1.', '2.', '1.', '2.'], row);
    labelled.push(`${fixture} ${view}`);
  }
  assert.deepEqual(labelled, ['numbering-absent', 'numbering'].flatMap((f) => VIEWS.map((v) => `part-not-read-${f}.docx ${v}`)));
});

test('PartNotReadTest aPartThatCannotBeReadReadsAsAPartThatIsAbsent: in every view, with one part.not_read naming it', async () => {
  for (const part of ['styles', 'numbering', 'settings']) {
    for (const view of VIEWS) {
      const broken = await read(`part-not-read-${part}.docx`, view);
      assert.equal(PlainText.of(broken), PlainText.of(await read(`part-not-read-${part}-absent.docx`, view)), `${part} ${view}`);
      assert.equal(warnings(broken), `part.not_read /word/${part}.xml`, `${part} ${view}`);
    }
  }
});

test('PartNotReadTest theEmulatorCountsDirectNumberingWithoutReadableStyles: the text model counts it; the content API refuses the package', async () => {
  // docx4j's Emulator.getNumber gives the two directly numbered paragraphs 1. and 2. and the one numbered by its lost
  // style nothing; the text model's own emulator does the same (CR-012 section 28)
  const lines = PlainText.of(await read('part-not-read-styles.docx', 'accepted')).split('\n');
  assert.deepEqual(lines.slice(0, 4), ['Definitions', 'Interpretation', '1.\tfirst item', '2.\tsecond item']);
  // a departure: the package's own emulator is the content API's, which refuses a document whose styles part cannot be
  // read (CR-001 section 26); only resolve-all and the text model read one (CR-012 section 31)
  const pkg = await load('part-not-read-styles.docx');
  await assert.rejects(pkg.getNumberingEmulator(), (e) => e instanceof PartUnmarshalException && LEAD.test(e.message));
});

test('PartNotReadTest theUnreadablePartIsKept: an untouched save after a reading keeps the unreadable part\'s bytes', async () => {
  for (const part of ['styles', 'numbering', 'settings']) {
    const bytes = readFileSync(join(dir, `part-not-read-${part}.docx`));
    const pkg = await WordprocessingMLPackage.load(bytes);
    await Texts.of(pkg, options('accepted'));
    assert.deepEqual(entry(await pkg.save(), `word/${part}.xml`), entry(bytes, `word/${part}.xml`), part);
  }
});

test('PartNotReadTest insideAnEmbeddedDocumentTheWarningNamesItsPart: pending, since embedded: true is refused (REQ-512, CR-012 phase 5d)', async () => {
  const pkg = await load('part-not-read-styles.docx');
  await assert.rejects(Texts.of(pkg, { view: 'accepted', list_labels: true, small_caps: 'upper', embedded: true }),
    (e) => e instanceof TextOptionError && /embedded: true \(REQ-512, CR-012 phase 5d\)/.test(e.message));
});

test('CR-012 section 31: acceptAllRevisions and rejectAllRevisions read a package whose styles or numbering part cannot be read', async () => {
  for (const part of ['styles', 'numbering']) {
    const bytes = readFileSync(join(dir, `part-not-read-${part}.docx`));
    for (const verb of ['acceptAllRevisions', 'rejectAllRevisions']) {
      const context = `${part} ${verb}`;
      const pkg = await WordprocessingMLPackage.load(bytes);
      assert.equal(await pkg[verb](), 2, `${context}: the insertion and the deletion`);
      const xml = await pkg.getMainDocumentPart().getXml();
      assert.doesNotMatch(xml, /<w:(ins|del) /, context);
      assert.match(xml, verb === 'acceptAllRevisions' ? /inserted/ : /deleted/, context);
      assert.equal(pkg.propertyResolverOrUndefined, undefined, `${context}: no resolver is kept`);
      // the rest of the content API still refuses it, and so does the listing, whose views read formatting
      await assert.rejects(pkg.getBody(), (e) => e instanceof PartUnmarshalException && LEAD.test(e.message), context);
      await assert.rejects(pkg.getAllTrackedChanges(), (e) => LEAD.test(e.message), context);
      // the unreadable part is copied as it was: nothing repairs it
      const saved = await pkg.save();
      assert.deepEqual(entry(saved, `word/${part}.xml`), entry(bytes, `word/${part}.xml`), context);
      const again = await WordprocessingMLPackage.load(saved);
      assert.equal(PlainText.of(await Texts.of(again, options('markup'))),
        PlainText.of(await Texts.of(await WordprocessingMLPackage.load(bytes), options(verb === 'acceptAllRevisions' ? 'accepted' : 'original'))), context);
    }
  }
});

test('CR-012 section 31: resolve-all reads past only that refusal, a main part that cannot be read still fails it', async () => {
  const pkg = await WordprocessingMLPackage.load(readFileSync(join(here, 'text-extraction', 'suite', 'broken-part', 'broken-part-document-truncated.docx')));
  await assert.rejects(pkg.acceptAllRevisions(), (e) => e instanceof PartUnmarshalException && /^\/word\/document\.xml: Malformed XML/.test(e.message));
});

test('CR-012 section 31: Reject\'s rule on a list paragraph\'s recorded indent reads the numbering part where only the styles part is broken', async () => {
  // CR-002 section 29: Word restored "The first numbered item." with no w:ind where its w:pPrChange recorded the level's
  // own (check 18); with the numbering part unreadable there is nothing to compare with, and the recorded indent comes back
  const bytes = readFileSync(join(here, 'fixtures', 'revisions', 'revisions-word15.docx'));
  const broken = (name) => {
    const entries = unzipSync(bytes);
    const xml = strFromU8(entries[name]);
    entries[name] = strToU8(xml.slice(0, Math.floor(xml.length * 2 / 3)));   // as docx4j's build_part_not_read.py cuts it
    return zipSync(entries);
  };
  const indentAfterReject = async (b) => {
    const pkg = await WordprocessingMLPackage.load(b);
    await pkg.rejectAllRevisions();
    const { p } = pkg.body.paragraphs.find((paragraph) => paragraph.text === 'The first numbered item.');
    return p.pPr?.ind === undefined ? null : [p.pPr.ind.left, p.pPr.ind.hanging];
  };
  assert.equal(await indentAfterReject(bytes), null);
  assert.equal(await indentAfterReject(broken('word/styles.xml')), null);
  assert.deepEqual(await indentAfterReject(broken('word/numbering.xml')), [720, 360]);
});
