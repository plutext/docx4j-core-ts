// CR-002 phase F: change tracking and replaceText.
import { test } from 'node:test';
import assert from 'node:assert/strict';
import { readFile } from 'node:fs/promises';
import { join } from 'node:path';
import { WordprocessingMLPackage, ZipPartStore, ChangeTracker, highestAnnotationId, unmarshalString, HeaderPart } from '../dist/index.mjs';
import { fixture, fixturesDir, bytesEqual } from './helpers.mjs';

const DATE = new Date(Date.UTC(2026, 8, 16, 10, 30, 0));
/** A date as Word writes `w:date`: local wall-clock time, with a `Z` (CR-002 section 29, check 23). */
const wordDate = (d) => `${d.getFullYear()}-${String(d.getMonth() + 1).padStart(2, '0')}-${String(d.getDate()).padStart(2, '0')}`
  + `T${String(d.getHours()).padStart(2, '0')}:${String(d.getMinutes()).padStart(2, '0')}:${String(d.getSeconds()).padStart(2, '0')}Z`;
/**
 * A pattern with `@DATE` standing for DATE as `w:date` carries it, whatever this process's time zone,
 * and `@UTC` for the `w16du:dateUtc` beside it (CR-002 section 29).
 */
const at = (pattern) => new RegExp(pattern.source.replaceAll('@DATE', wordDate(DATE)).replaceAll('@UTC', ' w16du:dateUtc="2026-09-16T10:30:00Z"'));

/** A package of the given paragraphs, tracking on, author Ada, with a fixed revision date. */
async function tracked(texts = ['The quick brown fox jumps', 'Second paragraph here', 'Third one']) {
  const pkg = await WordprocessingMLPackage.createPackage();
  pkg.author = { name: 'Ada' };
  pkg.trackedChangeDate = DATE;
  for (const text of texts) pkg.body.insertParagraph(text, 'End');
  pkg.changeTrackingMode = 'TrackAll';
  return pkg;
}

/** The same package with tracking off, for comparing the accepted text with an untracked edit. */
async function untracked(texts) {
  const pkg = await WordprocessingMLPackage.createPackage();
  for (const text of texts) pkg.body.insertParagraph(text, 'End');
  return pkg;
}

const xmlOf = (pkg) => pkg.getMainDocumentPart().getXml();

test('changeTrackingMode: off by default, written to w:trackRevisions, read back after a round trip', async () => {
  const pkg = await WordprocessingMLPackage.createPackage();
  assert.equal(pkg.changeTrackingMode, 'Off');
  assert.equal(pkg.changeTracker, undefined);
  pkg.changeTrackingMode = 'TrackAll';
  assert.equal(pkg.changeTrackingMode, 'TrackAll');
  assert.ok(pkg.changeTracker, 'a tracker while the mode is on');
  const settings = pkg.getMainDocumentPart().documentSettingsPart;
  assert.deepEqual(settings.contents.trackRevisions, {});
  const back = await WordprocessingMLPackage.load(await pkg.save());
  assert.equal(back.changeTrackingMode, 'Off', 'sync read before the settings part is unmarshalled');
  assert.equal(await back.getChangeTrackingMode(), 'TrackAll');
  assert.equal(back.changeTrackingMode, 'TrackAll', 'cached after the async read');
  await back.setChangeTrackingMode('Off');
  assert.equal(back.getMainDocumentPart().documentSettingsPart.contents.trackRevisions, undefined);
});

test('changeTrackingMode set on a loaded package is written through on save', async () => {
  const pkg = await WordprocessingMLPackage.load(await fixture('tracked-changes.docx'));
  assert.equal(pkg.getMainDocumentPart().documentSettingsPart.isUnmarshalled, false);
  pkg.changeTrackingMode = 'TrackAll';
  const back = await WordprocessingMLPackage.load(await pkg.save());
  assert.equal(await back.getChangeTrackingMode(), 'TrackAll');
});

test('insertText writes w:ins; the accepted text is what an untracked edit gives', async () => {
  const pkg = await tracked();
  const p = pkg.body.paragraphs[0];
  p.insertText('Hello ', 'Start');
  assert.equal(p.text, 'Hello The quick brown fox jumps');
  assert.equal(p.getText({ view: 'original' }), 'The quick brown fox jumps');
  const xml = await xmlOf(pkg);
  assert.match(xml, at(/<w:ins w:id="1"@UTC w:author="Ada" w:date="@DATE"><w:r><w:t xml:space="preserve">Hello <\/w:t><\/w:r><\/w:ins>/));
  // the tree: one w:ins holding one run
  const ins = p.p.content[0];
  assert.equal(ins.name.localPart, 'ins');
  assert.equal(ins.value.TYPE_NAME, 'org_docx4j_wml.RunIns');
  assert.equal(ins.value.customXmlOrSmartTagOrSdt.length, 1, 'runs live under customXmlOrSmartTagOrSdt');
  assert.equal(ins.value.customXmlOrSmartTagOrSdt[0].value.PARENT, ins.value, 'PARENT linked');

  const plainPkg = await untracked(['The quick brown fox jumps']);
  plainPkg.body.paragraphs[0].insertText('Hello ', 'Start');
  assert.equal(p.text, plainPkg.body.paragraphs[0].text);
});

test('a second insertion by the same author extends the w:ins rather than nesting one', async () => {
  const pkg = await tracked(['abc']);
  const p = pkg.body.paragraphs[0];
  p.insertText('X', 'Start');
  p.insertText('Y', 'Start');
  assert.equal(p.text, 'YXabc');
  const inserts = p.p.content.filter((el) => el.name.localPart === 'ins');
  assert.equal(inserts.length, 1, 'one w:ins');
  assert.equal((await xmlOf(pkg)).includes('<w:ins'), true);
  assert.match(await xmlOf(pkg), /<w:ins w:id="1"[^>]*><w:r><w:t>YX<\/w:t><\/w:r><\/w:ins>/);
});

test('a deletion moves the runs into w:del with w:delText; the original view keeps the text', async () => {
  const pkg = await tracked(['The quick brown fox jumps']);
  const p = pkg.body.paragraphs[0];
  p.search('brown ')[0].delete();
  assert.equal(p.text, 'The quick fox jumps');
  assert.equal(p.getText({ view: 'original' }), 'The quick brown fox jumps');
  const xml = await xmlOf(pkg);
  assert.match(xml, at(/<w:del w:id="1"@UTC w:author="Ada" w:date="@DATE"><w:r><w:delText xml:space="preserve">brown <\/w:delText><\/w:r><\/w:del>/));
  assert.equal(xml.includes('<w:t xml:space="preserve">brown'), false);

  const plainPkg = await untracked(['The quick brown fox jumps']);
  plainPkg.body.paragraphs[0].search('brown ')[0].delete();
  assert.equal(p.text, plainPkg.body.paragraphs[0].text);
});

// a range's replacement is the w:ins first and the w:del after it, as Office JS writes one (check 54 case 4; CR-014
// section 12: Jason, 2026-10-23, "follow Word (insertion first)"); until then CR-002 wrote the w:del first
test('a range\'s replacement is the w:ins first and the w:del after it, as Word\'s', async () => {
  const pkg = await tracked(['The quick brown fox']);
  const p = pkg.body.paragraphs[0];
  p.search('brown')[0].insertText('red', 'Replace');
  assert.equal(p.text, 'The quick red fox');
  assert.equal(p.getText({ view: 'original' }), 'The quick brown fox');
  const xml = await xmlOf(pkg);
  assert.match(xml, /<w:ins w:id="1"[^>]*><w:r><w:t>red<\/w:t><\/w:r><\/w:ins><w:del w:id="2"[^>]*><w:r><w:delText>brown<\/w:delText><\/w:r><\/w:del>/);
});

test('deleting text this author inserted takes it back; editing another author\'s w:del is refused', async () => {
  const pkg = await tracked(['abc']);
  const p = pkg.body.paragraphs[0];
  p.insertText('XY', 'Start');
  assert.equal(p.text, 'XYabc');
  p.search('XY')[0].delete();
  assert.equal(p.text, 'abc');
  assert.equal(p.p.content.some((el) => el.name.localPart === 'ins'), false, 'the emptied w:ins went too');

  // a segment inside a w:del never reaches the accepted view, so the refusal is on the primitive
  const tracker = pkg.changeTracker;
  assert.throws(() => tracker.assertEditable({ kind: 'del', element: {}, value: { author: 'Bob', id: 9 }, items: [], owner: [] }),
    /Cannot edit text inside a w:del \(deleted by Bob\)/);
});

test('Font and paragraph properties keep the old ones in w:rPrChange and w:pPrChange', async () => {
  const pkg = await tracked(['Second paragraph here']);
  const p = pkg.body.paragraphs[0];
  p.search('Second')[0].font.bold = true;
  p.style = 'Heading1';
  p.alignment = 'Centered';
  const xml = await xmlOf(pkg);
  assert.match(xml, at(/<w:rPr><w:b\/><w:bCs\/><w:rPrChange w:id="1"@UTC w:author="Ada" w:date="@DATE"><w:rPr\/><\/w:rPrChange><\/w:rPr>/));
  assert.match(xml, at(/<w:pPrChange w:id="2"@UTC w:author="Ada" w:date="@DATE"><w:pPr\/><\/w:pPrChange>/));
  assert.equal(xml.includes('xsi:type'), false, 'w:pPrChange/w:pPr is a CT_PPrBase, no xsi:type');
  // one w:pPrChange only: the first write keeps the original
  assert.equal(xml.match(/<w:pPrChange/g).length, 1);

  const kinds = pkg.body.getTrackedChanges().map((c) => [c.type, c.target.kind]);
  assert.deepEqual(kinds, [['Formatted', 'paragraphProperties'], ['Formatted', 'runProperties']]);
});

test('the original in w:pPrChange is a CT_PPrBase: no w:rPr, no w:sectPr, no xsi:type', async () => {
  // objects 0.1.4's deepCopyAsSync types the copy as the base and drops what it does not declare
  // (CR-002 section 15); before it, the three properties were deleted by hand.
  const pkg = await tracked(['A paragraph']);
  const inserted = pkg.body.insertParagraph('New paragraph', 'End');
  assert.ok(inserted.p.pPr.rPr.ins, 'the mark of a tracked new paragraph is an insertion');
  inserted.p.pPr.pStyle = { val: 'Heading1' };   // on the tree: the next tracked write records it
  inserted.alignment = 'Centered';
  const xml = await xmlOf(pkg);
  const recorded = xml.match(/<w:pPrChange [^>]*>.*?<\/w:pPrChange>/g);
  assert.equal(recorded.length, 1);
  assert.match(recorded[0], /<w:pStyle w:val="Heading1"\/>/, 'the style it had is in the original');
  assert.equal(recorded[0].includes('<w:rPr'), false, 'CT_PPrBase declares no w:rPr');
  assert.equal(recorded[0].includes('<w:sectPr'), false, 'nor a w:sectPr');
  assert.equal(xml.includes('xsi:type'), false, 'no xsi:type on w:pPrChange/w:pPr');
});

test('a formatting change records the properties that were there, and reject puts them back', async () => {
  const pkg = await tracked(['abc']);
  const p = pkg.body.paragraphs[0];
  p.font.italic = true;                    // untracked baseline written through the tracker
  const run = p.runs[0].value;
  assert.ok(run.rPr.rPrChange, 'w:rPrChange recorded');
  assert.deepEqual(run.rPr.rPrChange.rPr.egrPrBase, [], 'nothing was set before');
  p.font.bold = true;
  assert.equal(p.p.content[0].value.rPr.rPrChange.id, 1, 'still the first original');
  const change = p.getTrackedChanges().find((c) => c.target.kind === 'runProperties');
  change.reject();
  assert.equal(p.runs[0].value.rPr, undefined, 'back to no direct formatting');
});

test('insertParagraph marks the new mark inserted; delete() marks the mark deleted', async () => {
  const pkg = await tracked(['one', 'two']);
  const body = pkg.body;
  const fresh = body.insertParagraph('three', 'End');
  let xml = await xmlOf(pkg);
  assert.match(xml, /<w:p><w:pPr><w:rPr><w:ins w:id="1"[^>]*\/><\/w:rPr><\/w:pPr><w:ins w:id="2"[^>]*><w:r><w:t>three<\/w:t><\/w:r><\/w:ins><\/w:p>/);
  assert.equal(fresh.text, 'three');

  body.paragraphs[1].delete();
  xml = await xmlOf(pkg);
  assert.match(xml, /<w:pPr><w:rPr><w:del w:id="4"[^>]*\/><\/w:rPr><\/w:pPr><w:del w:id="3"[^>]*><w:r><w:delText>two<\/w:delText><\/w:r><\/w:del>/);
  assert.equal(body.paragraphs.length, 3, 'the paragraph is still there while the change is pending');
  // body.text's form, a mark \r per paragraph but the last (check 48), in each view what its resolution leaves: the
  // original, Reject All's, without the inserted paragraph or its mark; Word's default view, Accept All's, without the
  // deleted text or its mark (CR-012 section 19)
  assert.equal(body.getText({ view: 'original' }), 'one\rtwo');
  assert.equal(body.text, 'one\rthree');

  assert.equal(xml.includes('pPrChange'), false, 'the next paragraph has the same properties: nothing recorded on it');

  // a paragraph this author inserted is taken back outright
  fresh.delete();
  assert.deepEqual(body.paragraphs.map((q) => q.text), ['one', '']);
  assert.throws(() => body.paragraphs[1].delete(), /already marked deleted/);

  // deleting a whole paragraph carries nothing to the next one, as Word does (test/README.md check 33:
  // the body paragraph untouched, Normal after Accept All); Word's carry of a deleted mark's properties
  // (CR-002 section 38 item 2) is for a mark deleted alone with text kept, which this API cannot do,
  // and 0.3.1's carry here turned an agent's new heading into body text (the editor's finding)
  const make = async () => {
    const h = await tracked(['A heading deleted whole', 'The body paragraph after it.']);
    h.changeTrackingMode = 'Off';
    h.body.paragraphs[0].styleBuiltIn = 'Heading2';
    h.changeTrackingMode = 'TrackAll';
    h.body.paragraphs[0].delete();
    return h;
  };
  const heading = await make();
  const hx = await xmlOf(heading);
  assert.match(hx, at(/<w:p><w:pPr><w:pStyle w:val="Heading2"\/><w:rPr><w:del w:id="2"@UTC w:author="Ada" w:date="@DATE"\/><\/w:rPr><\/w:pPr><w:del w:id="1"[^>]*><w:r><w:delText>A heading deleted whole<\/w:delText><\/w:r><\/w:del><\/w:p>/));
  assert.match(hx, /<w:p><w:r><w:t>The body paragraph after it\.<\/w:t><\/w:r><\/w:p>/, 'the next paragraph untouched');
  assert.equal(hx.includes('pPrChange'), false);
  heading.body.acceptAll();
  assert.deepEqual(heading.body.paragraphs.map((q) => [q.text, q.style]), [['The body paragraph after it.', 'Normal']]);
  const back = await make();
  back.body.rejectAll();
  assert.deepEqual(back.body.paragraphs.map((q) => [q.text, q.style]), [['A heading deleted whole', 'Heading 2'], ['The body paragraph after it.', 'Normal']]);
});

test('alignment: a value the style already gives is not written, as Word\'s Ctrl+L removes it (tracking off and on)', async () => {
  // the editor's measure-word2010.docx and measure-word15.docx, 2026-09-30 (tracking off) and check 26 (on)
  const pkg = await untracked(['Centred by hand.']);
  const p = pkg.body.paragraphs[0];
  p.alignment = 'Centered';
  assert.match(await xmlOf(pkg), /<w:pPr><w:jc w:val="center"\/><\/w:pPr>/);
  p.alignment = 'Left';
  assert.equal(p.alignment, 'Left');
  assert.equal((await xmlOf(pkg)).includes('<w:jc'), false, 'no w:jc where Normal is left-aligned');
  assert.equal((await xmlOf(pkg)).includes('<w:pPr'), false, 'and no empty w:pPr left (the editor\'s finding on 0.3.1)');
  assert.equal(p.formatting({ direct: true }).alignment, 'Unknown', 'no direct value');
  p.alignment = 'Right';
  assert.match(await xmlOf(pkg), /<w:jc w:val="right"\/>/, 'a value the style does not give is written');
  // and with tracking on, the same through the settle
  const on = await tracked(['Centred by hand.']);
  on.body.paragraphs[0].alignment = 'Centered';
  on.body.paragraphs[0].alignment = 'Left';
  assert.equal((await xmlOf(on)).includes('<w:pPr'), false, 'no w:pPr left at all (check 26)');
});

test('table rows: w:trPr/w:ins and w:trPr/w:del, and an inserted table marks every row', async () => {
  const pkg = await tracked([]);
  const body = pkg.body;
  pkg.changeTrackingMode = 'Off';
  await body.insertXml('<w:tbl><w:tr><w:tc><w:p><w:r><w:t>r1</w:t></w:r></w:p></w:tc></w:tr><w:tr><w:tc><w:p><w:r><w:t>r2</w:t></w:r></w:p></w:tc></w:tr></w:tbl>', 'End');
  pkg.changeTrackingMode = 'TrackAll';
  const rows = body.tables[0].element.value.content.filter((el) => el.name.localPart === 'tr');
  pkg.changeTracker.markRowDeleted(rows[0].value);
  pkg.changeTracker.markRowInserted(rows[1].value);
  const xml = await xmlOf(pkg);
  assert.match(xml, /<w:tr><w:trPr><w:del w:id="1"[^>]*\/><\/w:trPr>/);
  assert.match(xml, /<w:tr><w:trPr><w:ins w:id="2"[^>]*\/><\/w:trPr>/);
  // a row's text as Office JS gives it: the cells, then \r\n (checks 30 and 31)
  assert.deepEqual(body.getTrackedChanges().map((c) => [c.type, c.target.kind, c.text]), [['Deleted', 'row', 'r1\r\n'], ['Added', 'row', 'r2\r\n']]);
  assert.equal(body.acceptAll(), 2);
  assert.equal(body.text, 'r2\r\n', "a row ended by \\r\\n, as Office JS's body.text has it in Word's default view (checks 31 and 51)");

  // a table inserted while tracking marks each row and each paragraph
  const [added] = await body.insertXml('<w:tbl><w:tr><w:tc><w:p><w:r><w:t>new</w:t></w:r></w:p></w:tc></w:tr></w:tbl>', 'End');
  const tr = added.element.value.content[0].value;
  assert.ok(tr.trPr.ins, 'the row is an insertion');
  assert.ok(tr.content[0].value.content[0].value.pPr.rPr.ins, 'and so is the paragraph mark');
});

test('revision ids start above the highest annotation id in the parts already unmarshalled', async () => {
  const pkg = await WordprocessingMLPackage.load(await fixture('tracked-changes.docx'));
  pkg.author = { name: 'Ada' };
  pkg.trackedChangeDate = DATE;
  const body = await pkg.getBody();
  await pkg.setChangeTrackingMode('TrackAll');
  body.paragraphs[0].insertText('Q', 'Start');
  const change = body.getTrackedChanges().find((c) => c.author === 'Ada');
  assert.ok(change.id > 2, `above the fixture's w:ins 1 and w:del 2, got ${change.id}`);
});

test('getTrackedChanges over a Word fixture; accept and reject of each kind', async () => {
  const load = async () => {
    const pkg = await WordprocessingMLPackage.load(await fixture('tracked-changes.docx'));
    return { pkg, body: await pkg.getBody() };
  };
  const { body } = await load();
  const changes = body.getTrackedChanges();
  assert.deepEqual(changes.map((c) => [c.type, c.target.kind, c.author, c.text]), [
    ['Added', 'run', 'Jason Harrop', 'An insertion'],
    ['Deleted', 'run', 'Jason Harrop', ' A deletion'],
  ]);
  // w:date="2007-12-09T10:14:00Z" and no w16du:dateUtc: Word's local wall-clock time, as Office JS reads it
  assert.equal(changes[0].date.toISOString(), new Date(2007, 11, 9, 10, 14).toISOString());
  assert.equal(changes[0].id, 1);
  const p = changes[0].paragraph;
  assert.equal(p.text, 'Here is some change tracking. An insertion Followed by.');
  assert.equal(p.getText({ view: 'original' }), 'Here is some change tracking.  Followed by A deletion.');
  assert.deepEqual([changes[0].getRange().start, changes[0].getRange().end], [30, 42]);
  assert.deepEqual([changes[1].getRange().start, changes[1].getRange().end], [54, 54], 'a deletion is collapsed where it sits');
  assert.equal(p.getTrackedChanges().length, 2);
  assert.equal(p.getRange('Whole').getTrackedChanges().length, 2);
  assert.equal(new (Object.getPrototypeOf(p.getRange()).constructor)(p, 0, 5).getTrackedChanges().length, 0, 'a span before both');

  // accept all: the insertion is unwrapped, the deletion removed, nothing left
  const accepted = await load();
  assert.equal(accepted.body.acceptAll(), 2);
  assert.equal(accepted.body.getTrackedChanges().length, 0);
  const acceptedP = accepted.body.paragraphs.find((q) => q.text.startsWith('Here is some'));
  assert.equal(acceptedP.text, 'Here is some change tracking. An insertion Followed by.');
  const acceptedXml = await xmlOf(accepted.pkg);
  assert.equal(acceptedXml.includes('<w:ins '), false);
  assert.equal(acceptedXml.includes('<w:del '), false);
  assert.equal(acceptedXml.includes('<w:delText'), false);

  // reject all: the insertion goes, the deletion comes back as w:t
  const rejected = await load();
  assert.equal(rejected.body.rejectAll(), 2);
  assert.equal(rejected.body.getTrackedChanges().length, 0);
  const rejectedP = rejected.body.paragraphs.find((q) => q.text.startsWith('Here is some'));
  assert.equal(rejectedP.text, 'Here is some change tracking.  Followed by A deletion.');
  const rejectedXml = await xmlOf(rejected.pkg);
  assert.equal(rejectedXml.includes('<w:delText'), false);
  assert.match(rejectedXml, /<w:t xml:space="preserve"> A deletion<\/w:t>/);
});

test('accept and reject of a paragraph mark join the paragraphs, as docx4j AcceptTrackedChanges does', async () => {
  // a paragraph's text and mark are one change, as Office JS lists them (CR-002 section 29, check 22)
  const deleted = await tracked(['one', 'two']);
  deleted.body.paragraphs[0].delete();
  assert.equal(deleted.body.acceptAll(), 1);
  assert.deepEqual(deleted.body.paragraphs.map((q) => q.text), ['two'], 'the deleted mark joined the two');

  const inserted = await tracked(['one']);
  inserted.body.insertParagraph('two', 'End');
  assert.equal(inserted.body.rejectAll(), 1);
  assert.deepEqual(inserted.body.paragraphs.map((q) => q.text), ['one'], 'the inserted paragraph went');

  const kept = await tracked(['one']);
  kept.body.insertParagraph('two', 'End');
  assert.equal(kept.body.acceptAll(), 1);
  assert.deepEqual(kept.body.paragraphs.map((q) => q.text), ['one', 'two']);
  const xml = await xmlOf(kept);
  assert.equal(xml.includes('<w:ins'), false);
});

test('replaceText: counts, offsets with several matches per paragraph, tracked and not', async () => {
  const plainPkg = await untracked(['a b a b a', 'none here', 'and a here']);
  assert.equal(plainPkg.body.replaceText('a', 'X'), 5);
  assert.deepEqual(plainPkg.body.paragraphs.map((q) => q.text), ['X b X b X', 'none here', 'Xnd X here']);
  assert.equal(plainPkg.body.paragraphs[0].replaceText('X', 'zz'), 3);
  assert.equal(plainPkg.body.paragraphs[0].text, 'zz b zz b zz');

  const pkg = await tracked(['a b a b a']);
  const p = pkg.body.paragraphs[0];
  assert.equal(p.replaceText('a', 'XY'), 3);
  assert.equal(p.text, 'XY b XY b XY');
  assert.equal(p.getText({ view: 'original' }), 'a b a b a');
  const xml = await xmlOf(pkg);
  assert.equal(xml.match(/<w:del /g).length, 3);
  assert.equal(xml.match(/<w:ins /g).length, 3);
  assert.equal(pkg.body.acceptAll(), 6);
  assert.equal(p.text, 'XY b XY b XY');

  // a range restricts the replacement to its span
  const inRange = await tracked(['a b a b a']);
  const q = inRange.body.paragraphs[0];
  const range = q.search('a b a')[0];
  assert.equal(range.replaceText('a', 'Z'), 2);
  assert.equal(q.text, 'Z b Z b a');
});

test('Table: addRows, insertRows, deleteRows, row delete and table delete are tracked', async () => {
  const pkg = await tracked([]);
  const body = pkg.body;
  pkg.changeTrackingMode = 'Off';
  const table = body.insertTable(2, 2, 'End', [['a', 'b'], ['c', 'd']]);
  pkg.changeTrackingMode = 'TrackAll';

  const [added] = table.addRows('End', 1, [['e', 'f']]);
  assert.ok(added.tr.trPr.ins, 'w:trPr/w:ins on the added row');
  assert.ok(added.cells[0].body.paragraphs[0].p.pPr.rPr.ins, 'and its paragraph marks are insertions');
  assert.match(await xmlOf(pkg), at(/<w:trPr><w:ins w:id="1"@UTC w:author="Ada" w:date="@DATE"\/><\/w:trPr>/));

  const [between] = table.rows[0].insertRows('After', 1, [['x', 'y']]);
  assert.ok(between.tr.trPr.ins, 'insertRows marks the row inserted too');

  table.rows[0].delete();
  assert.ok(table.rows[0].tr.trPr.del, 'a deleted row stays and takes w:trPr/w:del');
  assert.equal(table.rowCount, 4, 'nothing is removed while the change is pending');

  table.deleteRows(2, 1);
  assert.ok(table.rows[2].tr.trPr.del);

  const kinds = body.getTrackedChanges().filter((c) => c.target.kind === 'row').map((c) => c.type);
  assert.deepEqual(kinds, ['Deleted', 'Added', 'Deleted', 'Added']);

  // accepting: the deleted rows go, the added ones stay
  assert.ok(body.acceptAll() > 0);
  assert.deepEqual(table.values, [['x', 'y'], ['e', 'f']]);
  assert.equal((await xmlOf(pkg)).includes('<w:trPr>'), false, 'no revision left on any row');

  // a whole table deleted is every row marked deleted
  const second = await tracked([]);
  second.changeTrackingMode = 'Off';
  const t2 = second.body.insertTable(2, 1, 'End', [['p'], ['q']]);
  second.changeTrackingMode = 'TrackAll';
  t2.delete();
  assert.equal(second.body.tables.length, 1, 'the table is still there');
  assert.deepEqual(t2.rows.map((r) => r.tr.trPr.del !== undefined), [true, true]);
  assert.equal(second.body.acceptAll(), 1, 'two touching deleted rows are one change, as Office JS lists them (check 31)');
  assert.equal(second.body.tables.length, 0, 'its last row accepted away, the table goes with it (section 37)');

  // and a table inserted while tracking marks every row and paragraph
  const third = await tracked([]);
  const t3 = third.body.insertTable(1, 1, 'End', [['z']]);
  assert.ok(t3.rows[0].tr.trPr.ins);
  assert.ok(t3.rows[0].cells[0].body.paragraphs[0].p.pPr.rPr.ins);
});

test('a deleted row marks its cells: w:delText, w:del on every paragraph mark, one change, accept and reject', async () => {
  const pkg = await tracked([]);
  const body = pkg.body;
  pkg.changeTrackingMode = 'Off';
  const table = body.insertTable(2, 2, 'End', [['a', 'b'], ['c', 'd']]);
  pkg.changeTrackingMode = 'TrackAll';

  table.deleteRows(0, 1);
  const row = table.rows[0];
  assert.ok(row.tr.trPr.del, 'w:trPr/w:del on the row');
  for (const cell of row.cells) {
    assert.ok(cell.body.paragraphs[0].p.pPr.rPr.del, 'and w:pPr/w:rPr/w:del on every paragraph mark');
  }
  const xml = await xmlOf(pkg);
  assert.match(xml, /<w:delText>a<\/w:delText>/, 'the cell text is w:delText, so Word strikes it out');
  assert.match(xml, /<w:delText>b<\/w:delText>/);
  assert.equal(xml.includes('<w:t>a</w:t>'), false, 'and no w:t is left in the deleted row');
  assert.match(xml, /<w:del w:id="\d+"[^>]*><w:r><w:delText>a<\/w:delText><\/w:r><\/w:del>/);

  // Office JS reports the row, not the markup inside it: one change (CR-002 section 13)
  const changes = body.getTrackedChanges();
  assert.deepEqual(changes.map((c) => [c.type, c.target.kind]), [['Deleted', 'row']]);
  assert.equal(changes[0].text, 'a\tb\r\n');

  // rejecting brings the row back, content readable
  body.rejectAll();
  assert.deepEqual(table.values, [['a', 'b'], ['c', 'd']]);
  assert.equal(body.getTrackedChanges().length, 0);
  assert.equal((await xmlOf(pkg)).includes('w:delText'), false, 'and no deleted text is left');

  // accepting takes the row away
  table.deleteRows(0, 1);
  assert.equal(body.acceptAll(), 1);
  assert.deepEqual(table.values, [['c', 'd']]);

  // the same for a whole table deleted, and for an inserted row deleted again
  const second = await tracked([]);
  second.changeTrackingMode = 'Off';
  const t2 = second.body.insertTable(1, 1, 'End', [['p']]);
  second.changeTrackingMode = 'TrackAll';
  t2.delete();
  assert.match(await second.getMainDocumentPart().getXml(), /<w:delText>p<\/w:delText>/);
  assert.equal(second.body.getTrackedChanges().length, 1, 'one change for the one row');
  second.body.rejectAll();
  assert.deepEqual(second.body.tables[0].values, [['p']]);

  const third = await tracked([]);
  const t3 = third.body.insertTable(1, 1, 'End', [['z']]);      // inserted while tracking
  assert.equal(third.body.getTrackedChanges().length, 1, 'an inserted row reports once too');
  t3.rows[0].delete();
  const rowChanges = third.body.getTrackedChanges();
  // and the paragraph insertTable puts after a table at a body's End (CR-038 D2), its mark inserted
  assert.deepEqual(rowChanges.map((c) => c.type), ['Added', 'Deleted', 'Added']);
  assert.equal(t3.rows[0].cells[0].body.paragraphs.length, 1, 'the cell keeps its paragraph');
  assert.equal(third.body.acceptAll(), 3);
  assert.equal(third.body.tables.length, 0, 'no w:tbl without rows is left (section 37)');
});

test('a comment made while tracking is on is a comment, not an insertion', async () => {
  const pkg = await tracked(['The quick brown fox jumps']);
  const body = pkg.body;
  const p = body.paragraphs[0];
  const comment = await p.getRange().search('brown')[0].insertComment('Which brown?');
  assert.equal(comment.content, 'Which brown?');
  const xml = await xmlOf(pkg);
  // no revision anywhere in the document part: the markers and the reference run are not tracked
  assert.equal(xml.includes('<w:ins'), false, 'no w:ins around the markers or the reference run');
  assert.equal(xml.includes('<w:del'), false);
  assert.equal(p.text, 'The quick brown fox jumps', 'the text is untouched');
  assert.equal(body.getTrackedChanges().length, 0);
  assert.equal((await body.getComments()).length, 1);

  // a comment on an insertion, as Word writes it (the editor's measure-word15.docx, CR-002 section 38):
  // the range start inside the w:ins, the end marker and the reference run after it
  const inserted = await tracked(['before after']);
  const q = inserted.body.paragraphs[0];
  q.search('before')[0].insertText('NEW', 'Replace');
  await q.search('NEW')[0].insertComment('on the insertion');
  const insXml = await xmlOf(inserted);
  assert.match(insXml, /<w:ins w:id="1"[^>]*><w:commentRangeStart w:id="0"\/><w:r><w:t>NEW<\/w:t><\/w:r><\/w:ins><w:commentRangeEnd w:id="0"\/><w:r>/, 'the start inside, the end and the reference outside');
  assert.equal(inserted.body.getTrackedChanges().length, 2, 'the deletion and the insertion; the comment is no change');
  // on part of an insertion: the w:ins is closed at the range's end and the rest is a new one, so
  // the anchor stays narrow (Word 2010 and Word 15 alike)
  const part = await tracked(['Kept. ']);
  const r = part.body.paragraphs[0];
  r.insertText('The tenant pays rent monthly in advance.', 'End');
  const onWord = await r.search('monthly')[0].insertComment('M1');
  const partXml = await xmlOf(part);
  assert.match(partXml, /<w:ins w:id="1"[^>]*><w:r><w:t xml:space="preserve">The tenant pays rent <\/w:t><\/w:r><w:commentRangeStart w:id="0"\/><w:r><w:t>monthly<\/w:t><\/w:r><\/w:ins><w:commentRangeEnd w:id="0"\/><w:r><w:rPr><w:rStyle w:val="CommentReference"\/><\/w:rPr><w:commentReference w:id="0"\/><\/w:r><w:ins w:id="2"[^>]*><w:r><w:t xml:space="preserve"> in advance\.<\/w:t><\/w:r><\/w:ins><\/w:p>/);
  assert.equal(onWord.getRanges()[0].text, 'monthly');
  // the reference run between the halves has no text and keeps nothing apart: one change, as Office JS
  // listed Word's own form (check 32, A1)
  assert.deepEqual(part.body.getTrackedChanges().map((c) => c.text), ['The tenant pays rent monthly in advance.']);
  // rejecting the insertion removes the comment with its text, as Word does (check 32: nothing listed,
  // no marker, no comment); accepting leaves it on its word
  const rejected = await tracked(['Kept. ']);
  rejected.body.paragraphs[0].insertText('The tenant pays rent monthly in advance.', 'End');
  await rejected.body.paragraphs[0].search('monthly')[0].insertComment('M1');
  assert.equal(rejected.body.rejectAll(), 1);
  assert.match(await xmlOf(rejected), /<w:p[^>]*><w:r><w:t xml:space="preserve">Kept\. <\/w:t><\/w:r><\/w:p>/, 'no marker and no reference run left');
  assert.deepEqual([...rejected.pendingCommentRemovals], [0], 'the entry goes when the comments are next read or the package saved');
  assert.equal((await rejected.body.getComments()).length, 0);
  assert.equal(rejected.pendingCommentRemovals.size, 0);
  const saved = await WordprocessingMLPackage.load(await rejected.save());
  assert.equal((await (await saved.getBody()).getComments()).length, 0);
  assert.equal((await saved.getMainDocumentPart().getXml()).includes('comment'), false);
  // the same through a save alone, the comments never read after the reject
  const unread = await tracked(['Kept. ']);
  unread.body.paragraphs[0].insertText('The tenant pays rent monthly in advance.', 'End');
  await unread.body.paragraphs[0].search('monthly')[0].insertComment('M1');
  unread.body.rejectAll();
  const reloaded = await WordprocessingMLPackage.load(await unread.save());
  assert.equal((await (await reloaded.getBody()).getComments()).length, 0);
  part.body.acceptAll();
  assert.equal((await part.body.getComments())[0].getRanges()[0].text, 'monthly');
  assert.equal((await xmlOf(part)).includes('<w:ins'), false);
  // a comment on deleted text goes when the deletion is accepted, when its start marker was inside
  // the w:del (Word's form, check 32 A3), and stays when the deletion is rejected
  const inside = await tracked(['The tenant pays rent monthly in advance.']);
  inside.changeTrackingMode = 'Off';
  await inside.body.insertXml('<w:p><w:del w:id="11" w:author="Claude" w:date="2026-09-30T13:34:00Z"><w:r><w:delText xml:space="preserve">The tenant pays rent </w:delText></w:r><w:commentRangeStart w:id="7"/><w:r><w:delText>monthly</w:delText></w:r></w:del><w:commentRangeEnd w:id="7"/><w:r><w:rPr><w:rStyle w:val="CommentReference"/></w:rPr><w:commentReference w:id="7"/></w:r><w:del w:id="13" w:author="Claude" w:date="2026-09-30T13:34:00Z"><w:r><w:delText xml:space="preserve"> in advance.</w:delText></w:r></w:del><w:r><w:t>Kept after.</w:t></w:r></w:p>', 'End');
  await inside.body.paragraphs[1].search('Kept after.')[0].insertComment('other');          // the comments part exists, 7 has no entry yet
  assert.equal((await inside.body.getComments()).length, 1);
  inside.body.acceptAll();
  assert.equal(inside.body.paragraphs[1].text, 'Kept after.');
  assert.equal((await xmlOf(inside)).includes('w:id="7"'), false, 'marker 7 and its reference gone');
  // a comment whose markers lay outside the revision - this package's own form before 0.3.1 - goes
  // whole when its text goes, as Word 365 removed one on Reject All in the editor's review-for-word.docx
  // (Word 2010 and Word 15 kept it, the range markers dropped; CR-002 sections 38 and 54)
  const deleted = await tracked(['The tenant pays rent monthly in advance.']);
  deleted.changeTrackingMode = 'Off';
  await deleted.body.paragraphs[0].search('monthly')[0].insertComment('M1');
  deleted.changeTrackingMode = 'TrackAll';
  deleted.body.paragraphs[0].search('rent monthly in')[0].delete();
  assert.equal((await deleted.body.getComments()).length, 1);
  deleted.body.acceptAll();
  assert.equal(deleted.body.paragraphs[0].text, 'The tenant pays  advance.');
  assert.equal((await xmlOf(deleted)).includes('comment'), false, 'no marker and no reference run left');
  assert.equal((await deleted.body.getComments()).length, 0, 'the comment goes');
  const kept = await tracked(['The tenant pays rent monthly in advance.']);
  kept.changeTrackingMode = 'Off';
  await kept.body.paragraphs[0].search('monthly')[0].insertComment('M1');
  kept.changeTrackingMode = 'TrackAll';
  kept.body.paragraphs[0].search('rent monthly in')[0].delete();
  kept.body.rejectAll();
  assert.equal((await kept.body.getComments())[0].getRanges()[0].text, 'monthly');
  // a comment reaching beyond the rejected insertion keeps its markers where the text was (not measured)
  const beyond = await tracked(['Kept. Stays.']);
  beyond.body.paragraphs[0].search('Kept.')[0].insertText(' NEW', 'After');
  await beyond.body.paragraphs[0].search('NEW Stays')[0].insertComment('M1');
  beyond.body.rejectAll();
  assert.equal((await beyond.body.getComments())[0].getRanges()[0].text, ' Stays');
  assert.equal(inserted.body.getTrackedChanges().filter((c) => c.target.kind === 'run').length, 2, 'still just the del and the ins');
  assert.equal((await inserted.body.getComments()).length, 1);
});

test('a content control inherits tracking from the paragraph primitives', async () => {
  const pkg = await tracked([]);
  const body = pkg.body;
  pkg.changeTrackingMode = 'Off';
  await body.insertXml('<w:sdt><w:sdtPr><w:tag w:val="t"/></w:sdtPr><w:sdtContent><w:p><w:r><w:t>inside</w:t></w:r></w:p></w:sdtContent></w:sdt>', 'End');
  pkg.changeTrackingMode = 'TrackAll';
  const control = body.contentControls[0];
  control.insertText(' more', 'End');
  assert.equal(control.text, 'inside more');
  assert.match(await xmlOf(pkg), /<w:ins w:id="1"[^>]*><w:r><w:t xml:space="preserve"> more<\/w:t><\/w:r><\/w:ins>/);
  assert.deepEqual(body.getTrackedChanges().map((c) => c.type), ['Added']);
});

test('the Word shim: document.changeTrackingMode delegates and getTrackedChanges reports', async () => {
  const { Word } = await import('../dist/office-js/index.mjs');
  const pkg = await tracked(['The quick brown fox']);
  await Word.run(pkg, async (context) => {
    const doc = context.document;
    assert.equal(doc.changeTrackingMode, 'TrackAll');
    doc.changeTrackingMode = 'Off';
    assert.equal(pkg.changeTrackingMode, 'Off', 'the shim writes the package');
    doc.changeTrackingMode = 'TrackAll';
    doc.body.search('brown').items[0].insertText('red', 'Replace');
    await context.sync();
    const collection = doc.getTrackedChanges();
    assert.ok(Array.isArray(collection.items), 'the shim hands back a collection with items, as Office JS does');
    const changes = collection.items;
    assert.deepEqual(changes.map((c) => [c.type, c.author, c.text]), [['Added', 'Ada', 'red'], ['Deleted', 'Ada', 'brown']]);
  });
  assert.equal(pkg.body.text, 'The quick red fox');
});

test('an untouched tracked-changes fixture round trips byte for byte', async () => {
  const original = await fixture('tracked-changes.docx');
  const pkg = await WordprocessingMLPackage.load(original);
  const saved = await pkg.save();
  const before = new ZipPartStore(original);
  const after = new ZipPartStore(saved);
  assert.deepEqual(new Set(after.partNames()), new Set(before.partNames()));
  for (const name of after.partNames()) {
    if (name === '[Content_Types].xml' || name.endsWith('.rels')) continue;
    assert.ok(bytesEqual(before.loadSync(name), after.loadSync(name)), `${name} byte-identical`);
  }
});

// CR-002 section 28.2: the annotation id counter must be above every id in the DOCUMENT, not only
// in the parts that happen to be unmarshalled. A revision in an unread footnote, endnote, header or
// comment part did not raise it, so the next id collided with one already in use - ECMA-376
// 17.13.5.4 makes that one id space. `seedAnnotationIds()` reads the untouched parts privately
// (CR-001 Phase D's device), so they keep their byte-for-byte round trip.
test('a revision id is above every id in the document, not only in the parts read', async () => {
  const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
  // a document whose footnotes part carries a high revision id, and which nothing has unmarshalled
  const source = await WordprocessingMLPackage.createPackage();
  const main = source.getMainDocumentPart();
  const { FootnotesPart } = await import('../dist/index.mjs');
  const footnotes = new FootnotesPart();
  footnotes.setXml(`<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:footnotes xmlns:w="${W}">`
    + '<w:footnote w:id="1"><w:p><w:ins w:id="9100" w:author="Bob" w:date="2026-01-01T00:00:00Z">'
    + '<w:r><w:t>a tracked footnote</w:t></w:r></w:ins></w:p></w:footnote></w:footnotes>');
  main.addTargetPart(footnotes);
  source.body.insertParagraph('Body text', 'End');

  const pkg = await WordprocessingMLPackage.load(await source.save());
  assert.equal(pkg.getMainDocumentPart().footnotesPart?.isUnmarshalled, false, 'the footnotes part is untouched');

  // the async setter seeds the floor, so the id cannot collide
  await pkg.getMainDocumentPart().getContents();
  pkg.author = { name: 'Ada' };
  await pkg.setChangeTrackingMode('TrackAll');
  assert.ok(pkg.annotationIdFloor >= 9100, `floor ${pkg.annotationIdFloor} is above the footnote's id`);
  const p = pkg.body.paragraphs[0];
  p.getRange('End').insertText(' and more', 'End');
  const ins = [...(await pkg.getMainDocumentPart().getContents()).body.content]
    .flatMap((e) => e.value?.content ?? []).map((e) => e.value).filter((v) => v?.TYPE_NAME === 'org_docx4j_wml.RunIns');
  assert.ok(ins.length >= 1, 'the edit was tracked');
  assert.ok(ins.every((v) => v.id > 9100), `ids ${ins.map((v) => v.id)} are above the footnote's 9100`);

  // and reading it did not cost the footnotes part its round trip
  assert.equal(pkg.getMainDocumentPart().footnotesPart.isUnmarshalled, false, 'still not unmarshalled');
  const saved = new ZipPartStore(await pkg.save());
  const original = new ZipPartStore(await source.save());
  assert.deepEqual(saved.loadSync('word/footnotes.xml'), original.loadSync('word/footnotes.xml'));
});

// CR-002 section 28.2: Word stamps a revision to the minute, and groups adjacent revisions by
// author and timestamp; a per-second stamp makes one change of every keystroke run.
test('a revision dated now is stamped to the minute, and an explicit date is untouched', async () => {
  const pkg = await WordprocessingMLPackage.createPackage();
  pkg.author = { name: 'Ada' };
  pkg.body.insertParagraph('text', 'End');
  pkg.changeTrackingMode = 'TrackAll';
  pkg.body.paragraphs[0].getRange('End').insertText(' more', 'End');
  const changes = pkg.body.getTrackedChanges();
  assert.equal(changes.length, 1);
  assert.equal(changes[0].date.getUTCSeconds(), 0, 'seconds zero');
  assert.equal(changes[0].date.getUTCMilliseconds(), 0, 'milliseconds zero');
  const xml = await pkg.getMainDocumentPart().getXml();
  assert.match(xml, /w:date="\d{4}-\d{2}-\d{2}T\d{2}:\d{2}:00Z"/, 'written with :00 seconds');

  // two edits a moment apart carry the same stamp, which is what lets Word group them
  pkg.body.paragraphs[0].getRange('End').insertText(' and more', 'End');
  const dates = pkg.body.getTrackedChanges().map((c) => c.date.toISOString());
  assert.equal(new Set(dates).size, 1, `one timestamp for both edits, got ${dates.join(', ')}`);

  // an explicit date is the caller's business and is not truncated
  const exact = new Date(Date.UTC(2026, 8, 16, 10, 30, 45, 250));
  const p2 = await WordprocessingMLPackage.createPackage();
  p2.author = { name: 'Ada' };
  p2.trackedChangeDate = exact;
  p2.body.insertParagraph('text', 'End');
  p2.changeTrackingMode = 'TrackAll';
  p2.body.paragraphs[0].getRange('End').insertText('!', 'End');
  assert.equal(p2.body.getTrackedChanges()[0].date.getUTCSeconds(), 45, 'the caller\'s seconds kept');
});

// CR-002 section 28.1: an editor's agent records its edits as itself, in a room whose
// w:trackRevisions belongs to the document. So withTracking must leave no trace of itself: not in
// the settings part, not in a settings part it created, not in trackingPending, and not in the
// cached mode a later read reports.
test('withTracking records revisions without touching the document\'s setting', async () => {
  const pkg = await WordprocessingMLPackage.createPackage();
  pkg.author = { name: 'Ada' };
  pkg.body.insertParagraph('text', 'End');
  const settings = pkg.getMainDocumentPart().documentSettingsPart;
  const before = await settings.getXml();
  assert.equal(pkg.changeTrackingMode, 'Off');

  const date = new Date(Date.UTC(2026, 8, 27, 9, 15, 0));
  const returned = await pkg.withTracking({ author: { name: 'Agent', initials: 'AG' }, date }, () => {
    pkg.body.paragraphs[0].getRange('End').insertText(' from the agent', 'End');
    return 'result';
  });
  assert.equal(returned, 'result', 'the value of fn is returned');

  const changes = pkg.body.getTrackedChanges();
  assert.equal(changes.length, 1);
  assert.equal(changes[0].author, 'Agent');
  assert.equal(changes[0].date.toISOString(), date.toISOString());

  // and nothing of the call survives it
  assert.equal(pkg.changeTrackingMode, 'Off', 'the mode is as it was');
  assert.equal(pkg.author.name, 'Ada', 'the package author is restored');
  assert.equal(pkg.trackedChangeDate, undefined, 'the package date is restored');
  assert.equal(await settings.getXml(), before, 'the settings part is byte-identical');
  assert.ok(!(await settings.getXml()).includes('trackRevisions'), 'no w:trackRevisions was written');
  const reloaded = await WordprocessingMLPackage.load(await pkg.save());
  assert.equal(await reloaded.getChangeTrackingMode(), 'Off', 'and the saved document is not tracking');
});

test('withTracking restores after a throw, and nests over an on setting', async () => {
  const pkg = await WordprocessingMLPackage.createPackage();
  pkg.author = { name: 'Ada' };
  pkg.body.insertParagraph('text', 'End');
  await assert.rejects(() => pkg.withTracking({ author: { name: 'Agent' } }, () => { throw new Error('boom'); }), /boom/);
  assert.equal(pkg.changeTrackingMode, 'Off', 'restored after a throw');
  assert.equal(pkg.author.name, 'Ada');

  // over a document that IS tracking: the call's author wins inside, the document's outside
  await pkg.setChangeTrackingMode('TrackAll');
  pkg.body.paragraphs[0].getRange('End').insertText(' by Ada', 'End');
  await pkg.withTracking({ author: { name: 'Agent' } }, () => {
    pkg.body.paragraphs[0].getRange('End').insertText(' by the agent', 'End');
  });
  pkg.body.paragraphs[0].getRange('End').insertText(' by Ada again', 'End');
  assert.deepEqual([...new Set(pkg.body.getTrackedChanges().map((c) => c.author))].sort(), ['Ada', 'Agent']);
  assert.equal(pkg.changeTrackingMode, 'TrackAll', 'the document is still tracking afterwards');

  // and mode Off suppresses tracking for the call only
  const untrackedText = 'plain';
  await pkg.withTracking({ author: { name: 'Agent' }, mode: 'Off' }, () => {
    pkg.body.insertParagraph(untrackedText, 'End');
  });
  const added = pkg.body.paragraphs.at(-1);
  assert.equal(added.text, untrackedText);
  assert.equal(added.getTrackedChanges().length, 0, 'the paragraph added with mode Off is not a revision');
  assert.equal(pkg.changeTrackingMode, 'TrackAll');
});

// CR-002 section 31, from the review of the release: the id counter lived on the tracker, and
// withTracking put the document's tracker back with the counter it had before the call - so the next
// revision after it reused the id the call's last revision was given.
test('withTracking: a revision after the call does not reuse an id given out inside it', async () => {
  const pkg = await WordprocessingMLPackage.createPackage();
  pkg.author = { name: 'Ada' };
  pkg.body.insertParagraph('text', 'End');
  await pkg.setChangeTrackingMode('TrackAll');
  const end = () => pkg.body.paragraphs[0].getRange('End');
  end().insertText(' a', 'End');
  await pkg.withTracking({ author: { name: 'Agent' } }, () => end().insertText(' b', 'End'));
  end().insertText(' c', 'End');
  await pkg.withTracking({ author: { name: 'Agent' }, mode: 'TrackMineOnly' }, () => end().insertText(' d', 'End'));
  end().insertText(' e', 'End');

  const changes = pkg.body.getTrackedChanges();
  assert.deepEqual(changes.map((c) => c.author), ['Ada', 'Agent', 'Ada', 'Agent', 'Ada']);
  const ids = changes.map((c) => c.id);
  assert.equal(new Set(ids).size, ids.length, `every id is distinct: ${ids}`);
});

test('withTracking calls that overlap end in either order and leave the package as it was', async () => {
  const pkg = await WordprocessingMLPackage.createPackage();
  pkg.author = { name: 'Ada' };
  pkg.body.insertParagraph('text', 'End');
  const gate = () => { let open; const shut = new Promise((resolve) => { open = resolve; }); return { shut, open }; };
  const a = gate();
  const b = gate();
  const entered = new Set();
  const first = pkg.withTracking({ author: { name: 'A' } }, async () => { entered.add('A'); await a.shut; });
  const second = pkg.withTracking({ author: { name: 'B' } }, async () => { entered.add('B'); await b.shut; });
  while (entered.size < 2) await new Promise((resolve) => setImmediate(resolve));

  // while both run, the later call's markup is the package's (nothing can tell whose an edit is)
  assert.equal(pkg.author.name, 'B');
  assert.equal(pkg.changeTrackingMode, 'TrackAll');
  // the earlier one ends first: the later one still applies
  a.open();
  await first;
  assert.equal(pkg.author.name, 'B');
  assert.equal(pkg.changeTrackingMode, 'TrackAll');
  // and when the last one ends the package is as it was before the first - it used to be left with
  // A's author and tracking on for good
  b.open();
  await second;
  assert.equal(pkg.author.name, 'Ada');
  assert.equal(pkg.changeTrackingMode, 'Off');
  assert.equal(pkg.trackedChangeDate, undefined);

  // a nested call hands back to its outer one, and that to the package
  await pkg.withTracking({ author: { name: 'Outer' } }, async () => {
    await pkg.withTracking({ author: { name: 'Inner' }, mode: 'Off' }, () => {
      assert.equal(pkg.changeTrackingMode, 'Off');
    });
    assert.equal(pkg.author.name, 'Outer');
    assert.equal(pkg.changeTrackingMode, 'TrackAll');
  });
  assert.equal(pkg.author.name, 'Ada');
  assert.equal(pkg.changeTrackingMode, 'Off');
});

test('seedAnnotationIds reads a part once for the bytes it holds', async () => {
  const pkg = await WordprocessingMLPackage.load(await fixture('comments-two.docx'));
  let reads = 0;
  for (const part of pkg.parts.values()) {
    if (typeof part.readContents !== 'function') continue;
    const read = part.readContents.bind(part);
    part.readContents = () => { reads++; return read(); };
  }
  await pkg.withTracking({ author: { name: 'Agent' } }, () => {});
  assert.ok(reads > 0, 'the first call reads the parts nobody has unmarshalled');
  reads = 0;
  await pkg.withTracking({ author: { name: 'Agent' } }, () => {});
  await pkg.seedAnnotationIds();
  assert.equal(reads, 0, 'later calls read nothing: an untouched part cannot change');

  // bytes that are set are read again, and an id in them counts
  const styles = pkg.getMainDocumentPart().styleDefinitionsPart;
  styles.setXml('<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">'
    + '<w:style w:type="character" w:styleId="X"><w:rPr><w:b/><w:rPrChange w:id="900" w:author="x">'
    + '<w:rPr/></w:rPrChange></w:rPr></w:style></w:styles>');
  assert.equal(await pkg.seedAnnotationIds(), 900);
  assert.equal(reads, 1, 'the part whose bytes were set, and only it');
  reads = 0;
  await pkg.seedAnnotationIds();
  assert.equal(reads, 0, 'and not again while they stay the same');
});

// CR-002 section 29: a move is one change. Word's Review tab accepts or rejects the whole move from
// either half, the four range markers and both paragraph marks with it; Office JS cannot even list
// a move in Word 16.0.20326.20158 (test/README.md checks 16 and 17), so the oracle is check 18: each
// action done by hand in Word on a fresh copy of fixtures/revisions/revisions-word15.docx and saved
// into fixtures/revisions/check18/. Section 3 of that fixture is the move.
const MOVED = 'second paragraph of the move';
const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';

async function loaded(name) {
  const pkg = await WordprocessingMLPackage.load(await fixture(name));
  await pkg.getMainDocumentPart().getContents();
  return pkg;
}

/** Section 3's blocks: element, paragraph properties, text, and how much move markup is left in each. */
async function moveSection(pkg) {
  const { parseXml, serializeXml } = await import('../dist/index.mjs');
  const body = parseXml(await pkg.getMainDocumentPart().getXml()).getElementsByTagNameNS(W, 'body')[0];
  const blocks = Array.from(body.childNodes).filter((n) => n.nodeType === 1);
  const start = blocks.findIndex((n) => n.localName === 'p' && n.textContent.trim() === '3. A move');
  const end = blocks.findIndex((n, i) => i > start && n.localName === 'p' && n.textContent.startsWith('4. '));
  return blocks.slice(start + 1, end).filter((n) => !n.textContent.startsWith('[')).map((n) => {
    const pPr = Array.from(n.childNodes).find((c) => c.localName === 'pPr');
    const moves = Array.from(n.getElementsByTagNameNS(W, '*')).filter((x) => x.localName.startsWith('move')).length
      + (n.localName.startsWith('move') ? 1 : 0);
    // ids, dates and session ids are Word's to renumber when it saves; what is compared is the markup
    const properties = pPr ? serializeXml(pPr).replace(/ xmlns:\w+="[^"]*"/g, '').replace(/ (w:id|w:date|w16du:dateUtc|w:rsid\w*)="[^"]*"/g, '') : '';
    return [n.localName, properties, n.textContent, moves];
  });
}

/** The text of every paragraph outside section 3, in both views. */
function outsideTheMove(pkg) {
  const paragraphs = pkg.body.paragraphs;
  const start = paragraphs.findIndex((p) => p.text === '3. A move');
  const end = paragraphs.findIndex((p) => p.text.startsWith('4. '));
  const kept = paragraphs.filter((_, i) => i <= start || i >= end);
  return [kept.map((p) => p.text), kept.map((p) => p.getText({ view: 'original' }))];
}

for (const [scenario, half, action] of [
  ['accept-destination', 0, 'accept'], ['accept-source', 1, 'accept'],
  ['reject-destination', 0, 'reject'], ['reject-source', 1, 'reject'],
]) {
  test(`a move is one change: ${scenario} does what Word's Review tab did (check 18)`, async () => {
    const pkg = await loaded('revisions/revisions-word15.docx');
    const before = outsideTheMove(pkg);
    const changes = pkg.body.getTrackedChanges();
    // the section's change (section 35) holds the whole section's text, the moved words too: the halves are the run-level changes
    const move = changes.filter((c) => c.target.kind === 'run' && c.text.includes(MOVED));
    assert.deepEqual(move.map((c) => c.type), ['Added', 'Deleted'], 'the move is listed as its two halves, destination first');
    move[half][action]();

    const word = await loaded(`revisions/check18/${scenario}.docx`);
    assert.deepEqual(await moveSection(pkg), await moveSection(word), 'section 3 as Word left it: the whole move resolved, no marker left');
    assert.equal(pkg.body.getTrackedChanges().length, changes.length - 2, 'both halves gone, and nothing else');
    assert.deepEqual(outsideTheMove(pkg), before, 'the rest of the document untouched, in both views');
    // the other half, already resolved with it, does nothing when asked
    move[1 - half][action]();
    assert.deepEqual(await moveSection(pkg), await moveSection(word));
  });
}

for (const scenario of ['accept-all', 'reject-all']) {
  test(`a move is one change: ${scenario} leaves the document Word's does (check 18)`, async () => {
    const pkg = await loaded('revisions/revisions-word15.docx');
    if (scenario === 'accept-all') pkg.body.acceptAll(); else pkg.body.rejectAll();
    const word = await loaded(`revisions/check18/${scenario}.docx`);
    assert.deepEqual(await moveSection(pkg), await moveSection(word));
    assert.equal(pkg.body.getTrackedChanges().length, 0);
    assert.ok(!/<w:move/.test(await pkg.getMainDocumentPart().getXml()), 'no move markup anywhere');
    assert.deepEqual(pkg.body.paragraphs.map((p) => p.text), word.body.paragraphs.map((p) => p.text),
      'every paragraph of the document reads as in Word\'s, its other 22 revisions included');
  });
}

// CR-002 section 34, asked for by the editor: its export takes every revision id from the package's
// counter, and seeding it re-read the main part the editor had already imported itself - 1.06 s on a
// 255-page document. noteAnnotationIds records a part's highest id instead of reading it.
test('noteAnnotationIds: a part the caller has read is not read again by the seed', async () => {
  const pkg = await WordprocessingMLPackage.load(await fixture('revisions/revisions-word15.docx'));
  const main = pkg.getMainDocumentPart();
  let reads = 0;
  const read = main.readContents.bind(main);
  main.readContents = () => { reads++; return read(); };

  await pkg.noteAnnotationIds(main, 1000);
  assert.equal(pkg.annotationIdFloor, 1000, 'the floor rises at once');
  await pkg.seedAnnotationIds();
  assert.equal(reads, 0, 'the seed does not read the noted part');
  assert.equal(main.isUnmarshalled, false);
  assert.equal(new ChangeTracker(pkg, 'TrackAll').nextId(), 1001, 'and the next id is above the noted one');

  // bytes set again are not the bytes noted: the next seed reads the part afresh
  main.setXml(await main.getXml());
  await pkg.seedAnnotationIds();
  assert.equal(reads, 1);

  await assert.rejects(() => pkg.noteAnnotationIds(main, -1), /non-negative integer/);

  // the number to vouch with is highestAnnotationId over the tree the caller read, which the index
  // exports for this (the editor's import cannot see every id: comment ranges, a numbering w:ins,
  // content it keeps opaque) - and it is the number the seed itself would have found
  const fresh = await WordprocessingMLPackage.load(await fixture('revisions/revisions-word15.docx'));
  const seeded = await fresh.seedAnnotationIds();
  const noted = await WordprocessingMLPackage.load(await fixture('revisions/revisions-word15.docx'));
  const tree = await noted.getMainDocumentPart().readContents();
  await noted.noteAnnotationIds(noted.getMainDocumentPart(), highestAnnotationId(tree));
  assert.equal(await noted.seedAnnotationIds(), seeded, 'the same floor as reading every part');
  const other = await WordprocessingMLPackage.createPackage();
  await assert.rejects(() => pkg.noteAnnotationIds(other.getMainDocumentPart(), 5), /not a part of this package/);
});

// CR-002 section 29, from checks 20 and 21 (Word 16.0.20326.20158, by hand; the files are the oracle).
// Text typed where a revision is splits the revision: the typist's w:ins between its halves with
// tracking on, plain text with it off; typed at a revision's edge it goes beside it, and typed at the
// start of moved text it goes outside the move's range. Before, tracked text typed inside another's
// revision went to the revision's edge - the wrong place - and untracked text joined the revision.

/** A paragraph as the spans of text it shows: [kind, author, text], adjacent spans of one kind and author merged. */
function spansOf(pkg, startsWith) {
  const p = pkg.body.paragraphs.find((x) => x.getText({ view: 'original' }).startsWith(startsWith) || x.text.startsWith(startsWith));
  const out = [];
  const add = (kind, author, text) => {
    const last = out[out.length - 1];
    if (last && last[0] === kind && last[1] === author) last[2] += text; else out.push([kind, author, text]);
  };
  const textOfRun = (r) => (r.value.content ?? []).map((c) => c.value?.value ?? '').join('');
  for (const item of p.p.content ?? []) {
    const name = item.name?.localPart;
    if (name === 'r') add('plain', '', textOfRun(item));
    else if (['ins', 'del', 'moveTo', 'moveFrom'].includes(name)) {
      const runs = item.value.customXmlOrSmartTagOrSdt ?? item.value.accOrBarOrBox ?? [];
      add(name, item.value.author, runs.filter((r) => r.name?.localPart === 'r').map(textOfRun).join(''));
    }
  }
  return out;
}

async function typedAt(file, author, tracked, startsWith, at, text) {
  const { Range } = await import('../dist/index.mjs');
  const pkg = await loaded(file);
  pkg.author = { name: author };
  await pkg.setChangeTrackingMode(tracked ? 'TrackAll' : 'Off');
  const p = pkg.body.paragraphs.find((x) => x.text.startsWith(startsWith));
  const offset = at(p);
  new Range(p, offset, offset).insertText(text, 'Start');
  return pkg;
}

test('typing into moved text, tracked, writes what Word wrote (check 20, cases 01 to 04)', async () => {
  const goes = (p) => p.search('goes ')[0].end;
  for (const [name, author, at, text, find] of [
    ['01-type-inside-a', 'Author A', goes, 'quickly ', 'The second paragraph'],
    ['02-type-inside-b', 'Author B', goes, 'quickly ', 'The second paragraph'],
    ['03-type-at-start', 'Author B', () => 0, 'Now ', 'Now The second'],
    ['04-type-at-end', 'Author B', (p) => p.text.length, ' Really.', 'The second paragraph'],
  ]) {
    const pkg = await typedAt('revisions/revisions-word15.docx', author, true, 'The second paragraph', at, text);
    const word = await loaded(`revisions/check20/${name}.docx`);
    assert.deepEqual(spansOf(pkg, find), spansOf(word, find), name);
    // and where the markers are: case 03's insertion is outside the move's range, as Word put it
    const xml = await pkg.getMainDocumentPart().getXml();
    if (name === '03-type-at-start') assert.match(xml, /<w:ins [^>]*><w:r><w:t xml:space="preserve">Now <\/w:t><\/w:r><\/w:ins><w:moveToRangeStart /);
  }
});

test('typing into a revision with tracking off is plain and splits it (check 21, re-run)', async () => {
  const inVery = (p) => p.search('very')[0].start + 2;
  for (const [name, author, at, text] of [
    ['21a-in-insertion', 'Author B', inVery, 'X'],
    ['21b-at-insertion-end', 'Author B', (p) => p.search('very ')[0].end, 'Y'],
    ['21d-in-own-insertion', 'Author A', inVery, 'X'],
  ]) {
    const pkg = await typedAt('revisions/revisions-word15.docx', author, false, 'The quick brown', at, text);
    const word = await loaded(`revisions/check21/${name}.docx`);
    assert.deepEqual(spansOf(pkg, 'The quick brown'), spansOf(word, 'The quick brown'), name);
  }
  // with tracking on, the typist's own w:ins between the halves: what check 21's first run recorded
  // (its files were replaced by the re-run; CR-002 section 29 keeps the XML)
  const on = await typedAt('revisions/revisions-word15.docx', 'Author B', true, 'The quick brown', inVery, 'X');
  assert.deepEqual(spansOf(on, 'The quick brown').slice(3, 6), [['ins', 'Author A', 've'], ['ins', 'Author B', 'X'], ['ins', 'Author A', 'ry ']]);
  const ids = spansOf(on, 'The quick brown').length && (await on.getMainDocumentPart().getXml()).match(/<w:ins w:id="(\d+)"/g);
  assert.equal(new Set(ids).size, ids.length, 'the split half has an id of its own');

  // a replacement that starts inside a revision is a deletion and then typing: plain, beside it
  const replaced = await loaded('tracked-changes.docx');
  await replaced.setChangeTrackingMode('Off');
  assert.equal(replaced.body.replaceText('An', 'XY', { matchCase: true }), 1);
  assert.deepEqual(spansOf(replaced, 'Here is some').slice(0, 2),
    [['plain', '', 'Here is some change tracking. XY'], ['ins', 'Jason Harrop', ' insertion']]);
});

test('accepting and rejecting an edited, re-moved or broken move leaves what Word left (check 20)', async () => {
  for (const name of ['01-type-inside-a', '03-type-at-start', '04-type-at-end', '06-delete-part-a', '07-delete-part-b',
    '08-delete-all', '10-move-again', '12-partner-missing', '13-moveTo-no-ranges']) {
    for (const action of ['accept', 'reject']) {
      const pkg = await loaded(`revisions/check20/${name}.docx`);
      const destination = pkg.body.getTrackedChanges().find((c) => c.target.kind === 'run' && c.target.revision === 'moveTo');
      destination[action]();
      const word = await loaded(`revisions/check20/${name}-${action}.docx`);
      assert.deepEqual(await moveSection(pkg), await moveSection(word), `${name} ${action}`);
    }
  }
  // case 14, its source's range markers gone, taken from the input on either side (the re-run):
  // the side clicked resolved, paragraph mark and all, and the other side a plain w:ins or w:del
  for (const [side, suffix] of [['moveFrom', 'input'], ['moveTo', 'dest-input']]) {
    for (const action of ['accept', 'reject']) {
      const pkg = await loaded('revisions/check20/input/moveFrom-no-ranges.docx');
      pkg.body.getTrackedChanges().find((c) => c.target.kind === 'run' && c.target.revision === side)[action]();
      const word = await loaded(`revisions/check20/14-moveFrom-no-ranges-${action}-${suffix}.docx`);
      assert.deepEqual(await moveSection(pkg), await moveSection(word), `14 ${side} ${action}`);
    }
  }
});

// --- CR-002 section 29, fix F: touching insertions or deletions are one change (checks 22, 23) ---

/** Each paragraph: its accepted text, its original text, and the revision on its mark. */
const paragraphsOf = (pkg) => pkg.body.paragraphs.map((p) => {
  const rPr = p.p.pPr?.rPr;
  return [p.text, p.getText({ view: 'original' }), rPr?.ins ? 'ins' : rPr?.del ? 'del' : ''];
});
const listingOf = (changes) => changes.map((c) => [c.type, c.author, c.text]);

test('touching deletions, text and paragraph marks, are one change, as Office JS lists them (check 22)', async () => {
  const file = 'revisions/check22/22-deleted.docx';
  const pkg = await loaded(file);
  assert.deepEqual(listingOf(pkg.body.getTrackedChanges()), [
    ['Deleted', 'Author A', 'Two.\r'], ['Deleted', 'Author A', '\r'], ['Deleted', 'Author A', 'six.\rSeven '],
  ]);
  // a paragraph lists the changes that start in it, cut at its end
  assert.deepEqual(pkg.body.paragraphs.map((p) => p.getTrackedChanges().map((c) => c.text)),
    [[], ['Two.\r'], [], ['\r'], ['six.\r'], [], [], []]);

  const original = paragraphsOf(pkg);
  const lone = { accept: [...original], reject: [...original] };            // the JSON's, for the lone mark
  lone.accept.splice(3, 2, ['Four.Five ', 'Four.Five six.', 'del']);
  lone.reject.splice(3, 1, ['Four.', 'Four.', '']);
  for (const action of ['accept', 'reject']) {
    for (const [index, expected] of [[0, `22-${action}-whole`], [1, lone[action]], [2, `22-${action}-across`]]) {
      const edited = await loaded(file);
      edited.body.getTrackedChanges()[index][action]();
      const word = typeof expected === 'string' ? paragraphsOf(await loaded(`revisions/check22/${expected}.docx`)) : expected;
      assert.deepEqual(paragraphsOf(edited), word, `${action} ${index}`);
      if (typeof expected === 'string') {
        // and each paragraph keeps the w14:paraId Word kept: the second's, where a mark went
        const wordIds = (await loaded(`revisions/check22/${expected}.docx`)).body.paragraphs.map((q) => q.p.paraId);
        assert.deepEqual(edited.body.paragraphs.map((q) => q.p.paraId), wordIds, `${action} ${index}: paragraph ids`);
      }
      assert.equal(edited.body.getTrackedChanges().length, 2, `${action} ${index}: the other two left`);
    }
  }
});

test('what makes one change: kind and author, not date; insertions as deletions (check 23)', async () => {
  const D1 = '2026-09-28T01:00:00Z';
  const D2 = '2026-09-28T02:00:00Z';
  let nextId = 100;
  const who = (author, date) => `w:id="${nextId++}" w:author="Author ${author}" w:date="${date}"`;
  const p = (inner, mark) => `<w:p>${mark ? `<w:pPr><w:rPr>${mark}</w:rPr></w:pPr>` : ''}${inner}</w:p>`;
  const r = (text) => `<w:r><w:t xml:space="preserve">${text}</w:t></w:r>`;
  const ins = (a, d, text) => `<w:ins ${who(a, d)}>${r(text)}</w:ins>`;
  const del = (a, d, text) => `<w:del ${who(a, d)}><w:r><w:delText xml:space="preserve">${text}</w:delText></w:r></w:del>`;
  const insMark = (a, d) => `<w:ins ${who(a, d)}/>`;
  const delMark = (a, d) => `<w:del ${who(a, d)}/>`;
  // [markup, Office JS's listing, the paragraphs after accepting the first change, after rejecting it]
  const CASES = {
    'ins-paragraph': [p(r('One.')) + p(ins('A', D1, 'Two.'), insMark('A', D1)) + p(r('Three.')),
      [['Added', 'Author A', 'Two.\r']], ['One.', 'Two.', 'Three.'], ['One.', 'Three.']],
    'ins-across': [p(r('Four ') + ins('A', D1, 'five.'), insMark('A', D1)) + p(ins('A', D1, 'Six ') + r('seven.')),
      [['Added', 'Author A', 'five.\rSix ']], ['Four five.', 'Six seven.'], ['Four seven.']],
    'ins-mark-alone': [p(r('Eight.'), insMark('A', D1)) + p(r('Nine.')),
      [['Added', 'Author A', '\r']], ['Eight.', 'Nine.'], ['Eight.Nine.']],
    'del-paragraph-dates': [p(r('One.')) + p(del('A', D1, 'Two.'), delMark('A', D2)) + p(r('Three.')),
      [['Deleted', 'Author A', 'Two.\r']], ['One.', 'Three.'], ['One.', 'Two.', 'Three.']],
    'del-paragraph-authors': [p(r('One.')) + p(del('A', D1, 'Two.'), delMark('B', D1)) + p(r('Three.')),
      [['Deleted', 'Author A', 'Two.'], ['Deleted', 'Author B', '\r']], ['One.', '', 'Three.'], ['One.', 'Two.', 'Three.']],
    'del-same': [p(r('Ten ') + del('A', D1, 'eleven ') + del('A', D1, 'twelve') + r('.')),
      [['Deleted', 'Author A', 'eleven twelve']], ['Ten .'], ['Ten eleven twelve.']],
    'del-dates': [p(r('Ten ') + del('A', D1, 'eleven ') + del('A', D2, 'twelve') + r('.')),
      [['Deleted', 'Author A', 'eleven twelve']], ['Ten .'], ['Ten eleven twelve.']],
    'del-authors': [p(r('Ten ') + del('A', D1, 'eleven ') + del('B', D1, 'twelve') + r('.')),
      [['Deleted', 'Author A', 'eleven '], ['Deleted', 'Author B', 'twelve']], ['Ten .'], ['Ten eleven .']],
    'del-then-ins': [p(r('Ten ') + del('A', D1, 'eleven') + ins('A', D1, 'twelve') + r('.')),
      [['Deleted', 'Author A', 'eleven'], ['Added', 'Author A', 'twelve']], ['Ten twelve.'], ['Ten eleventwelve.']],
  };
  const make = async (blocks) => {
    const pkg = await WordprocessingMLPackage.createPackage();
    pkg.getMainDocumentPart().setXml(`<w:document xmlns:w="${W}"><w:body>${blocks}</w:body></w:document>`);
    await pkg.getMainDocumentPart().getContents();
    return pkg;
  };
  for (const [name, [blocks, listing, accepted, rejected]] of Object.entries(CASES)) {
    const pkg = await make(blocks);
    const changes = pkg.body.getTrackedChanges();
    assert.deepEqual(listingOf(changes), listing, name);
    for (const [action, expected] of [['accept', accepted], ['reject', rejected]]) {
      const edited = await make(blocks);
      edited.body.getTrackedChanges()[0][action]();
      assert.deepEqual(edited.body.paragraphs.map((q) => q.text), expected, `${name} ${action}`);
      assert.deepEqual(listingOf(edited.body.getTrackedChanges()), listing.slice(1), `${name} ${action}: the rest left`);
    }
  }
  // a group's date is its first piece's (Office JS gave the run's, not the mark's an hour later),
  // read as local wall-clock time as Office JS read it
  const dated = (await make(CASES['del-paragraph-dates'][0])).body.getTrackedChanges()[0];
  assert.equal(dated.date.toISOString(), new Date(2026, 8, 28, 1, 0, 0).toISOString());
});

test('a revision date as Word means it: w16du:dateUtc when there, else w:date as local time; written both ways, w16du declared', async () => {
  // Word's file: w:date="2026-09-28T10:54:00Z" (Jason's wall clock, UTC+10), w16du:dateUtc="2026-09-28T00:54:00Z"
  const word = await loaded('revisions/check22/22-deleted.docx');
  assert.equal(word.body.getTrackedChanges()[0].date.toISOString(), '2026-09-28T00:54:00.000Z', 'the true UTC, in any time zone');

  // written into Word's document, whose root lists w16du in mc:Ignorable: both attributes
  const when = new Date(Date.UTC(2026, 8, 28, 1, 30, 0));
  word.author = { name: 'Ada' };
  word.trackedChangeDate = when;
  await word.setChangeTrackingMode('TrackAll');
  word.body.paragraphs[0].getRange('End').insertText(' more', 'End');
  const written = word.body.getTrackedChanges().find((c) => c.author === 'Ada');
  assert.equal(written.date.toISOString(), when.toISOString(), 'read back as written');
  const xml = await word.getMainDocumentPart().getXml();
  const ins = xml.match(/<w:ins [^>]*w:author="Ada"[^>]*>/)[0];
  assert.match(ins, new RegExp(`w:date="${wordDate(when)}"`), 'w:date on the local wall clock');
  assert.match(ins, /w16du:dateUtc="2026-09-28T01:30:00Z"/, 'w16du:dateUtc in UTC');
  assert.match(xml, /mc:Ignorable="[^"]*\bw16du\b/, 'the declaration kept');

  // written into a created document, which declares nothing: w16du made ignorable first, as docx4j
  // does for w14, and then both attributes
  const created = await tracked(['one']);
  created.body.paragraphs[0].getRange('End').insertText(' two', 'End');
  const createdXml = await xmlOf(created);
  assert.match(createdXml, at(/<w:ins w:id="\d+"@UTC w:author="Ada" w:date="@DATE">/));
  assert.match(createdXml, /<w:document [^>]*mc:Ignorable="w16du"/, 'w16du listed as ignorable');
  assert.match(createdXml, /<w:document [^>]*xmlns:w16du="http:\/\/schemas.microsoft.com\/office\/word\/2023\/wordml\/word16du"/);
  assert.equal(created.body.getTrackedChanges()[0].date.toISOString(), DATE.toISOString(), 'read back as written');
  const reloaded = await WordprocessingMLPackage.load(await created.save());
  await reloaded.getMainDocumentPart().getContents();
  assert.equal(reloaded.body.getTrackedChanges()[0].date.toISOString(), DATE.toISOString(), 'and after a save');
});

// CR-002 section 29: Word's check 18 files, accept all and reject all, over the whole document. Word
// restores a list paragraph without the indent its w:pPrChange recorded when the list level gives it
// (section 9); the engine drops such an indent when it can read the numbering part.
test('acceptAll and rejectAll over the check 18 document leave what Word left, list indents included', async () => {
  const { parseXml, serializeXml } = await import('../dist/index.mjs');
  const blocksOf = async (pkg) => {
    const body = parseXml(await pkg.getMainDocumentPart().getXml()).getElementsByTagNameNS(W, 'body')[0];
    return Array.from(body.childNodes)
      .filter((n) => n.nodeType === 1 && n.localName !== 'sectPr' && !/^(bookmarkStart|bookmarkEnd)$/.test(n.localName))
      .map((n) => {
        const pPr = Array.from(n.childNodes).find((c) => c.localName === 'pPr');
        // ids, dates and session ids are Word's to renumber
        const properties = pPr ? serializeXml(pPr).replace(/ xmlns:\w+="[^"]*"/g, '')
          .replace(/ (w:id|w:date|w16du:dateUtc|w:rsid\w*|w14:\w+)="[^"]*"/g, '') : '';
        // the paragraph's w14:paraId: when a mark goes, Word keeps the second paragraph's
        return [n.localName, n.textContent, properties, n.getAttributeNS('http://schemas.microsoft.com/office/word/2010/wordml', 'paraId')];
      });
  };
  const read = async (name) => {
    const pkg = await WordprocessingMLPackage.load(await fixture(name));
    await pkg.getBody();                                                 // the property resolver reads numbering
    return pkg;
  };
  for (const action of ['accept', 'reject']) {
    const pkg = await read('revisions/revisions-word15.docx');
    pkg.body[`${action}All`]();
    assert.deepEqual(await blocksOf(pkg), await blocksOf(await read(`revisions/check18/${action}-all.docx`)), `${action}All`);
    assert.equal((await pkg.getMainDocumentPart().getXml()).includes('<w:trPr/>'), false, `${action}All: a resolved row's empty w:trPr goes, as Word writes none`);
  }

  // without the numbering part read there is nothing to compare with, and the recorded indent comes back
  const unread = await loaded('revisions/revisions-word15.docx');
  unread.body.rejectAll();
  const item = unread.body.paragraphs.find((p) => p.text === 'The first numbered item.');
  assert.deepEqual([item.p.pPr.ind.left, item.p.pPr.ind.hanging], [720, 360]);
});

// Found by the editor's C5: accepting a move carried a deletion nested in its moved text out of it,
// and resolving a broken move dissolved the rest into a new w:ins, so "all" left changes listed.
test('acceptAll and rejectAll leave nothing listed, over every revisions fixture', async () => {
  const { readdir } = await import('node:fs/promises');
  const check20 = (await readdir(new URL('./fixtures/revisions/check20/', import.meta.url))).filter((f) => /^\d\d-[A-Za-z-]+\.docx$/.test(f) && !/-(accept|reject)/.test(f));
  const files = ['tracked-changes.docx', 'revisions/revisions-word15.docx', 'revisions/check22/22-deleted.docx',
    ...check20.map((f) => `revisions/check20/${f}`), ...['partner-missing', 'moveTo-no-ranges', 'moveFrom-no-ranges'].map((f) => `revisions/check20/input/${f}.docx`)];
  assert.ok(check20.length >= 14, `check 20's case files found: ${check20.length}`);
  for (const file of files) {
    for (const action of ['accept', 'reject']) {
      const pkg = await loaded(file);
      pkg.body[`${action}All`]();
      assert.deepEqual(pkg.body.getTrackedChanges().map((c) => `${c.type} ${c.author}: ${c.text}`), [], `${file} ${action}All`);
    }
  }
});

// CR-002 section 29, check 25: Word, rejecting a list turned to bullets, drops a recorded indent the
// level gives even in part (the level-0 items recorded only hanging=360 of the level's left=720
// hanging=360), and keeps a level-2 item's level. A list-definition edit (25c) is not tracked at all.
test('rejecting a list change writes the recorded level and drops a recorded indent the level gives, as Word does (check 25)', async () => {
  const read = async (name) => {
    const pkg = await WordprocessingMLPackage.load(await fixture(`revisions/check25/${name}.docx`));
    await pkg.getBody();
    return pkg;
  };
  // the level as written: Word writes the recorded level, w:ilvl 0 where the record had none, even when
  // the current level differs (25e: recorded numId 1 alone, current ilvl 1)
  const listProperties = (pkg) => pkg.body.paragraphs.filter((p) => p.p.pPr?.numPr).map((p) => {
    const { numPr, ind } = p.p.pPr;
    return [p.text, numPr.ilvl?.val, Number(numPr.numId?.val), ind ? JSON.stringify(ind, (key, value) => (key === 'PARENT' || key === 'TYPE_NAME' ? undefined : value)) : null];
  });
  for (const [input, count, expected] of [['25a-bullets', 3, '25b-bullets-reject'], ['25e-bullet-demote', 1, '25f-bullet-demote-reject']]) {
    const pkg = await read(input);
    assert.equal(pkg.body.getTrackedChanges().length, count, input);
    pkg.body.rejectAll();
    assert.deepEqual(listProperties(pkg), listProperties(await read(expected)), `${input} rejected`);
  }

  // an indent of its own - an attribute the level does not give - is restored
  const direct = await read('25a-bullets');
  const one = direct.body.paragraphs.find((p) => p.text === 'One.');
  one.p.pPr.pPrChange.pPr.ind.left = 999;
  direct.body.rejectAll();
  assert.equal(direct.body.paragraphs.find((p) => p.text === 'One.').p.pPr.ind?.left, 999);

  // bullets clicked with a caret and Tab at a list's first item edited the list definition, which Word
  // does not track: 25c lists no change, and Reject All left 25d the same
  assert.equal((await read('25c-demote')).body.getTrackedChanges().length, 0);
});

// CR-002 section 29, check 24: Word keeps no formatting change once the formatting is back to what it
// recorded, whoever changed it back (24b the same author, 24c another; 24e a character style cleared).
test('a formatting change undone is no change at all, whoever undoes it, as Word does (check 24)', async () => {
  const read = async (name) => {
    const pkg = await WordprocessingMLPackage.load(await fixture(`revisions/check24/${name}.docx`));
    await pkg.getBody();
    return pkg;
  };
  const bodyXml = async (pkg) => (await pkg.getMainDocumentPart().getXml()).match(/<w:body>(.*?)<w:sectPr/)[1]
    .replace(/ w:(rsid\w*|date)="[^"]*"| w16du:dateUtc="[^"]*"| w14:\w+="[^"]*"|<w:proofErr [^>]*\/>/g, '');
  for (const [author, expected] of [['Author A', '24b-unbold'], ['Author B', '24c-unbold-by-b']]) {
    const pkg = await read('24a-bold');                                  // "beta" bolded by Author A, tracked
    pkg.author = { name: author };
    await pkg.setChangeTrackingMode('TrackAll');
    pkg.body.paragraphs[0].search('beta', { matchCase: true })[0].font.bold = false;
    assert.equal(await bodyXml(pkg), await bodyXml(await read(expected)), `unbolded by ${author}`);
    assert.deepEqual(pkg.body.getTrackedChanges(), []);
  }

  // undone in part, it is still a change: bold and italic, then bold off
  const partial = await tracked(['alpha beta gamma']);
  const word = () => partial.body.paragraphs[0].search('beta', { matchCase: true })[0];
  word().font.bold = true;
  word().font.italic = true;
  word().font.bold = false;
  assert.deepEqual(partial.body.getTrackedChanges().map((c) => c.type), ['Formatted']);

  // a link made and removed under tracking restyles its runs and back: nothing is left to review
  const linked = await tracked(['alpha beta gamma']);
  const beta = () => linked.body.paragraphs[0].search('beta', { matchCase: true })[0];
  beta().hyperlink = 'https://example.com/';
  assert.ok(linked.body.getTrackedChanges().length > 0, 'the restyle is a formatting change');
  beta().hyperlink = '';
  assert.deepEqual(linked.body.getTrackedChanges(), []);
  assert.equal((await xmlOf(linked)).includes('rPrChange'), false);
});

// CR-002 section 29, check 26: Word keeps no paragraph formatting change once the paragraph is as it
// was, whoever changes it back, and writes no w:pPr (Ctrl+L, Decrease Indent remove the direct values).
test('a paragraph formatting change undone is no change at all, as Word does (check 26)', async () => {
  const read = async (name) => {
    const pkg = await WordprocessingMLPackage.load(await fixture(`revisions/check26/${name}.docx`));
    await pkg.getBody();                                                 // the property resolver compares
    return pkg;
  };
  const bodyXml = async (pkg) => (await pkg.getMainDocumentPart().getXml()).match(/<w:body>(.*?)<w:sectPr/)[1]
    .replace(/ w:(rsid\w*|date)="[^"]*"| w16du:dateUtc="[^"]*"| w14:\w+="[^"]*"|<w:proofErr [^>]*\/>/g, '');
  for (const [from, author, index, act, expected] of [
    ['26a-centred', 'Author A', 0, (p) => { p.alignment = 'Left'; }, '26b-left-again'],
    ['26a-centred', 'Author B', 0, (p) => { p.alignment = 'Left'; }, '26c-left-by-b'],
    ['26d-indented', 'Author A', 1, (p) => { p.leftIndent = 0; }, '26d-indented-back'],
  ]) {
    const pkg = await read(from);
    pkg.author = { name: author };
    await pkg.setChangeTrackingMode('TrackAll');
    act(pkg.body.paragraphs[index]);
    assert.equal(await bodyXml(pkg), await bodyXml(await read(expected)), `${from} undone by ${author}`);
    assert.deepEqual(pkg.body.getTrackedChanges(), []);
  }

  // undone in part, it is still a change: centred and indented, then left again
  const partial = await tracked(['one', 'two']);
  await partial.getPropertyResolver();
  const p = partial.body.paragraphs[0];
  p.alignment = 'Centered';
  p.leftIndent = 36;
  p.alignment = 'Left';
  assert.deepEqual(partial.body.getTrackedChanges().map((c) => c.type), ['Formatted']);

  // a list attached and detached again under tracking leaves nothing to review
  const listed = await tracked(['one', 'two']);
  await listed.getPropertyResolver();
  await listed.body.paragraphs[0].startNewList();
  assert.equal(listed.body.getTrackedChanges().filter((c) => c.target.kind === 'paragraphProperties').length, 1, 'attached: a formatting change');
  listed.body.paragraphs[0].detachFromList();
  assert.deepEqual(listed.body.getTrackedChanges().filter((c) => c.target.kind === 'paragraphProperties'), [], 'detached: none');
});

// CR-002 section 29 (fix F) and 35, check 28: bold put on an italic run and a plain one is one change,
// as Office JS lists it ("alpha beta"), whatever each run recorded.
test('touching formatting changes by one author are one change, as Office JS lists them (check 28)', async () => {
  const read = async (name) => {
    const pkg = await WordprocessingMLPackage.load(await fixture(`revisions/check28/${name}.docx`));
    await pkg.getBody();
    return pkg;
  };
  const alpha = (pkg) => pkg.body.paragraphs.find((p) => p.text.startsWith('alpha')).p.content
    .filter((el) => el.name?.localPart === 'r')
    .map((r) => [(r.value.content ?? []).map((c) => c.value?.value ?? '').join(''), Boolean(r.value.rPr?.b), Boolean(r.value.rPr?.i)]);
  const pkg = await read('28a-changes');
  // Office JS's listing, the two tables' property changes (section 35) with it
  assert.deepEqual(pkg.body.getTrackedChanges().map((c) => [c.type, c.author, c.text]), [
    ['Formatted', 'Author A', '1a\t1b\r\n2a\t2b\r\n3a\t3b\r\n'],
    ['Formatted', 'Author A', 'x1\ty1\r\n'],
    ['Formatted', 'Author A', 'alpha beta'],
  ]);
  for (const [action, expected] of [['accept', '28a-accept-all'], ['reject', '28a-reject-all']]) {
    const edited = await read('28a-changes');
    edited.body.getTrackedChanges()[2][action]();
    assert.deepEqual(alpha(edited), alpha(await read(expected)), action);
    assert.equal(edited.body.getTrackedChanges().length, 2, `${action}: the tables' changes left`);
  }
});

// --- CR-002 section 35: the tracked changes that were not listed (checks 18, 27 and 28) ---

/** A part's tables and body section, ids, dates and session ids aside, paragraphs as their text. */
async function tablesAndSection(pkg) {
  const clean = (s) => s.replace(/ xmlns:\w+="[^"]*"| w:(rsid\w*|date)="[^"]*"| w16du:dateUtc="[^"]*"| w14:\w+="[^"]*"|<w:proofErr [^>]*\/>/g, '')
    .replace(/<w:p>.*?<\/w:p>|<w:p [^>]*>.*?<\/w:p>/g, (p) => `[${[...p.matchAll(/<w:t(?: [^>]*)?>([^<]*)<\/w:t>/g)].map((m) => m[1]).join('')}]`);
  const xml = await pkg.getMainDocumentPart().getXml();
  return {
    tables: [...xml.matchAll(/<w:tbl>.*?<\/w:tbl>/gs)].map((m) => clean(m[0])),
    section: clean(xml.match(/<w:sectPr[ >](?:(?!<w:sectPr).)*?<\/w:sectPr>\s*<\/w:body>/s)?.[0] ?? ''),
  };
}

test('accept all and reject all resolve table and section property changes as Word did (checks 18 and 28)', async () => {
  const read = async (name) => {
    const pkg = await WordprocessingMLPackage.load(await fixture(`revisions/${name}.docx`));
    await pkg.getBody();
    return pkg;
  };
  for (const [source, accepted, rejected] of [['revisions-word15', 'check18/accept-all', 'check18/reject-all'], ['check28/28a-changes', 'check28/28a-accept-all', 'check28/28a-reject-all']]) {
    for (const [action, word] of [['accept', accepted], ['reject', rejected]]) {
      const pkg = await read(source);
      pkg.body[`${action}All`]();
      assert.deepEqual(await tablesAndSection(pkg), await tablesAndSection(await read(word)), `${source} ${action}All`);
    }
  }
  // listed where they stand: the table's change once, the body's section last
  const listing = (await read('revisions-word15')).body.getTrackedChanges().filter((c) => ['tableProperties', 'sectionProperties'].includes(c.target.kind));
  assert.deepEqual(listing.map((c) => [c.target.kind, c.type, c.author]), [['tableProperties', 'Formatted', 'Author A'], ['sectionProperties', 'Formatted', 'Author A']]);
  assert.equal(listing[0].text, 'Top left\tTop right\r\nBottom left\tBottom right\r\n');
});

test('table, cell, mark and section changes one at a time, as Office JS listed and resolved them (check 27)', async () => {
  const A = 'w:author="Author A" w:date="2026-09-28T01:00:00Z"';
  let nextId = 500;
  const id = () => `w:id="${nextId++}"`;
  const para = (text, pPr = '') => `<w:p>${pPr ? `<w:pPr>${pPr}</w:pPr>` : ''}<w:r><w:t xml:space="preserve">${text}</w:t></w:r></w:p>`;
  const tc = (text, tcPr) => `<w:tc><w:tcPr>${tcPr}</w:tcPr>${para(text)}</w:tc>`;
  const make = async (blocks) => {
    const pkg = await WordprocessingMLPackage.createPackage();
    pkg.getMainDocumentPart().setXml(`<w:document xmlns:w="${W}"><w:body>${blocks}<w:sectPr><w:pgSz w:w="11906" w:h="16838"/></w:sectPr></w:body></w:document>`);
    await pkg.getBody();
    return pkg;
  };
  const listing = (pkg) => pkg.body.getTrackedChanges().map((c) => [c.target.kind, c.type, c.text]);

  // a width change: Word records the old cells over a grid of the old and new edges together, and
  // rejecting collapses it again (check 27, table-width: 2000/1152/853/1995/304/3152, spans 2, 3, 1)
  const W3152 = '<w:tcW w:w="3152" w:type="dxa"/>';
  const widthRow = (n) => `<w:tr>${tc(`a${n}`, `${W3152}<w:tcPrChange ${id()} ${A}><w:tcPr>${W3152}<w:gridSpan w:val="2"/></w:tcPr></w:tcPrChange>`)}`
    + `${tc(`b${n}`, `${W3152}<w:tcPrChange ${id()} ${A}><w:tcPr>${W3152}<w:gridSpan w:val="3"/></w:tcPr></w:tcPrChange>`)}`
    + `${tc(`c${n}`, `${W3152}<w:tcPrChange ${id()} ${A}><w:tcPr>${W3152}</w:tcPr></w:tcPrChange>`)}</w:tr>`;
  const widths = para('Before.') + `<w:tbl><w:tblPr><w:tblW w:w="6000" w:type="dxa"/><w:tblPrChange ${id()} ${A}><w:tblPr><w:tblW w:w="0" w:type="auto"/></w:tblPr></w:tblPrChange></w:tblPr>`
    + `<w:tblGrid><w:gridCol w:w="2000"/><w:gridCol w:w="2005"/><w:gridCol w:w="1995"/><w:tblGridChange ${id()}><w:tblGrid>`
    + [2000, 1152, 853, 1995, 304, 3152].map((w) => `<w:gridCol w:w="${w}"/>`).join('') + '</w:tblGrid></w:tblGridChange></w:tblGrid>'
    + widthRow(1) + widthRow(2) + '</w:tbl>' + para('After.');
  const width = await make(widths);
  assert.deepEqual(listing(width), [['tableProperties', 'Formatted', 'a1\tb1\tc1\r\na2\tb2\tc2\r\n']]);
  width.body.getTrackedChanges()[0].reject();
  const rejected = (await tablesAndSection(width)).tables[0];
  assert.match(rejected, /<w:tblGrid><w:gridCol w:w="3152"\/><w:gridCol w:w="3152"\/><w:gridCol w:w="3152"\/><\/w:tblGrid>/);
  assert.match(rejected, /<w:tblW w:type="auto" w:w="0"\/>/);
  assert.equal(/gridSpan|Change/.test(rejected), false, 'no spans left, no records');

  // a cell's shading: one row changed, the table's own records unchanged, listed with the row's text
  const same = `<w:tblPr><w:tblW w:w="0" w:type="auto"/><w:tblPrChange ${id()} ${A}><w:tblPr><w:tblW w:w="0" w:type="auto"/></w:tblPr></w:tblPrChange></w:tblPr>`
    + `<w:tblGrid><w:gridCol w:w="3000"/><w:gridCol w:w="3000"/><w:tblGridChange ${id()}><w:tblGrid><w:gridCol w:w="3000"/><w:gridCol w:w="3000"/></w:tblGrid></w:tblGridChange></w:tblGrid>`;
  const W3000 = '<w:tcW w:w="3000" w:type="dxa"/>';
  const shaded = await make(para('Before.') + `<w:tbl>${same}<w:tr>${tc('a1', `${W3000}<w:shd w:val="clear" w:color="auto" w:fill="FFFF00"/><w:tcPrChange ${id()} ${A}><w:tcPr>${W3000}</w:tcPr></w:tcPrChange>`)}`
    + `${tc('b1', `${W3000}<w:tcPrChange ${id()} ${A}><w:tcPr>${W3000}</w:tcPr></w:tcPrChange>`)}</w:tr><w:tr>${tc('a2', W3000)}${tc('b2', W3000)}</w:tr></w:tbl>` + para('After.'));
  assert.deepEqual(listing(shaded), [['tableProperties', 'Formatted', 'a1\tb1\r\n']]);

  // an inserted and a deleted cell: listed with the row's text; the cell kept or taken, the one
  // before it spanning its column (check 27: w:gridSpan 2, w:tcW 6000)
  const cellTable = (marker) => para('Before.') + `<w:tbl><w:tblPr><w:tblW w:w="0" w:type="auto"/></w:tblPr><w:tblGrid><w:gridCol w:w="3000"/><w:gridCol w:w="3000"/><w:gridCol w:w="3000"/></w:tblGrid>`
    + `<w:tr>${tc('a1', W3000)}${tc('b1', W3000)}${tc('c1', `${W3000}<w:${marker} ${id()} ${A}/>`)}</w:tr></w:tbl>` + para('After.');
  const cellsOfRow = async (pkg) => [...(await tablesAndSection(pkg)).tables[0].matchAll(/<w:tc>(.*?)<\/w:tc>/g)].map((m) => m[1]);
  for (const [marker, type, keep, take] of [['cellIns', 'Added', 'accept', 'reject'], ['cellDel', 'Deleted', 'reject', 'accept']]) {
    const kept = await make(cellTable(marker));
    assert.deepEqual(listing(kept), [['cell', type, 'a1\tb1\tc1\r\n']]);
    kept.body.getTrackedChanges()[0][keep]();
    assert.deepEqual(await cellsOfRow(kept), ['<w:tcPr><w:tcW w:type="dxa" w:w="3000"/></w:tcPr>[a1]', '<w:tcPr><w:tcW w:type="dxa" w:w="3000"/></w:tcPr>[b1]', '<w:tcPr><w:tcW w:type="dxa" w:w="3000"/></w:tcPr>[c1]'], `${marker} ${keep}`);
    const taken = await make(cellTable(marker));
    taken.body.getTrackedChanges()[0][take]();
    assert.deepEqual(await cellsOfRow(taken), ['<w:tcPr><w:tcW w:type="dxa" w:w="3000"/></w:tcPr>[a1]', '<w:tcPr><w:tcW w:type="dxa" w:w="6000"/><w:gridSpan w:val="2"/></w:tcPr>[b1]'], `${marker} ${take}`);
  }

  // a mark made bold with its run: one change, "Before.\r" (check 27, mark-bold); accept keeps both
  // bold, reject takes both off
  const bold = `<w:p><w:pPr><w:rPr><w:b/><w:rPrChange ${id()} ${A}><w:rPr/></w:rPrChange></w:rPr></w:pPr><w:r><w:rPr><w:b/><w:rPrChange ${id()} ${A}><w:rPr/></w:rPrChange></w:rPr><w:t>Before.</w:t></w:r></w:p>` + para('After.');
  const boldened = await make(bold);
  assert.deepEqual(listing(boldened), [['group', 'Formatted', 'Before.\r']]);
  for (const [action, bolded] of [['accept', true], ['reject', false]]) {
    const pkg = await make(bold);
    pkg.body.getTrackedChanges()[0][action]();
    const p = pkg.body.paragraphs[0].p;
    assert.deepEqual([Boolean(p.pPr?.rPr?.b), Boolean(p.content[0].value.rPr?.b), Boolean(p.pPr?.rPr?.rPrChange)], [bolded, bolded, false], action);
  }

  // a section break's properties: "The end of section one.\f"; reject lays the record over them
  const sectioned = para('The end of section one.', `<w:sectPr><w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="720" w:right="720" w:bottom="720" w:left="720" w:header="708" w:footer="708" w:gutter="0"/><w:sectPrChange ${id()} ${A}><w:sectPr><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="708" w:footer="708" w:gutter="0"/><w:docGrid w:linePitch="0"/></w:sectPr></w:sectPrChange></w:sectPr>`) + para('Section two.');
  const section = await make(sectioned);
  assert.deepEqual(listing(section), [['sectionProperties', 'Formatted', 'The end of section one.\f']]);
  section.body.getTrackedChanges()[0].reject();
  const sectPr = section.body.paragraphs[0].p.pPr.sectPr;
  assert.deepEqual([sectPr.pgSz.w, sectPr.pgMar.top, sectPr.docGrid, sectPr.sectPrChange], [11906, 1440, undefined, undefined]);

  // never listed, resolved by "all": a cell merge (Office JS throws listing one) and a numbering change
  const unlisted = para('Before.') + `<w:tbl><w:tblPr><w:tblW w:w="0" w:type="auto"/></w:tblPr><w:tblGrid><w:gridCol w:w="3000"/></w:tblGrid>`
    + `<w:tr>${tc('a1', `${W3000}<w:vMerge w:val="restart"/>`)}</w:tr><w:tr>${tc('', `${W3000}<w:vMerge/><w:cellMerge ${id()} ${A} w:vMerge="cont"/>`)}</w:tr></w:tbl>`
    + para('Numbered.', `<w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/><w:numberingChange ${id()} ${A} w:original="%1."/></w:numPr>`);
  for (const action of ['accept', 'reject']) {
    const pkg = await make(unlisted);
    assert.deepEqual(listing(pkg), []);
    pkg.body[`${action}All`]();
    const xml = await pkg.getMainDocumentPart().getXml();
    assert.equal(/cellMerge|numberingChange/.test(xml), false, `${action}All: both gone`);
    assert.equal(/<w:vMerge\/>/.test(xml), action === 'accept', `${action}All: the merge ${action === 'accept' ? 'kept' : 'undone'}`);
  }
});

// CR-002 section 37, the editor's finding on 0.3.0: a tracked replacement inside another author's
// insertion left the new w:ins nested in it; Word splits the insertion around it, as for anything
// typed in it (check 21). Since CR-014 section 12 the new text goes first, as Office JS's replacement
// puts it (check 54 case 4), so the replacement's w:del is in the half after it.
test('a tracked replacement inside another\'s insertion splits it around the new text, as Word does', async () => {
  const shape = (p) => p.p.content.map((el) => {
    const name = el.name.localPart;
    if (name === 'r') return `r "${el.value.content.map((c) => c.value.value ?? '').join('')}"`;
    const inner = (el.value.customXmlOrSmartTagOrSdt ?? []).map((i) => i.name.localPart === 'r'
      ? `"${i.value.content.map((c) => c.value.value ?? '').join('')}"`
      : `${i.name.localPart}(${i.value.author}) "${(i.value.customXmlOrSmartTagOrSdt ?? []).map((r) => r.value.content.map((c) => c.value.value ?? '').join('')).join('')}"`);
    return `${name}(${el.value.author}) [${inner.join(', ')}]`;
  });
  const replaced = async (find) => {
    const pkg = await loaded('tracked-changes.docx');
    pkg.author = { name: 'Author C' };
    await pkg.setChangeTrackingMode('TrackAll');
    const p = pkg.body.paragraphs.find((q) => q.text.includes('An insertion'));
    p.search(find, { matchCase: true })[0].insertText('W', 'Replace');
    const ids = (await pkg.getMainDocumentPart().getXml()).match(/<w:(ins|del) w:id="\d+"/g).map((m) => m.match(/\d+/)[0]);
    assert.equal(new Set(ids).size, ids.length, `${find}: every revision id unique`);
    return shape(p).slice(1, 4);
  };
  // at its start: the editor's case; the new text beside the insertion, before it (check 20 case 03)
  assert.deepEqual((await replaced('An')).slice(0, 2), [
    'ins(Author C) ["W"]', 'ins(Jason Harrop) [del(Author C) "An", " insertion"]',
  ]);
  // in its middle
  assert.deepEqual(await replaced('ser'), [
    'ins(Jason Harrop) ["An in"]', 'ins(Author C) ["W"]', 'ins(Jason Harrop) [del(Author C) "ser", "tion"]',
  ]);
  // at its end
  assert.deepEqual(await replaced('insertion'), [
    'ins(Jason Harrop) ["An "]', 'ins(Author C) ["W"]', 'ins(Jason Harrop) [del(Author C) "insertion"]',
  ]);
});

// CR-002 section 37, the editor's finding on 0.3.0 (its ED-005 section 12.27): inserted content was
// tracked only at the top level, so that rejecting it left the text of a link, an inline control, a
// field, a block control or a nested table in the document. Word puts the w:ins inside the holder.
test('everything inserted under tracking is an insertion, in links, controls, fields and nested tables', async () => {
  const inserted = '<w:p><w:r><w:t xml:space="preserve">before </w:t></w:r><w:hyperlink w:anchor="x" w:history="1"><w:r><w:t>link</w:t></w:r></w:hyperlink>'
    + '<w:sdt><w:sdtPr/><w:sdtContent><w:r><w:t>control</w:t></w:r></w:sdtContent></w:sdt><w:fldSimple w:instr="PAGE"><w:r><w:t>7</w:t></w:r></w:fldSimple></w:p>'
    + '<w:sdt><w:sdtPr/><w:sdtContent><w:p><w:r><w:t>in a block control</w:t></w:r></w:p></w:sdtContent></w:sdt>'
    + '<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="4000"/></w:tblGrid><w:tr><w:tc><w:tcPr/>'
    + '<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="2000"/></w:tblGrid><w:tr><w:tc><w:tcPr/><w:p><w:r><w:t>nested</w:t></w:r></w:p></w:tc></w:tr></w:tbl><w:p/></w:tc></w:tr></w:tbl>';
  const words = ['>before <', '>link<', '>control<', '>7<', '>in a block control<', '>nested<'];
  const make = async () => {
    const pkg = await tracked(['kept']);
    await pkg.body.insertXml(inserted, 'End');
    return pkg;
  };
  const pkg = await make();
  const xml = await xmlOf(pkg);
  // no run with text outside a w:ins but the paragraph that was there
  const outside = xml.replace(/<w:ins [^>]*>.*?<\/w:ins>/gs, '').match(/<w:t(?: [^>]*)?>[^<]+<\/w:t>/g);
  assert.deepEqual(outside, ['<w:t>kept</w:t>']);
  assert.match(xml, /<w:hyperlink [^>]*><w:ins /, 'the link\'s run: a w:ins inside the link, as Word writes it');
  assert.match(xml, /<w:fldSimple [^>]*><w:ins /);
  assert.equal((xml.match(/<w:trPr><w:ins /g) ?? []).length, 2, 'both rows, the nested table\'s too');
  // rejected, none of it is left; accepted, all of it is, with no revision
  const rejected = await make();
  rejected.body.rejectAll();
  const after = await xmlOf(rejected);
  for (const word of words) assert.equal(after.includes(word), false, `rejected: ${word} gone`);
  assert.equal(after.includes('<w:tbl>'), false, 'each table went with its last row');
  const accepted = await make();
  accepted.body.acceptAll();
  const kept = await xmlOf(accepted);
  for (const word of words) assert.ok(kept.includes(word), `accepted: ${word} kept`);
  assert.equal(/<w:ins /.test(kept), false);
});

test('insertOoxml into a paragraph under tracking is an insertion, split into another\'s as typed text is', async () => {
  const pkg = await tracked(['kept']);
  const p = pkg.body.paragraphs[0];
  await p.insertOoxml('<w:p><w:r><w:t>A</w:t></w:r><w:hyperlink w:anchor="x"><w:r><w:t>B</w:t></w:r></w:hyperlink></w:p>', 'End');
  const xml = await xmlOf(pkg);
  assert.match(xml, /<w:t>kept<\/w:t><\/w:r><w:ins [^>]*><w:r><w:t>A<\/w:t><\/w:r><\/w:ins><w:hyperlink [^>]*><w:ins [^>]*><w:r><w:t>B<\/w:t>/,
    'the run in a w:ins, the link\'s run in one inside the link');
  // the link keeps the insertion in it apart from the one outside, as Office JS lists them (check 30, part C)
  assert.deepEqual(pkg.body.getTrackedChanges().map((c) => [c.type, c.text]), [['Added', 'A'], ['Added', 'B']]);
  pkg.body.rejectAll();
  assert.equal(pkg.body.paragraphs[0].text, 'kept');

  // inside Bob's insertion, Ada's goes between its halves, as her typing would
  const other = await tracked(['one ']);
  other.author = { name: 'Bob' };
  other.body.paragraphs[0].insertText('two three', 'End');
  other.author = { name: 'Ada' };
  const range = other.body.paragraphs[0].search('three')[0];
  await range.insertOoxml('<w:p><w:r><w:t xml:space="preserve">and </w:t></w:r></w:p>', 'Before');
  assert.deepEqual(other.body.getTrackedChanges().map((c) => [c.author, c.text]), [['Bob', 'two '], ['Ada', 'and '], ['Bob', 'three']]);
  assert.equal(other.body.paragraphs[0].text, 'one two and three');
});

// CR-002 section 37 item 7: what Word writes for an inserted content control, custom XML element or
// smart tag, and what rejecting leaves (test/README.md check 30, run 2026-09-30).
test('an inserted content control is marked with customXmlInsRange pairs, listed as one change, and goes when rejected', async () => {
  const make = async () => {
    const pkg = await tracked(['Kept.']);
    await pkg.body.insertXml('<w:p><w:r><w:t xml:space="preserve">before </w:t></w:r><w:sdt><w:sdtPr><w:tag w:val="inline"/><w:id w:val="101"/></w:sdtPr>'
      + '<w:sdtContent><w:r><w:t>control</w:t></w:r></w:sdtContent></w:sdt><w:r><w:t xml:space="preserve"> after</w:t></w:r></w:p>', 'End');
    return pkg;
  };
  const pkg = await make();
  const xml = await xmlOf(pkg);
  // Word's form (check 30, control-inline): a start before the control whose end is first inside it, a
  // second start last inside whose end follows it, the runs' w:ins inside; the ids in document order
  assert.match(xml, at(/<\/w:ins><w:customXmlInsRangeStart w:id="3"@UTC w:author="Ada" w:date="@DATE"\/><w:sdt><w:sdtPr>.*?<\/w:sdtPr><w:sdtContent><w:customXmlInsRangeEnd w:id="3"\/><w:ins w:id="4" [^>]*><w:r><w:t>control<\/w:t><\/w:r><\/w:ins><w:customXmlInsRangeStart w:id="5"@UTC w:author="Ada" w:date="@DATE"\/><\/w:sdtContent><\/w:sdt><w:customXmlInsRangeEnd w:id="5"\/><w:ins w:id="6" /));
  assert.deepEqual(pkg.body.getTrackedChanges().map((c) => [c.type, c.author, c.text]), [['Added', 'Ada', 'before control after\r']]);
  const [change] = pkg.body.getTrackedChanges();
  assert.equal(change.target.kind, 'group');
  assert.ok(change.target.pieces.some((piece) => piece.target.kind === 'holder'), 'the control\'s own insertion is a piece of the change');
  // the same insertion through a hyperlink, a field and a control that was there: three changes each,
  // as Office JS listed them over the engine's markup (check 30, part C; the editor's E4.g question)
  for (const holder of ['<w:hyperlink w:anchor="x">', '<w:fldSimple w:instr="PAGE">', '<w:sdt><w:sdtPr><w:id w:val="7"/></w:sdtPr><w:sdtContent>']) {
    const close = holder.startsWith('<w:sdt') ? '</w:sdtContent></w:sdt>' : holder.startsWith('<w:fld') ? '</w:fldSimple>' : '</w:hyperlink>';
    const again = await tracked(['Kept.']);
    await again.body.insertXml(`<w:p><w:r><w:t xml:space="preserve">before </w:t></w:r>${holder}<w:r><w:t>link</w:t></w:r>${close}<w:r><w:t xml:space="preserve"> after</w:t></w:r></w:p>`, 'End');
    const texts = again.body.getTrackedChanges().map((c) => c.text);
    if (holder.startsWith('<w:sdt')) assert.deepEqual(texts, ['before link after\r'], 'a control the engine inserts carries the markers: one change');
    else assert.deepEqual(texts, ['before ', 'link', ' after\r'], holder);
  }
  // rejected: nothing of it is left, the control included (Word: "Kept." alone)
  const rejected = await make();
  assert.equal(rejected.body.rejectAll(), 1);
  assert.deepEqual(rejected.body.paragraphs.map((p) => p.text), ['Kept.']);
  assert.equal(/<w:sdt>|customXmlInsRange|<w:ins /.test(await xmlOf(rejected)), false);
  // accepted: the control stays, no marker and no w:ins
  const accepted = await make();
  assert.equal(accepted.body.acceptAll(), 1);
  const kept = await xmlOf(accepted);
  assert.match(kept, /<w:r><w:t xml:space="preserve">before <\/w:t><\/w:r><w:sdt><w:sdtPr>.*?<\/w:sdtPr><w:sdtContent><w:r><w:t>control<\/w:t><\/w:r><\/w:sdtContent><\/w:sdt><w:r><w:t xml:space="preserve"> after<\/w:t><\/w:r>/);
  assert.equal(/customXmlInsRange|<w:ins /.test(kept), false);
});

test('an inserted block control and custom XML element are marked the same way; a smart tag goes into the w:ins', async () => {
  const pkg = await tracked(['Kept.']);
  await pkg.body.insertXml('<w:p><w:r><w:t>before</w:t></w:r></w:p><w:sdt><w:sdtPr><w:id w:val="102"/></w:sdtPr><w:sdtContent><w:p><w:r><w:t>in a block control</w:t></w:r></w:p></w:sdtContent></w:sdt>'
    + '<w:p><w:r><w:t xml:space="preserve">in </w:t></w:r><w:customXml w:element="thing" w:uri="urn:example"><w:r><w:t>custom</w:t></w:r></w:customXml>'
    + '<w:smartTag w:uri="urn:schemas-microsoft-com:office:smarttags" w:element="City"><w:r><w:t>Sydney</w:t></w:r></w:smartTag><w:r><w:t xml:space="preserve"> after</w:t></w:r></w:p>', 'End');
  const xml = await xmlOf(pkg);
  assert.match(xml, /<\/w:p><w:customXmlInsRangeStart w:id="\d+" [^>]*\/><w:sdt><w:sdtPr>.*?<\/w:sdtPr><w:sdtContent><w:customXmlInsRangeEnd w:id="\d+"\/><w:p>.*?<\/w:p><w:customXmlInsRangeStart [^>]*\/><\/w:sdtContent><\/w:sdt><w:customXmlInsRangeEnd w:id="\d+"\/><w:p>/,
    'the block control: markers around it and inside, at block level');
  assert.match(xml, /<w:customXmlInsRangeStart [^>]*\/><w:customXml [^>]*><w:customXmlInsRangeEnd w:id="\d+"\/><w:ins [^>]*><w:r><w:t>custom<\/w:t><\/w:r><\/w:ins><w:customXmlInsRangeStart [^>]*\/><\/w:customXml><w:customXmlInsRangeEnd w:id="\d+"\/>/,
    'custom XML: the same');
  // the smart tag in the w:ins with the runs beside it, its own runs plain (check 30, smart-tag: what
  // Word writes, and what it rewrites the engine's older form into)
  assert.match(xml, /<w:customXmlInsRangeEnd w:id="\d+"\/><w:ins [^>]*><w:smartTag [^>]*><w:r><w:t>Sydney<\/w:t><\/w:r><\/w:smartTag><w:r><w:t xml:space="preserve"> after<\/w:t><\/w:r><\/w:ins><\/w:p>/);
  // one change across the block control, as Word lists it ("before the control\rin a block control\r(end of insertion)")
  assert.deepEqual(pkg.body.getTrackedChanges().map((c) => c.text), ['before\rin a block control\rin customSydney after\r']);
  pkg.body.rejectAll();
  const after = await xmlOf(pkg);
  for (const gone of ['<w:sdt>', '<w:customXml ', '<w:smartTag ', 'customXmlInsRange', '<w:ins ']) assert.equal(after.includes(gone), false, `${gone} gone`);
  assert.equal(pkg.body.paragraphs.map((p) => p.text).join('|'), 'Kept.');
});

test('a control that was there before and is typed into under tracking stays, empty, when the typing is rejected', async () => {
  // check 30, existing-control-typed: without the markers, the control is not part of the insertion
  const pkg = await tracked(['Kept.']);
  pkg.changeTrackingMode = 'Off';
  const control = pkg.body.paragraphs[0].getRange('End').insertContentControl();
  pkg.changeTrackingMode = 'TrackAll';
  control.insertText('typed into an existing control', 'Replace');
  assert.match(await xmlOf(pkg), /<w:t>Kept\.<\/w:t><\/w:r><w:sdt><w:sdtPr>.*?<\/w:sdtPr><w:sdtContent><w:ins [^>]*><w:r><w:t>typed into an existing control<\/w:t><\/w:r><\/w:ins><\/w:sdtContent><\/w:sdt><\/w:p>/,
    'the text inside the control (before, an empty control put it at the paragraph start)');
  assert.equal(control.getRange().start, 5, 'the empty control sat after "Kept."');
  assert.deepEqual(pkg.body.getTrackedChanges().map((c) => c.text), ['typed into an existing control']);
  assert.equal((await xmlOf(pkg)).includes('customXmlInsRange'), false);
  pkg.body.rejectAll();
  assert.match(await xmlOf(pkg), /<w:t>Kept\.<\/w:t><\/w:r><w:sdt><w:sdtPr>.*?<\/w:sdtPr><w:sdtContent\/><\/w:sdt><\/w:p>/, 'the control stays, emptied');
});

test('a new control under tracking - empty, over inserted text, over text that was there - is itself the insertion', async () => {
  // check 30, new-control-typed: an empty control at the end, typed into
  const typed = await tracked(['Kept.']);
  const control = typed.body.paragraphs[0].getRange('End').insertContentControl();
  control.insertText('typed in a new control', 'Replace');
  assert.match(await xmlOf(typed), /<w:customXmlInsRangeStart [^>]*\/><w:sdt><w:sdtPr>.*?<\/w:sdtPr><w:sdtContent><w:customXmlInsRangeEnd w:id="\d+"\/><w:ins [^>]*><w:r><w:t>typed in a new control<\/w:t><\/w:r><\/w:ins><w:customXmlInsRangeStart [^>]*\/><\/w:sdtContent><\/w:sdt><w:customXmlInsRangeEnd w:id="\d+"\/><\/w:p>/);
  assert.deepEqual(typed.body.getTrackedChanges().map((c) => c.text), ['typed in a new control']);
  typed.body.rejectAll();
  assert.match(await xmlOf(typed), /<w:p[^>]*><w:r><w:t>Kept\.<\/w:t><\/w:r><\/w:p>/, 'control and text gone');
  // inserted-text-wrapped: text inserted, then wrapped (Range.insertContentControl over a span)
  const wrapped = await tracked(['Kept.']);
  const range = wrapped.body.paragraphs[0].insertText(' inserted words', 'End');
  range.insertContentControl();
  assert.match(await xmlOf(wrapped), /<w:customXmlInsRangeStart [^>]*\/><w:sdt>.*?<w:sdtContent><w:customXmlInsRangeEnd w:id="\d+"\/><w:ins [^>]*><w:r><w:t xml:space="preserve"> inserted words<\/w:t><\/w:r><\/w:ins><w:customXmlInsRangeStart [^>]*\/><\/w:sdtContent><\/w:sdt><w:customXmlInsRangeEnd w:id="\d+"\/>/);
  assert.deepEqual(wrapped.body.getTrackedChanges().map((c) => c.text), [' inserted words']);
  wrapped.body.rejectAll();
  assert.equal(wrapped.body.paragraphs[0].text, 'Kept.');
  // over text that was there: rejecting takes the control away and leaves the text (the markers'
  // own meaning; not measured in Word)
  const plain = await tracked(['Kept. Wrapped.']);
  plain.body.paragraphs[0].search('Wrapped.')[0].insertContentControl();
  assert.equal(plain.body.getTrackedChanges().length, 1);
  assert.equal(plain.body.getTrackedChanges()[0].target.kind, 'holder');
  plain.body.rejectAll();
  assert.equal(plain.body.paragraphs[0].text, 'Kept. Wrapped.');
  assert.equal((await xmlOf(plain)).includes('<w:sdt>'), false);
  // and accepted, the control stays with no marker
  const kept = await tracked(['Kept. Wrapped.']);
  kept.body.paragraphs[0].search('Wrapped.')[0].insertContentControl();
  kept.body.acceptAll();
  assert.match(await xmlOf(kept), /<w:sdt><w:sdtPr>.*?<\/w:sdtPr><w:sdtContent><w:r><w:t>Wrapped\.<\/w:t><\/w:r><\/w:sdtContent><\/w:sdt>/);
  assert.equal((await xmlOf(kept)).includes('customXmlInsRange'), false);
  // a paragraph wrapped in a block control (Paragraph.insertContentControl)
  const block = await tracked(['Kept.', 'Wrapped.']);
  block.body.paragraphs[1].insertContentControl();
  assert.match(await xmlOf(block), /<\/w:p><w:customXmlInsRangeStart [^>]*\/><w:sdt>.*?<w:sdtContent><w:customXmlInsRangeEnd w:id="\d+"\/><w:p(?: [^>]*)?><w:r><w:t>Wrapped\.<\/w:t><\/w:r><\/w:p><w:customXmlInsRangeStart [^>]*\/><\/w:sdtContent><\/w:sdt><w:customXmlInsRangeEnd w:id="\d+"\/>/);
  block.body.rejectAll();
  assert.deepEqual(block.body.paragraphs.map((p) => p.text), ['Kept.', 'Wrapped.']);
  assert.equal((await xmlOf(block)).includes('<w:sdt>'), false);
});

test('Word\'s own markup for a control inserted under tracking is listed as one change and rejects away (check 30)', async () => {
  // what Word 16.0.20326 wrote for check 30's control-inline case, ids and dates as it wrote them
  const word = '<w:p><w:pPr><w:rPr><w:ins w:id="0" w:author="Author B" w:date="2026-09-30T12:13:00Z"/></w:rPr></w:pPr><w:ins w:id="1" w:author="Author B" w:date="2026-09-30T12:13:00Z"><w:r><w:t xml:space="preserve">before </w:t></w:r></w:ins>'
    + '<w:customXmlInsRangeStart w:id="2" w:author="Author B" w:date="2026-09-30T12:13:00Z"/><w:sdt><w:sdtPr><w:alias w:val="Inline"/><w:tag w:val="inline"/><w:id w:val="101"/></w:sdtPr><w:sdtContent><w:customXmlInsRangeEnd w:id="2"/>'
    + '<w:ins w:id="3" w:author="Author B" w:date="2026-09-30T12:13:00Z"><w:r><w:t>control</w:t></w:r></w:ins><w:customXmlInsRangeStart w:id="4" w:author="Author B" w:date="2026-09-30T12:13:00Z"/></w:sdtContent></w:sdt><w:customXmlInsRangeEnd w:id="4"/>'
    + '<w:ins w:id="5" w:author="Author B" w:date="2026-09-30T12:13:00Z"><w:r><w:t xml:space="preserve"> after</w:t></w:r></w:ins></w:p>';
  const make = async () => {
    const pkg = await untracked(['Kept.']);
    await pkg.body.insertXml(word, 'End');
    return pkg;
  };
  const pkg = await make();
  assert.deepEqual(pkg.body.getTrackedChanges().map((c) => [c.type, c.author, c.text]), [['Added', 'Author B', 'before control after\r']]);
  pkg.body.rejectAll();
  assert.deepEqual(pkg.body.paragraphs.map((p) => p.text), ['Kept.']);
  assert.equal(/<w:sdt>|customXmlInsRange/.test(await xmlOf(pkg)), false);
  const accepted = await make();
  accepted.body.acceptAll();
  const kept = await xmlOf(accepted);
  assert.match(kept, /<w:sdtContent><w:r><w:t>control<\/w:t><\/w:r><\/w:sdtContent>/);
  assert.equal(/customXmlInsRange|<w:ins /.test(kept), false);
  // a marker pair on its own, in no such form, is left alone by the listing and swept by accept or reject all
  const stray = await untracked(['Kept.']);
  await stray.body.insertXml('<w:p><w:customXmlInsRangeStart w:id="9" w:author="Author B" w:date="2026-09-30T12:13:00Z"/><w:r><w:t>x</w:t></w:r><w:customXmlInsRangeEnd w:id="9"/></w:p>', 'End');
  assert.equal(stray.body.getTrackedChanges().length, 0);
  stray.body.rejectAll();
  assert.equal((await xmlOf(stray)).includes('customXmlInsRange'), false);
  assert.equal(stray.body.paragraphs[1].text, 'x');
});

// CR-002 section 44: what Word writes for a field inserted under tracking, and what it lists and leaves
// (test/README.md check 30, gestures."field-inserted", Word 16.0.20326.20158)
test('a field Word inserted under tracking is one change, its result the text, and rejects away whole (check 30)', async () => {
  const word = JSON.parse(await readFile(join(fixturesDir, 'revisions/check30/result.json'), 'utf8')).gestures['field-inserted'];
  const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
  const make = async (blocks = word.markup) => {
    const pkg = await WordprocessingMLPackage.createPackage();
    pkg.getMainDocumentPart().setContents((await unmarshalString(`<w:document xmlns:w="${W}"><w:body>${blocks.join('')}</w:body></w:document>`)).value);
    return pkg;
  };
  const blocksOf = async (pkg) => (await pkg.getMainDocumentPart().getXml()).match(/<w:body>(.*)<\/w:body>/s)[1].match(/<w:p\/>|<w:p>.*?<\/w:p>/gs);
  // Word's markup: a w:ins around the begin and the instruction, another around the end, the separator and "1" plain
  const pkg = await make();
  assert.deepEqual(pkg.body.getTrackedChanges().map((c) => ({ type: c.type, author: c.author, text: c.text })),
    word.listed.map(({ type, author, text }) => ({ type, author, text })));
  const [change] = pkg.body.getTrackedChanges();
  assert.equal(change.target.kind, 'field');
  assert.equal(change.getRange().text, '1');
  pkg.body.rejectAll();
  assert.deepEqual(await blocksOf(pkg), word.rejectAll.markup, 'Word\'s reject all took the field away, its result too');
  const accepted = await make();
  accepted.body.acceptAll();
  assert.deepEqual(await blocksOf(accepted), word.acceptAll.markup);
  const one = await make();
  one.body.getTrackedChanges()[0].reject();
  assert.deepEqual(await blocksOf(one), word.rejectAll.markup, 'the one change rejected on its own');
  // a field whose end is plain is not this form: its insertion is listed and resolved on its own, as before
  const plainEnd = await make([word.markup[0].replace(/<w:ins w:id="1"[^>]*>(<w:r><w:fldChar w:fldCharType="end"\/><\/w:r>)<\/w:ins>/, '$1')]);
  assert.deepEqual(plainEnd.body.getTrackedChanges().map((c) => [c.target.kind, c.text]), [['run', '']]);
});

// CR-002 section 44: a note goes with its reference. In the editor's review-for-word file Word 15 saved
// (its packages/editor-model/test/fixtures/review/, 1c90869), note 1's reference is inside a w:ins and
// note 2's inside a w:del; Word's Accept All left note 1 alone, its Reject All note 2 alone (Word 2010
// the same), each renumbered 1 by Word's save.
test('accepting or rejecting all takes a footnote out of its part when its reference goes, as Word 15 did', async () => {
  const notesOf = async (pkg) => [...(await pkg.getMainDocumentPart().footnotesPart.getXml()).matchAll(/<w:footnote\b([^>]*)>(.*?)<\/w:footnote>/gs)]
    .filter(([, attributes]) => !/w:type="(separator|continuationSeparator|continuationNotice)"/.test(attributes))
    .map(([, , inner]) => [...inner.matchAll(/<w:t(?: [^>]*)?>([^<]*)<\/w:t>/g)].map((m) => m[1]).join('').trim());
  const referencesOf = async (pkg) => [...(await pkg.getMainDocumentPart().getXml()).matchAll(/<w:footnoteReference\b/g)].length;
  for (const [what, saved] of [['acceptAll', 'review-for-word-word15-accepted.docx'], ['rejectAll', 'review-for-word-word15-rejected.docx']]) {
    const pkg = await WordprocessingMLPackage.load(await fixture('revisions/review/review-for-word-word15.docx'));
    (await pkg.getBody())[what]();
    const back = await WordprocessingMLPackage.load(await pkg.save());
    const word = await WordprocessingMLPackage.load(await fixture(`revisions/review/${saved}`));
    assert.deepEqual(await notesOf(back), await notesOf(word), what);
    assert.equal(await referencesOf(back), await referencesOf(word), what);
  }
});

test('a note whose reference still stands is kept, and a row\'s or an endnote\'s goes with it', async () => {
  const W = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"';
  const REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
  const part = (name, type, xml) => `<pkg:part pkg:name="${name}" pkg:contentType="${type}"><pkg:xmlData>${xml}</pkg:xmlData></pkg:part>`;
  const note = (kind, id, text) => `<w:${kind} w:id="${id}"><w:p><w:r><w:t>${text}</w:t></w:r></w:p></w:${kind}>`;
  const separators = (kind) => `<w:${kind} w:type="separator" w:id="-1"><w:p><w:r><w:separator/></w:r></w:p></w:${kind}><w:${kind} w:type="continuationSeparator" w:id="0"><w:p><w:r><w:continuationSeparator/></w:r></w:p></w:${kind}>`;
  const ref = (kind, id) => `<w:r><w:${kind}Reference w:id="${id}"/></w:r>`;
  const del = (inner) => `<w:del w:id="90" w:author="Author A" w:date="2026-10-16T00:00:00Z">${inner}</w:del>`;
  const body = [
    // note 1: one reference deleted, another plain - it stays
    `<w:p><w:r><w:t>One</w:t></w:r>${del(ref('footnote', 1))}</w:p>`,
    `<w:p><w:r><w:t>Again</w:t></w:r>${ref('footnote', 1)}</w:p>`,
    // note 2: in a deleted row
    `<w:tbl><w:tblPr><w:tblW w:w="0" w:type="auto"/></w:tblPr><w:tblGrid><w:gridCol w:w="4000"/></w:tblGrid>`
      + `<w:tr><w:tc><w:p><w:r><w:t>kept row</w:t></w:r></w:p></w:tc></w:tr>`
      + `<w:tr><w:trPr><w:del w:id="91" w:author="Author A" w:date="2026-10-16T00:00:00Z"/></w:trPr><w:tc><w:p><w:pPr><w:rPr><w:del w:id="92" w:author="Author A" w:date="2026-10-16T00:00:00Z"/></w:rPr></w:pPr>${del('<w:r><w:delText>gone</w:delText></w:r>' + ref('footnote', 2))}</w:p></w:tc></w:tr></w:tbl>`,
    // endnote 1: deleted
    `<w:p><w:r><w:t>End</w:t></w:r>${del(ref('endnote', 1))}</w:p>`,
  ].join('');
  const flat = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><pkg:package xmlns:pkg="http://schemas.microsoft.com/office/2006/xmlPackage">'
    + part('/_rels/.rels', 'application/vnd.openxmlformats-package.relationships+xml', `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${REL}/officeDocument" Target="word/document.xml"/></Relationships>`)
    + part('/word/_rels/document.xml.rels', 'application/vnd.openxmlformats-package.relationships+xml', `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${REL}/footnotes" Target="footnotes.xml"/><Relationship Id="rId2" Type="${REL}/endnotes" Target="endnotes.xml"/></Relationships>`)
    + part('/word/document.xml', 'application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml', `<w:document ${W}><w:body>${body}</w:body></w:document>`)
    + part('/word/footnotes.xml', 'application/vnd.openxmlformats-officedocument.wordprocessingml.footnotes+xml', `<w:footnotes ${W}>${separators('footnote')}${note('footnote', 1, 'Still referenced.')}${note('footnote', 2, 'In the deleted row.')}</w:footnotes>`)
    + part('/word/endnotes.xml', 'application/vnd.openxmlformats-officedocument.wordprocessingml.endnotes+xml', `<w:endnotes ${W}>${separators('endnote')}${note('endnote', 1, 'Deleted with its reference.')}</w:endnotes>`)
    + '</pkg:package>';
  const ids = async (pkg, kind) => [...(await pkg.getMainDocumentPart()[`${kind}sPart`].getXml()).matchAll(new RegExp(`<w:${kind}\\b[^>]*w:id="(-?\\d+)"`, 'g'))].map((m) => Number(m[1])).sort((a, b) => a - b);
  const pkg = await WordprocessingMLPackage.load(flat);
  (await pkg.getBody()).acceptAll();
  const back = await WordprocessingMLPackage.load(await pkg.save());
  assert.deepEqual(await ids(back, 'footnote'), [-1, 0, 1], 'note 1 still referenced, note 2 gone with its row, the separators kept');
  assert.deepEqual(await ids(back, 'endnote'), [-1, 0]);
  // rejected, every reference comes back and every note stays
  const rejected = await WordprocessingMLPackage.load(flat);
  (await rejected.getBody()).rejectAll();
  const kept = await WordprocessingMLPackage.load(await rejected.save());
  assert.deepEqual(await ids(kept, 'footnote'), [-1, 0, 1, 2]);
  assert.deepEqual(await ids(kept, 'endnote'), [-1, 0, 1]);
});

// CR-002 section 45: a bookmark goes whole with the content it marked. docx4j's CR-043 probe (its
// docx4j-core-tests resources revisions/cr043/, 5e895232f; Word 16.0.20326, through Word's object model)
// bookmarked a word and deleted it (C11: the start before the w:del, the end inside it) and put a bookmark
// on inserted text (C11b: both markers outside the w:ins). Word's Accept All took c11_deleted away whole,
// its Reject All c11b_inserted; each left the other bookmark over its text.
const bookmarksOf = async (pkg) => {
  const xml = await pkg.getMainDocumentPart().getXml();
  const tags = [...xml.matchAll(/<w:bookmark(Start|End)\b([^>]*)>/g)].map((m) => ({ kind: m[1], id: m[2].match(/w:id="([^"]*)"/)?.[1], name: m[2].match(/w:name="([^"]*)"/)?.[1], at: m.index }));
  const starts = tags.filter((t) => t.kind === 'Start');
  const ends = tags.filter((t) => t.kind === 'End');
  const out = {};
  for (const start of starts) {
    const end = ends.find((e) => e.id === start.id);
    out[start.name] = end ? [...xml.slice(start.at, end.at).matchAll(/<w:t(?: [^>]*)?>([^<]*)<\/w:t>/g)].map((m) => m[1]).join('') : '(no end)';
  }
  for (const end of ends) if (!starts.some((s) => s.id === end.id)) out[`end ${end.id}`] = '(no start)';
  return out;
};

test('accepting or rejecting all takes a bookmark away whole with the content it marked, as Word did (CR-043 probe, C11 and C11b)', async () => {
  for (const [what, saved] of [['acceptAll', 'cr043-accept-all.docx'], ['rejectAll', 'cr043-reject-all.docx']]) {
    const pkg = await WordprocessingMLPackage.load(await fixture('revisions/cr043/cr043-tracked.docx'));
    (await pkg.getBody())[what]();
    const word = await WordprocessingMLPackage.load(await fixture(`revisions/cr043/${saved}`));
    assert.deepEqual(await bookmarksOf(pkg), await bookmarksOf(word), what);
  }
  assert.deepEqual(await bookmarksOf(await WordprocessingMLPackage.load(await fixture('revisions/cr043/cr043-accept-all.docx'))), { c11b_inserted: 'C11b INSERTED WORDS' });
});

test('a bookmark with a marker in removed content, or emptied by a removal, goes whole; one empty before stays', async () => {
  const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
  const D = 'w:author="Author A" w:date="2026-10-16T00:00:00Z"';
  const r = (text) => `<w:r><w:t xml:space="preserve">${text}</w:t></w:r>`;
  const del = (id, inner) => `<w:del w:id="${id}" ${D}>${inner}</w:del>`;
  const start = (id, name) => `<w:bookmarkStart w:id="${id}" w:name="${name}"/>`;
  const end = (id) => `<w:bookmarkEnd w:id="${id}"/>`;
  const body = [
    // its end inside the deletion, text beside it outside: docx4j's reading, the bookmark goes whole
    `<w:p>${r('Beside: ')}${start(1, 'beside')}${r('kept ')}${del(11, `<w:r><w:delText>gone</w:delText></w:r>${end(1)}`)}</w:p>`,
    // around a deletion and nothing else: emptied when it is accepted (docx4j CR-043 U15)
    `<w:p>${r('Around: ')}${start(2, 'around')}${del(12, '<w:r><w:delText>deleted</w:delText></w:r>')}${end(2)}${r(' after')}</w:p>`,
    // empty before, beside a deletion: stays
    `<w:p>${r('Point: ')}${start(3, 'point')}${end(3)}${del(13, '<w:r><w:delText>x</w:delText></w:r>')}</w:p>`,
    // around a deletion and text: keeps its text
    `<w:p>${r('Wider: ')}${start(4, 'wider')}${r('kept ')}${del(14, '<w:r><w:delText>gone</w:delText></w:r>')}${r(' too')}${end(4)}</w:p>`,
    // from one paragraph to an insertion in the next: the start goes with the end when the insertion is rejected
    `<w:p>${r('Across: ')}${start(5, 'across')}${r('first')}</w:p>`,
    `<w:p>${r('Next: ')}<w:ins w:id="15" ${D}>${r('inserted')}${end(5)}</w:ins>${r(' plain')}</w:p>`,
  ].join('');
  const make = async () => {
    const pkg = await WordprocessingMLPackage.createPackage();
    pkg.getMainDocumentPart().setContents((await unmarshalString(`<w:document xmlns:w="${W}"><w:body>${body}</w:body></w:document>`)).value);
    return pkg;
  };
  const accepted = await make();
  accepted.body.acceptAll();
  assert.deepEqual(await bookmarksOf(accepted), { point: '', wider: 'kept  too', across: 'firstNext: inserted' });
  const rejected = await make();
  rejected.body.rejectAll();
  assert.deepEqual(await bookmarksOf(rejected), { beside: 'kept gone', around: 'deleted', point: '', wider: 'kept gone too' });
  // one change accepted on its own
  const one = await make();
  one.body.getTrackedChanges().find((c) => c.text === 'deleted').accept();
  assert.deepEqual(Object.keys(await bookmarksOf(one)).sort(), ['across', 'beside', 'point', 'wider']);
});

// A 4 x 3 PNG, as content-c.test.mjs has it.
const PNG = 'iVBORw0KGgoAAAANSUhEUgAAAAQAAAADCAIAAAA7ljmRAAAACXBIWXMAAA7EAAAOxAGVKw4bAAAAEElEQVR4nGN4YGAARww4OQAs9g8Bfw7KYwAAAABJRU5ErkJggg==';

// CR-002 section 46 (D7): a part only the resolved content referenced goes with it. In docx4j's CR-043 probe
// Word's Accept All took the image of the picture C05 deleted and the three headers and three footers of
// the section whose break C06 deleted (six of each became three), and its Reject All took the image of
// the picture C04 inserted. Word renames parts when it saves, so what is compared is what is left: the
// header and footer parts and their text, and the images' bytes.
const partsLeft = async (pkg) => {
  const parts = [...pkg.parts.values()];
  const named = (re) => parts.filter((p) => re.test(p.partName.name));
  const textOf = async (p) => (await p.getXml()).replace(/<w:delText[^>]*>[^<]*<\/w:delText>/g, '').replace(/<[^>]+>/g, '').trim();
  const hex = (bytes) => [...bytes.slice(0, 64)].map((b) => b.toString(16).padStart(2, '0')).join('') + ':' + bytes.length;
  return {
    headers: (await Promise.all(named(/^\/word\/header\d+\.xml$/).map(textOf))).sort(),
    footers: (await Promise.all(named(/^\/word\/footer\d+\.xml$/).map(textOf))).sort(),
    images: (await Promise.all(named(/^\/word\/media\//).map(async (p) => hex(await p.getBytes())))).sort(),
  };
};
const unreferenced = async (pkg) => {
  const main = pkg.getMainDocumentPart();
  const xml = await main.getXml();
  return main.relationshipsPart.list
    .filter((r) => /\/(header|footer|image)$/.test(r.type) && !xml.includes(`"${r.id}"`))
    .map((r) => r.target);
};
test('accepting or rejecting all takes the parts only the removed content referenced, as Word did (CR-043 probe, C04, C05, C06)', async () => {
  for (const [what, word] of [['acceptAll', 'cr043-accept-all.docx'], ['rejectAll', 'cr043-reject-all.docx']]) {
    const pkg = await WordprocessingMLPackage.load(await fixture('revisions/cr043/cr043-tracked.docx'));
    (await pkg.getBody())[what]();
    const ours = await partsLeft(pkg);
    const words = await partsLeft(await WordprocessingMLPackage.load(await fixture(`revisions/cr043/${word}`)));
    assert.equal(ours.headers.length, words.headers.length, `${what}: header parts`);
    assert.equal(ours.footers.length, words.footers.length, `${what}: footer parts`);
    assert.deepEqual(ours.images, words.images, `${what}: the image left is Word's`);
    assert.deepEqual(await unreferenced(pkg), [], `${what}: no header, footer or image left unreferenced`);
    // Accept All resolves the headers' and footers' own changes too, so their text is Word's; Reject All
    // leaves them (Body.rejectAll resolves the body's story only, section 45)
    if (what === 'acceptAll') assert.deepEqual([ours.headers, ours.footers], [words.headers, words.footers]);
  }
});

test('a relationship the removed content held goes when nothing else in the part uses it, and its part when nothing targets it', async () => {
  const D = 'w:author="Author A" w:date="2026-10-16T00:00:00Z"';
  const make = async () => {
    const pkg = await WordprocessingMLPackage.createPackage();
    const body = pkg.body;
    // four pictures, each its own image part: a deleted, an inserted, one deleted here and kept there, and
    // one the header also shows
    const pictures = ['deleted', 'inserted', 'twice', 'header'].map((name) => body.insertInlinePictureFromBase64(PNG, 'End', { name }));
    const ids = Object.fromEntries(pictures.map((p) => [p.inline.docPr.name, p.inline.graphic.graphicData.any[0].value.blipFill.blip.embed]));
    const main = pkg.getMainDocumentPart();
    let xml = await main.getXml();
    const runOf = (id) => {
      const at = xml.indexOf(`r:embed="${id}"`);
      const start = xml.lastIndexOf('<w:r>', at);
      const end = xml.indexOf('</w:r>', at) + '</w:r>'.length;
      return [start, end];
    };
    const wrap = (id, open, close) => { const [s, e] = runOf(id); xml = xml.slice(0, s) + open + xml.slice(s, e) + close + xml.slice(e); };
    const twiceRun = xml.slice(...runOf(ids.twice));
    wrap(ids.deleted, `<w:del w:id="91" ${D}>`, '</w:del>');
    wrap(ids.inserted, `<w:ins w:id="92" ${D}>`, '</w:ins>');
    wrap(ids.twice, `<w:del w:id="93" ${D}>`, `</w:del>${twiceRun}`);    // the same relationship, kept beside
    wrap(ids.header, `<w:del w:id="94" ${D}>`, '</w:del>');
    main.setXml(xml);
    await main.getContents();
    // the header shows the fourth picture too, through a relationship of its own to the same image part
    const image = main.relationshipsPart.getPart(ids.header);
    const header = new HeaderPart();
    main.relationshipsPart.addPart(header);
    header.setXml('<w:hdr xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:p/></w:hdr>');
    header.getRelationshipsPart(true).addPart(image, 'REUSE_EXISTING');
    return { pkg, ids, images: () => [...pkg.parts.values()].filter((p) => p.partName.name.startsWith('/word/media/')).length };
  };
  const rels = (pkg) => pkg.getMainDocumentPart().relationshipsPart.list.map((r) => r.id);

  const accepted = await make();
  assert.equal(accepted.images(), 4);
  accepted.pkg.body.acceptAll();
  assert.ok(!rels(accepted.pkg).includes(accepted.ids.deleted), 'the deleted picture\'s relationship goes');
  assert.ok(rels(accepted.pkg).includes(accepted.ids.inserted), 'the inserted picture, accepted, keeps its relationship');
  assert.ok(rels(accepted.pkg).includes(accepted.ids.twice), 'a relationship still used beside the deletion stays');
  assert.ok(!rels(accepted.pkg).includes(accepted.ids.header), 'the relationship goes from the main part');
  assert.equal(accepted.images(), 3, 'the deleted picture\'s image goes; the one the header still targets stays');

  const rejected = await make();
  rejected.pkg.body.rejectAll();
  for (const id of [rejected.ids.deleted, rejected.ids.twice, rejected.ids.header]) assert.ok(rels(rejected.pkg).includes(id), `${id} kept: its content was kept`);
  assert.ok(!rels(rejected.pkg).includes(rejected.ids.inserted), 'the inserted picture\'s relationship goes');
  assert.equal(rejected.images(), 3);

  // and the saved package is consistent: it reloads, with what was kept
  const again = await WordprocessingMLPackage.load(await accepted.pkg.save());
  assert.equal([...again.parts.values()].filter((p) => p.partName.name.startsWith('/word/media/')).length, 3);
});

// CR-002 section 46.1: a picture inserted or deleted under tracking is a revision, in the form Word wrote
// for docx4j's CR-043 probe - C04, `<w:ins><w:r><w:drawing>`, and C05, `<w:del><w:r><w:drawing>` - so
// that rejecting the one or accepting the other takes the picture, and with it its image (D7).
const imageParts = (pkg) => [...pkg.parts.values()].filter((p) => p.partName.name.startsWith('/word/media/')).length;
const bodyXml = async (pkg) => {
  const xml = await pkg.getMainDocumentPart().getXml();
  return xml.slice(xml.indexOf('<w:body>'), xml.indexOf('</w:body>'))
    .replace(/<w:drawing>.*?<\/w:drawing>/gs, '<w:drawing/>').replace(/ w:id="\d+"| w:author="[^"]*"| w:date="[^"]*"| w16du:dateUtc="[^"]*"/g, '');
};

test('a picture inserted under tracking is an insertion, as Word writes one (CR-043 probe, C04)', async () => {
  const make = async () => {
    const pkg = await WordprocessingMLPackage.createPackage();
    pkg.body.insertParagraph('Kept.', 'End');
    pkg.changeTrackingMode = 'TrackAll';
    pkg.body.insertInlinePictureFromBase64(PNG, 'End');
    pkg.body.paragraphs[0].insertInlinePictureFromBase64(PNG, 'End');
    return pkg;
  };
  const pkg = await make();
  const xml = await bodyXml(pkg);
  assert.ok(xml.includes('<w:p><w:r><w:t>Kept.</w:t></w:r><w:ins><w:r><w:drawing/></w:r></w:ins></w:p>'), xml);
  assert.ok(xml.includes('<w:p><w:pPr><w:rPr><w:ins/></w:rPr></w:pPr><w:ins><w:r><w:drawing/></w:r></w:ins></w:p>'), xml);
  assert.deepEqual(pkg.body.getTrackedChanges().map((c) => c.type), ['Added', 'Added']);

  pkg.body.rejectAll();
  assert.equal(pkg.body.inlinePictures.length, 0, 'rejected, the pictures go');
  assert.equal(imageParts(pkg), 0, 'and their images');
  assert.equal(pkg.body.text, 'Kept.');
  const accepted = await make();
  accepted.body.acceptAll();
  assert.equal(accepted.body.inlinePictures.length, 2);
  assert.equal(imageParts(accepted), 2);

  // 'Replace' deletes what it replaces, as insertText('Replace') does
  const replaced = await WordprocessingMLPackage.createPackage();
  replaced.body.insertParagraph('Old text.', 'End');
  replaced.changeTrackingMode = 'TrackAll';
  replaced.body.paragraphs[0].insertInlinePictureFromBase64(PNG, 'Replace');
  assert.ok((await bodyXml(replaced)).includes('<w:del><w:r><w:delText>Old text.</w:delText></w:r></w:del><w:ins><w:r><w:drawing/></w:r></w:ins>'));
});

test('a picture deleted under tracking is a deletion, as Word writes one (CR-043 probe, C05); its author\'s own insertion is taken back', async () => {
  const make = async (shared) => {
    const pkg = await WordprocessingMLPackage.createPackage();
    const picture = pkg.body.insertInlinePictureFromBase64(PNG, 'End');
    if (shared) {
      // the picture between two pieces of text in one run, formatted
      const main = pkg.getMainDocumentPart();
      const xml = await main.getXml();
      const drawing = xml.slice(xml.indexOf('<w:drawing>'), xml.indexOf('</w:drawing>') + '</w:drawing>'.length);
      main.setXml(xml.replace(/<w:p>(<w:pPr>.*?<\/w:pPr>)?<w:r><w:drawing>.*?<\/w:drawing><\/w:r><\/w:p>/s,
        `<w:p><w:r><w:rPr><w:b/></w:rPr><w:t>before</w:t>${drawing}<w:t>after</w:t></w:r></w:p>`));
      await main.getContents();
    }
    pkg.changeTrackingMode = 'TrackAll';
    return { pkg, picture: shared ? pkg.body.inlinePictures[0] : picture };
  };
  const { pkg, picture } = await make(false);
  picture.delete();
  assert.ok((await bodyXml(pkg)).includes('<w:p><w:del><w:r><w:drawing/></w:r></w:del></w:p>'), await bodyXml(pkg));
  assert.deepEqual(pkg.body.getTrackedChanges().map((c) => c.type), ['Deleted']);
  assert.equal(imageParts(pkg), 1, 'a deletion still references its image');
  assert.equal(pkg.body.inlinePictures.length, 0, 'a deleted picture is not listed: the listing is the accepted view');
  assert.throws(() => picture.delete(), /inside a w:del/, 'deleting it again is refused');
  pkg.body.acceptAll();
  assert.equal(pkg.body.inlinePictures.length, 0);
  assert.equal(imageParts(pkg), 0, 'accepted, the image goes (D7)');
  const rejected = await make(false);
  rejected.picture.delete();
  rejected.pkg.body.rejectAll();
  assert.equal(rejected.pkg.body.inlinePictures.length, 1);
  assert.equal(imageParts(rejected.pkg), 1);
  assert.ok(!(await bodyXml(rejected.pkg)).includes('<w:del'));

  // a picture sharing its run: it gets a run of its own, with the run's properties, for the deletion
  const shared = await make(true);
  shared.picture.delete();
  assert.ok((await bodyXml(shared.pkg)).includes('<w:r><w:rPr><w:b/></w:rPr><w:t>before</w:t></w:r><w:del><w:r><w:rPr><w:b/></w:rPr><w:drawing/></w:r></w:del><w:r><w:rPr><w:b/></w:rPr><w:t>after</w:t></w:r>'), await bodyXml(shared.pkg));
  assert.equal(shared.pkg.body.text, 'beforeafter');

  // inserted under tracking by the same author, then deleted: taken back, no revision of it left
  const own = await WordprocessingMLPackage.createPackage();
  own.changeTrackingMode = 'TrackAll';
  own.body.insertInlinePictureFromBase64(PNG, 'End').delete();
  assert.ok(!(await bodyXml(own)).includes('<w:drawing'));
  assert.equal(imageParts(own), 1, 'its image waits for the save');
  const saved = await WordprocessingMLPackage.load(await own.save());
  assert.equal(imageParts(saved), 0, 'and goes then, nothing referencing it');
});

test('a picture removed outright gives up its image on save, unless something references it by then', async () => {
  const pkg = await WordprocessingMLPackage.createPackage();
  pkg.body.insertParagraph('Kept.', 'End');
  const gone = pkg.body.insertInlinePictureFromBase64(PNG, 'End');
  const moved = pkg.body.insertInlinePictureFromBase64(PNG, 'End');
  assert.equal(imageParts(pkg), 2);
  gone.delete();
  // a cut and a paste: the same drawing removed, then put back in another paragraph before the save
  const drawing = moved.element;
  moved.delete();
  const first = pkg.body.paragraphs[0];
  first.p.content.push({ name: { namespaceURI: 'http://schemas.openxmlformats.org/wordprocessingml/2006/main', localPart: 'r' },
    value: { TYPE_NAME: 'org_docx4j_wml.R', content: [drawing] } });
  assert.equal(imageParts(pkg), 2, 'nothing goes before the save');
  const saved = await WordprocessingMLPackage.load(await pkg.save());
  assert.equal(imageParts(saved), 1, 'the deleted picture\'s image went; the pasted one\'s stayed');
  assert.equal((await saved.getBody()).inlinePictures.length, 1);
});



// CR-002 section 48: a picture has a place in the text model, so a deletion over it takes it
const PIC = Symbol('picture');
const W_MAIN = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
/** A package of one paragraph of the given runs - text, or PIC for a picture in a run of its own - then "Next.", loaded back. */
const withPicture = async (...parts) => {
  const pkg = await WordprocessingMLPackage.createPackage();
  const p = pkg.body.insertParagraph('', 'End');
  p.insertInlinePictureFromBase64(PNG, 'End');
  const pictureRun = p.p.content.pop();
  const textRun = (text) => ({ name: { namespaceURI: W_MAIN, localPart: 'r' },
    value: { TYPE_NAME: 'org_docx4j_wml.R', content: [{ name: { namespaceURI: W_MAIN, localPart: 't' }, value: { TYPE_NAME: 'org_docx4j_wml.Text', value: text } }] } });
  p.p.content.push(...parts.map((part) => part === PIC ? pictureRun : textRun(part)));
  pkg.body.insertParagraph('Next.', 'End');
  const back = await WordprocessingMLPackage.load(await pkg.save());
  await back.getBody();
  back.author = { name: 'Ada' };
  return back;
};
const tracking = (pkg) => { pkg.changeTrackingMode = 'TrackAll'; return pkg; };

test('a paragraph deleted under tracking takes its pictures with its text, and accepting does not leave them in the next', async () => {
  const pkg = tracking(await withPicture('a', PIC, 'b'));
  pkg.body.paragraphs[0].delete();
  assert.ok((await bodyXml(pkg)).includes('<w:p><w:pPr><w:rPr><w:del/></w:rPr></w:pPr><w:del><w:r><w:delText>a</w:delText></w:r><w:r><w:drawing/></w:r><w:r><w:delText>b</w:delText></w:r></w:del></w:p>'), await bodyXml(pkg));
  assert.equal(pkg.body.getTrackedChanges().length, 1, 'one change: the text, the picture and the mark');
  pkg.body.acceptAll();
  assert.deepEqual(pkg.body.paragraphs.map((p) => p.text), ['Next.']);
  assert.equal(pkg.body.inlinePictures.length, 0, 'before, the picture stood in "Next." once accepted');
  assert.equal(imageParts(pkg), 0, 'and its image goes with it (section 46)');
  const rejected = tracking(await withPicture('a', PIC, 'b'));
  rejected.body.paragraphs[0].delete();
  rejected.body.rejectAll();
  assert.deepEqual(rejected.body.paragraphs.map((p) => [p.text, p.inlinePictures.length]), [['ab', 1], ['Next.', 0]]);

  // a paragraph holding a picture and no text, which has no text to delete
  const only = tracking(await withPicture(PIC));
  only.body.paragraphs[0].delete();
  assert.ok((await bodyXml(only)).includes('<w:p><w:pPr><w:rPr><w:del/></w:rPr></w:pPr><w:del><w:r><w:drawing/></w:r></w:del></w:p>'), await bodyXml(only));
  only.body.acceptAll();
  assert.equal(only.body.inlinePictures.length, 0);

  // its author's own inserted picture is taken back, and its image goes on save
  const own = tracking(await withPicture('a'));
  own.body.paragraphs[0].insertInlinePictureFromBase64(PNG, 'End');
  own.body.paragraphs[0].delete();
  assert.ok(!(await bodyXml(own)).includes('<w:drawing'));
  assert.equal(imageParts(await WordprocessingMLPackage.load(await own.save())), 1, 'the first picture\'s image only');

  // a deleted row's cells: their pictures are in the w:del too
  const table = await withPicture('a');
  const tbl = table.body.insertTable(1, 1, 'End', [['cell']]);
  tbl.rows[0].cells[0].body.paragraphs[0].insertInlinePictureFromBase64(PNG, 'End');
  tracking(table);
  tbl.deleteRows(0);
  assert.ok((await bodyXml(table)).includes('<w:del><w:r><w:delText>cell</w:delText></w:r><w:r><w:drawing/></w:r></w:del>'), await bodyXml(table));
});

test('a range over a paragraph\'s whole content takes its pictures; a span of text takes those strictly inside it', async () => {
  for (const parts of [['a', PIC, 'b'], [PIC, 'ab'], ['ab', PIC], [PIC]]) {
    const pkg = await withPicture(...parts);
    pkg.body.paragraphs[0].getRange('Content').delete();
    assert.equal(pkg.body.inlinePictures.length, 0, `untracked, ${parts.length} parts`);
    assert.equal(pkg.body.paragraphs[0].text, '');
    // the 'Whole' range holds the mark too, so the paragraph goes, its content and pictures with it (CR-014 phase 2, check 52 case 14)
    const whole = await withPicture(...parts);
    const count = whole.body.paragraphs.length;
    whole.body.paragraphs[0].getRange('Whole').delete();
    assert.deepEqual([whole.body.inlinePictures.length, whole.body.paragraphs.length], [0, count - 1], `untracked, the whole paragraph, ${parts.length} parts`);
    assert.equal(imageParts(await WordprocessingMLPackage.load(await pkg.save())), 0, 'its image goes on save');
    const tracked = tracking(await withPicture(...parts));
    tracked.body.paragraphs[0].getRange('Content').delete();
    tracked.body.acceptAll();
    assert.equal(tracked.body.inlinePictures.length, 0, `tracked, ${parts.length} parts`);
  }
  // replacing the whole content, as insertText('Replace') does on a paragraph: the insertion first, as Word writes it
  // (CR-002 section 63, D3; check 63 cases 45 and 52), as a range's Replace did already
  const replaced = tracking(await withPicture('a', PIC));
  replaced.body.paragraphs[0].insertText('New', 'Replace');
  assert.ok((await bodyXml(replaced)).includes('<w:ins><w:r><w:t>New</w:t></w:r></w:ins><w:del><w:r><w:delText>a</w:delText></w:r><w:r><w:drawing/></w:r></w:del>'), await bodyXml(replaced));

  // a search hit holds the pictures strictly inside it, not one beside it
  for (const tracked of [false, true]) {
    const pkg = await withPicture('ab', PIC, 'cd');
    if (tracked) tracking(pkg);
    const p = pkg.body.paragraphs[0];
    p.search('ab')[0].insertText('x', 'Replace');
    p.search('cd')[0].delete();
    if (tracked) pkg.body.acceptAll();
    assert.deepEqual([p.text, p.inlinePictures.length], ['x', 1], `tracked: ${tracked}; the picture beside both hits stays`);
    const inside = await withPicture('ab', PIC, 'cd');
    if (tracked) tracking(inside);
    // Office JS's plain search doesn't match across a picture; Word's ^g does (check 48; CR-012 phase 4)
    assert.equal(inside.body.paragraphs[0].search('bc').length, 0);
    inside.body.paragraphs[0].search('b^gc')[0].delete();
    if (tracked) inside.body.acceptAll();
    assert.deepEqual([inside.body.paragraphs[0].text, inside.body.inlinePictures.length], ['ad', 0], `tracked: ${tracked}; the picture inside the hit goes`);
  }
  // content removed outright gives up its pictures' images on save, as a picture deleted outright does (section 47)
  for (const remove of [(pkg) => pkg.body.paragraphs[0].delete(), (pkg) => pkg.body.clear(), (pkg) => { pkg.body.paragraphs[0].text = 'plain'; }]) {
    const pkg = await withPicture('a', PIC);
    remove(pkg);
    assert.equal(imageParts(await WordprocessingMLPackage.load(await pkg.save())), 0, String(remove));
  }
});


// CR-002 section 49: every story
const STORY_PART = /\/word\/(document|header\d*|footer\d*|footnotes|endnotes|comments)\.xml$/;
const REVISION = /<(w|m):(ins|del|moveFrom|moveTo|rPrChange|pPrChange|sectPrChange|tblPrChange|trPrChange|tcPrChange|tblGridChange|tblPrExChange|cellIns|cellDel|cellMerge|numberingChange|customXmlInsRangeStart|customXmlDelRangeStart|moveFromRangeStart|moveToRangeStart)\b/g;
/** The revision elements left in each story part, by part. */
const revisionsLeft = async (pkg) => {
  const out = {};
  for (const part of pkg.parts.values()) {
    if (!STORY_PART.test(part.partName.name)) continue;
    const n = [...(await part.getXml()).matchAll(REVISION)].length;
    if (n > 0) out[part.partName.name] = n;
  }
  return out;
};
/** Each story's paragraphs' text, a text box's paragraphs apart from the one holding the box; headers and footers pooled, sorted. */
const storyTexts = async (pkg) => {
  const out = {};
  for (const part of pkg.parts.values()) {
    if (!STORY_PART.test(part.partName.name)) continue;
    const paragraphs = [];
    const visit = (o, into) => {
      if (typeof o !== 'object' || o === null) return;
      if (Array.isArray(o)) { for (const item of o) visit(item, into); return; }
      if (o.TYPE_NAME === 'org_docx4j_wml.P') { const own = []; paragraphs.push(own); for (const key in o) if (key !== 'PARENT') visit(o[key], own); return; }
      if (o.name?.localPart === 't' && o.value?.TYPE_NAME === 'org_docx4j_wml.Text') { into?.push(o.value.value ?? ''); return; }
      for (const key in o) if (key !== 'PARENT') visit(o[key], into);
    };
    visit(await part.getContents(), undefined);
    const key = part.partName.name.replace(/\d+\.xml$/, '.xml');
    out[key] = [...(out[key] ?? []), ...paragraphs.map((own) => own.join('')).filter((text) => text !== '')];
  }
  for (const key of Object.keys(out)) if (/header|footer/.test(key)) out[key].sort();
  return out;
};

test('acceptAllRevisions and rejectAllRevisions resolve every story, as Word\'s Accept All and Reject All did (CR-043 probe)', async () => {
  for (const [what, saved] of [['acceptAllRevisions', 'cr043-accept-all.docx'], ['rejectAllRevisions', 'cr043-reject-all.docx']]) {
    const pkg = await WordprocessingMLPackage.load(await fixture('revisions/cr043/cr043-tracked.docx'));
    assert.ok(await pkg[what]() > 0);
    assert.equal(pkg.getMainDocumentPart().commentsPart.isUnmarshalled, false, 'the comments, which hold no revision, are not read');
    const back = await WordprocessingMLPackage.load(await pkg.save());
    const word = await WordprocessingMLPackage.load(await fixture(`revisions/cr043/${saved}`));
    assert.deepEqual(await revisionsLeft(word), {}, `${what}: Word's save has none`);
    assert.deepEqual(await revisionsLeft(back), {}, `${what}: none left in any story`);
    assert.deepEqual(await storyTexts(back), await storyTexts(word), `${what}: every story's text, the text box's (C22) and the endnotes' (C12b, C21) among them, is Word's`);
  }
  // Body.acceptAll resolves its own story, as Office JS's body does: the text box's, the endnotes' and
  // the headers' and footers' changes are left to their stories
  const body = await WordprocessingMLPackage.load(await fixture('revisions/cr043/cr043-tracked.docx'));
  (await body.getBody()).acceptAll();
  const left = await revisionsLeft(await WordprocessingMLPackage.load(await body.save()));
  assert.deepEqual(Object.keys(left).sort(), ['/word/document.xml', '/word/endnotes.xml', '/word/footer5.xml', '/word/header5.xml']);
  // twice over: the text box is in the kept mc:AlternateContent's Choice and in its Fallback (CR-010 phase 4)
  assert.equal(left['/word/document.xml'], 4, 'the text box\'s insertion and deletion (C22), in each branch');
});


// CR-002 section 50: what a removed note or comment held goes on with it
test('a note removed with its reference takes its picture\'s image and the comment anchored in it; a removed comment its picture\'s', async () => {
  const made = await WordprocessingMLPackage.createPackage();
  made.body.insertInlinePictureFromBase64(PNG, 'End');
  const madeXml = await made.getMainDocumentPart().getXml();
  const drawing = madeXml.slice(madeXml.indexOf('<w:drawing>'), madeXml.indexOf('</w:drawing>') + '</w:drawing>'.length).replace(/r:embed="[^"]*"/, 'r:embed="rIdImage"');
  const NS = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"'
    + ' xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture"';
  const REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
  const RELS = 'application/vnd.openxmlformats-package.relationships+xml';
  const WML = 'application/vnd.openxmlformats-officedocument.wordprocessingml';
  const part = (name, type, xml) => `<pkg:part pkg:name="${name}" pkg:contentType="${type}"><pkg:xmlData>${xml}</pkg:xmlData></pkg:part>`;
  const rels = (...r) => `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${r.map(([id, type, target]) => `<Relationship Id="${id}" Type="${REL}/${type}" Target="${target}"/>`).join('')}</Relationships>`;
  const flat = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><pkg:package xmlns:pkg="http://schemas.microsoft.com/office/2006/xmlPackage">'
    + part('/_rels/.rels', RELS, rels(['rId1', 'officeDocument', 'word/document.xml']))
    + part('/word/_rels/document.xml.rels', RELS, rels(['rId1', 'footnotes', 'footnotes.xml'], ['rId2', 'comments', 'comments.xml']))
    + part('/word/document.xml', `${WML}.document.main+xml`, `<w:document ${NS}><w:body><w:p><w:r><w:t>One</w:t></w:r>`
      + '<w:del w:id="90" w:author="Author A" w:date="2026-10-16T00:00:00Z"><w:r><w:footnoteReference w:id="1"/></w:r></w:del></w:p></w:body></w:document>')
    + part('/word/footnotes.xml', `${WML}.footnotes+xml`, `<w:footnotes ${NS}>`
      + '<w:footnote w:type="separator" w:id="-1"><w:p><w:r><w:separator/></w:r></w:p></w:footnote><w:footnote w:type="continuationSeparator" w:id="0"><w:p><w:r><w:continuationSeparator/></w:r></w:p></w:footnote>'
      + `<w:footnote w:id="1"><w:p><w:commentRangeStart w:id="5"/><w:r><w:t>A note</w:t></w:r><w:commentRangeEnd w:id="5"/><w:r><w:commentReference w:id="5"/></w:r><w:r>${drawing}</w:r></w:p></w:footnote></w:footnotes>`)
    + part('/word/_rels/footnotes.xml.rels', RELS, rels(['rIdImage', 'image', 'media/image1.png']))
    + part('/word/comments.xml', `${WML}.comments+xml`, `<w:comments ${NS}><w:comment w:id="5" w:author="Author B"><w:p><w:r><w:t>On the note.</w:t></w:r></w:p></w:comment></w:comments>`)
    + `<pkg:part pkg:name="/word/media/image1.png" pkg:contentType="image/png" pkg:compression="store"><pkg:binaryData>${PNG}</pkg:binaryData></pkg:part>`
    + '</pkg:package>';
  // null when the comments part has gone, as it does with the last comment a resolution takes (section 54)
  const comments = async (pkg) => {
    const part = pkg.getMainDocumentPart().commentsPart;
    return part ? [...(await part.getXml()).matchAll(/<w:comment\b[^>]*w:id="(\d+)"/g)].map((m) => Number(m[1])) : null;
  };
  const accepted = await WordprocessingMLPackage.load(flat);
  assert.equal(imageParts(accepted), 1);
  (await accepted.getBody()).acceptAll();
  const back = await WordprocessingMLPackage.load(await accepted.save());
  assert.ok(!/<w:footnote w:id="1"/.test(await back.getMainDocumentPart().footnotesPart.getXml()), 'the note went with its reference (section 44)');
  assert.equal(imageParts(back), 0, 'and its picture\'s image with it; before, the image stayed, related from the notes part');
  assert.equal(back.getMainDocumentPart().footnotesPart.relationshipsPart?.relationships.relationship?.length ?? 0, 0);
  assert.equal(await comments(back), null, 'the comment anchored in the note went too, the last, and its part with it');
  const rejected = await WordprocessingMLPackage.load(flat);
  (await rejected.getBody()).rejectAll();
  const kept = await WordprocessingMLPackage.load(await rejected.save());
  assert.equal(imageParts(kept), 1, 'rejected, the note and all it holds stay');
  assert.deepEqual(await comments(kept), [5]);

  // a comment holding a picture, deleted, and one whose text went with a rejected insertion (check 32's rule)
  const deleted = await WordprocessingMLPackage.createPackage();
  const comment = await deleted.body.insertParagraph('Commented.', 'End').insertComment('See the picture:');
  comment.commentBody.insertInlinePictureFromBase64(PNG, 'End');
  assert.equal(imageParts(deleted), 1);
  await comment.delete();
  assert.equal(imageParts(await WordprocessingMLPackage.load(await deleted.save())), 0, 'the deleted comment\'s picture\'s image goes on save');
  const inserted = await tracked(['Kept.']);
  const p = inserted.body.paragraphs[0];
  p.insertText(' Inserted', 'End');
  (await p.search('Inserted')[0].insertComment('On inserted text')).commentBody.insertInlinePictureFromBase64(PNG, 'End');
  inserted.body.rejectAll();
  const gone = await WordprocessingMLPackage.load(await inserted.save());
  assert.deepEqual([(await gone.getBody()).text, await comments(gone), imageParts(gone)], ['Kept.', null, 0]);
});


// CR-002 section 51: revisions inside equations. docx4j's tracked-changes-equations.docx (its
// docx4j-core-tests resources, 992c8d572) and Word's Accept All and Reject All saves of it from its CR-043
// probe (revisions/cr043/, 5e895232f; Word 16.0.20326, 2026-10-16).
/** Each equation as its structures and its text, `m sSup(e(s)sup(-1)).`: adjacent runs' text joined, properties left out, as Word's save merges runs. */
const equationsOf = async (pkg) => [...(await pkg.getMainDocumentPart().getXml()).matchAll(/<m:oMath>(.*?)<\/m:oMath>/gs)].map(([, inner]) => {
  const bare = inner.replace(/<(m:\w+Pr|w:rPr)\b[^>]*\/>|<(m:\w+Pr|w:rPr)\b[^>]*>.*?<\/\2>/gs, '');
  let out = '';
  for (const m of bare.matchAll(/<m:t(?: [^>]*)?>([^<]*)<\/m:t>|<(\/?)m:(\w+)[^>]*?(\/?)>/g)) {
    if (m[1] !== undefined) out += m[1];
    else if (m[3] !== 'r' && m[3] !== 't') out += m[2] ? ')' : m[4] ? `${m[3]}()` : `${m[3]}(`;
  }
  return out;
});
const controlsOf = async (pkg) => [...(await pkg.getMainDocumentPart().getXml()).matchAll(/<m:ctrlPr>(.*?)<\/m:ctrlPr>/gs)].map((m) => m[1]);

test('revisions inside equations are listed and resolved as Word resolved them: in a run, and a structure whole', async () => {
  const load = async (name) => WordprocessingMLPackage.load(await fixture(`revisions/cr043/${name}`));
  const tracked = await load('tracked-changes-equations.docx');
  const changes = (await tracked.getBody()).getTrackedChanges();
  assert.equal(changes.length, 12, 'before, none: 39 revision elements were left whatever was resolved');
  assert.deepEqual(changes.slice(0, 2).map((c) => [c.type, c.text]), [['Deleted', '\\,s^{-1}.'], ['Added', '\u2009s-1.']]);
  for (const [what, saved] of [['acceptAll', 'equations-accept-all.docx'], ['rejectAll', 'equations-reject-all.docx']]) {
    const word = await load(saved);
    const pkg = await load('tracked-changes-equations.docx');
    assert.equal((await pkg.getBody())[what](), 12);
    const back = await WordprocessingMLPackage.load(await pkg.save());
    assert.deepEqual(await revisionsLeft(back), {}, what);
    assert.deepEqual(await equationsOf(back), await equationsOf(word), `${what}: each equation's structures and text are Word's`);
    assert.deepEqual(await controlsOf(back), await controlsOf(word), `${what}: a kept structure's m:ctrlPr has the run properties its marker recorded`);
    // one change at a time, listed again after each, as Word's Review tab resolves them
    const single = await load('tracked-changes-equations.docx');
    const body = await single.getBody();
    for (let left = body.getTrackedChanges(); left.length > 0; left = body.getTrackedChanges()) left[0][what === 'acceptAll' ? 'accept' : 'reject']();
    assert.deepEqual(await equationsOf(single), await equationsOf(word), `${what}, one at a time`);
  }
  assert.deepEqual((await equationsOf(await load('equations-accept-all.docx')))[0], 'm\u2009sSup(e(s)sup(-1)).');
  assert.deepEqual((await equationsOf(await load('equations-reject-all.docx')))[0], 'm\\,s^{-1}.', 'Word\'s Reject All took the inserted m:sSup away whole');

  // an argument's own m:ctrlPr (an m:e's) marks no structure: its marker goes either way (docx4j's U16, handwritten)
  const W = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math"';
  const argument = '<w:p><w:r><w:t xml:space="preserve">Before </w:t></w:r><m:oMath><m:sSup><m:e><m:r><m:t>x</m:t></m:r><m:ctrlPr><w:ins w:id="7" w:author="Author A" w:date="2026-10-16T00:00:00Z"><w:rPr><w:i/></w:rPr></w:ins></m:ctrlPr></m:e><m:sup><m:r><m:t>2</m:t></m:r></m:sup></m:sSup></m:oMath><w:r><w:t xml:space="preserve"> after</w:t></w:r></w:p>';
  for (const what of ['acceptAll', 'rejectAll']) {
    const pkg = await WordprocessingMLPackage.createPackage();
    pkg.getMainDocumentPart().setXml(`<w:document ${W}><w:body>${argument}</w:body></w:document>`);
    const [change] = (await pkg.getBody()).getTrackedChanges();
    // the equation's text is the paragraph's since CR-012 phase 4, Word's drawing of it (check 48 case 17)
    // a structure as Word's text writes it: `,`, its arguments a `-` apart, `.` (check 51 case 12)
    assert.equal(pkg.body.paragraphs[0].text, 'Before ,\u{1D465}-2. after');
    assert.deepEqual([change.getRange().start, change.getRange().end], [7, 13], 'the equation the change is in');
    assert.equal(pkg.body[what](), 1);
    assert.deepEqual(await equationsOf(pkg), ['sSup(e(x)sup(2))'], `${what}: the structure stays`);
    assert.deepEqual(await controlsOf(pkg), ['<w:rPr><w:i/></w:rPr>'], what);
  }
});


test('an inserted table groups with the rows and the inserted text touching it, as Office JS lists them (check 31)', async () => {
  const row = (text) => `<w:tr><w:tc><w:tcPr><w:tcW w:w="4000" w:type="dxa"/></w:tcPr><w:p><w:r><w:t>${text}</w:t></w:r></w:p></w:tc></w:tr>`;
  const table = (...rows) => `<w:tbl><w:tblPr><w:tblW w:w="0" w:type="auto"/></w:tblPr><w:tblGrid><w:gridCol w:w="4000"/></w:tblGrid>${rows.join('')}</w:tbl>`;
  const texts = (pkg) => pkg.body.getTrackedChanges().map((c) => [c.author, c.text]);
  // table-between: a paragraph, three rows and a paragraph, one change ("before the table\rrow one\r\nrow two\r\nrow three\r\n(end of insertion)")
  const between = await tracked(['Kept.']);
  await between.body.insertXml('<w:p><w:r><w:t>before the table</w:t></w:r></w:p>' + table(row('row one'), row('row two'), row('row three')) + '<w:p><w:r><w:t>(end of insertion)</w:t></w:r></w:p>', 'End');
  assert.deepEqual(texts(between), [['Ada', 'before the table\rrow one\r\nrow two\r\nrow three\r\n(end of insertion)\r']]);
  assert.equal(between.body.rejectAll(), 1);
  assert.deepEqual(between.body.paragraphs.map((p) => p.text), ['Kept.']);
  assert.equal(between.body.tables.length, 0);
  // table-alone: one change of three rows
  const alone = await tracked(['Kept.']);
  await alone.body.insertXml(table(row('row one'), row('row two'), row('row three')), 'End');
  assert.deepEqual(texts(alone), [['Ada', 'row one\r\nrow two\r\nrow three\r\n']]);
  // rows-then-text: a row added at the end and a paragraph after the table, one; rows apart, two
  const then = await tracked(['Kept.']);
  then.changeTrackingMode = 'Off';
  await then.body.insertXml(table(row('row one'), row('row two'), row('row three')), 'End');
  then.changeTrackingMode = 'TrackAll';
  const t = then.body.tables[0];
  t.addRows('End', 1, [['new last']]);
  then.body.insertParagraph('typed after the table', 'End');
  assert.deepEqual(texts(then), [['Ada', 'new last\r\ntyped after the table\r']]);
  const apart = await tracked(['Kept.']);
  apart.changeTrackingMode = 'Off';
  await apart.body.insertXml(table(row('row one'), row('row two'), row('row three')), 'End');
  apart.changeTrackingMode = 'TrackAll';
  apart.body.tables[0].rows[0].insertRows('After', 1, [['new after first']]);
  apart.body.tables[0].rows[3].insertRows('After', 1, [['new after third']]);
  assert.deepEqual(texts(apart), [['Ada', 'new after first\r\n'], ['Ada', 'new after third\r\n']]);
  // another author's row between keeps the halves apart; the engine lists it, where Office JS left it out (known issue 7)
  const two = await untracked(['Kept.']);
  const A = (id) => `w:id="${id}" w:author="Author A" w:date="2026-10-01T11:00:00Z"`;
  const B = (id) => `w:id="${id}" w:author="Author B" w:date="2026-10-01T11:00:00Z"`;
  const insRow = (who, ids, text) => `<w:tr><w:trPr><w:ins ${who(ids[0])}/></w:trPr><w:tc><w:tcPr><w:tcW w:w="4000" w:type="dxa"/></w:tcPr><w:p><w:pPr><w:rPr><w:ins ${who(ids[1])}/></w:rPr></w:pPr><w:ins ${who(ids[2])}><w:r><w:t>${text}</w:t></w:r></w:ins></w:p></w:tc></w:tr>`;
  await two.body.insertXml(table(insRow(A, [1, 2, 3], 'row one'), insRow(B, [4, 5, 6], 'row two'), insRow(A, [7, 8, 9], 'row three')), 'End');
  assert.deepEqual(texts(two), [['Author A', 'row one\r\n'], ['Author B', 'row two\r\n'], ['Author A', 'row three\r\n']]);
  // a table's own property records stay a change of their own (section 35)
  const props = await untracked(['Kept.']);
  await props.body.insertXml(table(row('a')).replace('<w:tblPr>', '<w:tblPr><w:tblPrChange w:id="1" w:author="Author A" w:date="2026-10-01T11:00:00Z"><w:tblPr><w:tblW w:w="0" w:type="auto"/><w:jc w:val="center"/></w:tblPr></w:tblPrChange>'), 'End');
  assert.deepEqual(props.body.getTrackedChanges().map((c) => c.target.kind), ['tableProperties']);
});

test('text inserted before a range on a link goes into the link, as Office JS puts it (check 32, case B)', async () => {
  const make = async () => {
    const pkg = await WordprocessingMLPackage.createPackage();
    pkg.author = { name: 'Author B' };
    const p = pkg.body.insertParagraph('Read the lease today.', 'End');
    p.search('lease')[0].hyperlink = 'https://example.com/lease';
    pkg.changeTrackingMode = 'TrackAll';
    return pkg;
  };
  // the three insertions of check 32's B-api, each a w:ins inside the w:hyperlink: "x" after "le",
  // "y" after the link's text, "z" before it
  const pkg = await make();
  const p = pkg.body.paragraphs[0];
  p.search('le')[0].insertText('x', 'After');
  p.search('lexase')[0].insertText('y', 'After');
  p.search('lexase')[0].insertText('z', 'Before');
  assert.match(await xmlOf(pkg), /<w:t xml:space="preserve">Read the <\/w:t><\/w:r><w:hyperlink [^>]*><w:ins [^>]*><w:r><w:rPr><w:rStyle w:val="Hyperlink"\/><\/w:rPr><w:t>z<\/w:t><\/w:r><\/w:ins><w:r><w:rPr><w:rStyle w:val="Hyperlink"\/><\/w:rPr><w:t>le<\/w:t><\/w:r><w:ins [^>]*><w:r><w:rPr><w:rStyle w:val="Hyperlink"\/><\/w:rPr><w:t>x<\/w:t><\/w:r><\/w:ins><w:r><w:rPr><w:rStyle w:val="Hyperlink"\/><\/w:rPr><w:t>ase<\/w:t><\/w:r><w:ins [^>]*><w:r><w:rPr><w:rStyle w:val="Hyperlink"\/><\/w:rPr><w:t>y<\/w:t><\/w:r><\/w:ins><\/w:hyperlink><w:r><w:t xml:space="preserve"> today\.<\/w:t>/);
  assert.deepEqual(pkg.body.getTrackedChanges().map((c) => c.text), ['z', 'x', 'y'], 'three changes, the plain text between keeping them apart');
  assert.equal(p.text, 'Read the zlexasey today.');
  // and untracked the same: 'Before' joins the run the range starts in, 'After' the one it ends in
  const plain = await make();
  plain.changeTrackingMode = 'Off';
  const q = plain.body.paragraphs[0];
  q.search('lease')[0].insertText('z', 'Before');
  q.search('lease')[0].insertText('y', 'After');
  assert.match(await xmlOf(plain), /<w:hyperlink [^>]*><w:r><w:rPr><w:rStyle w:val="Hyperlink"\/><\/w:rPr><w:t>zleasey<\/w:t><\/w:r><\/w:hyperlink>/);
  // a range ending where the link starts puts text after it outside the link, as before
  const outside = await make();
  outside.body.paragraphs[0].search('the ')[0].insertText('w', 'After');
  assert.match(await xmlOf(outside), /<w:ins [^>]*><w:r><w:t>w<\/w:t><\/w:r><\/w:ins><w:hyperlink /);
});

test('a view whose change is already resolved does nothing, whichever verb resolved it (CR-002 section 53)', async () => {
  const tree = (pkg) => JSON.stringify(pkg.getMainDocumentPart().contents, (k, v) => (k === 'PARENT' ? undefined : v));
  const kindOf = (c) => (c.target.kind === 'group' ? c.target.pieces.map(kindOf).join('+') : c.target.kind);
  // check 20's 06 holds a deletion inside moved text, which accepting the move carries out of it
  const files = ['check20/01-type-inside-a.docx', 'check20/06-delete-part-a.docx', 'check22/22-deleted.docx', 'check29/29a-heading-end-tracked.docx',
    'check34/34b-tracked.docx', 'cr043/cr043-tracked.docx', 'cr043/tracked-changes-equations.docx'];
  const seen = new Set();
  for (const file of files) {
    const bytes = await fixture(`revisions/${file}`);
    const count = (await (await WordprocessingMLPackage.load(bytes)).getBody()).getTrackedChanges().length;
    for (let i = 0; i < count; i++) {
      for (const [first, then] of [['accept', 'accept'], ['accept', 'reject'], ['reject', 'reject'], ['reject', 'accept']]) {
        const pkg = await WordprocessingMLPackage.load(bytes);
        const change = (await pkg.getBody()).getTrackedChanges()[i];
        for (const kind of kindOf(change).split('+')) seen.add(kind);
        assert.equal(change[first](), true, `${file} #${i} (${kindOf(change)}): ${first} acts`);
        const resolved = tree(pkg);
        assert.equal(change[then](), false, `${file} #${i} (${kindOf(change)}): ${then} after ${first} says so`);
        assert.equal(tree(pkg), resolved, `${file} #${i} (${kindOf(change)}): ${then} after ${first}`);
      }
    }
    // the views listed before an "all" verb, called after it
    for (const all of ['acceptAll', 'rejectAll']) {
      const pkg = await WordprocessingMLPackage.load(bytes);
      const body = await pkg.getBody();
      const listed = body.getTrackedChanges();
      body[all]();
      const resolved = tree(pkg);
      for (const change of listed) assert.deepEqual([change.accept(), change.reject()], [false, false], `${file}: a view listed before ${all}`);
      assert.equal(tree(pkg), resolved, `${file}: the views listed before ${all}`);
    }
  }
  for (const kind of ['mark', 'runProperties', 'paragraphProperties', 'markProperties', 'sectionProperties', 'row', 'holder', 'field', 'mathStructure']) {
    assert.ok(seen.has(kind), `a ${kind} view was tried`);
  }

  // a cell, which no fixture lists: an inserted cell accepted, then rejected, stays; a deleted one
  // rejected, then accepted, too (before, the second call took it away)
  const W3000 = '<w:tcW w:w="3000" w:type="dxa"/>';
  const tc = (text, tcPr) => `<w:tc><w:tcPr>${tcPr}</w:tcPr><w:p><w:r><w:t>${text}</w:t></w:r></w:p></w:tc>`;
  for (const [marker, keep, take] of [['cellIns', 'accept', 'reject'], ['cellDel', 'reject', 'accept']]) {
    const pkg = await WordprocessingMLPackage.createPackage();
    pkg.getMainDocumentPart().setXml(`<w:document xmlns:w="${W}"><w:body><w:tbl><w:tblPr><w:tblW w:w="0" w:type="auto"/></w:tblPr>`
      + '<w:tblGrid><w:gridCol w:w="3000"/><w:gridCol w:w="3000"/><w:gridCol w:w="3000"/></w:tblGrid>'
      + `<w:tr>${tc('a1', W3000)}${tc('b1', W3000)}${tc('c1', `${W3000}<w:${marker} w:id="1" w:author="Author A" w:date="2026-10-20T00:00:00Z"/>`)}</w:tr></w:tbl>`
      + '<w:p/><w:sectPr/></w:body></w:document>');
    const [change] = (await pkg.getBody()).getTrackedChanges();
    assert.equal(change.target.kind, 'cell');
    assert.deepEqual([change[keep](), change[take]()], [true, false], marker);
    assert.equal((await tablesAndSection(pkg)).tables[0].match(/<w:tc>/g).length, 3, `${marker}: ${take} after ${keep}`);
  }

  // one listing resolved last first, as Body.acceptAll and the editor's resolvePreservedOnTree do:
  // each view's record is still in place at its turn, so every change is resolved
  for (const file of ['check22/22-deleted.docx', 'check29/29a-heading-end-tracked.docx', 'cr043/tracked-changes-equations.docx']) {
    for (const what of ['accept', 'reject']) {
      const pkg = await WordprocessingMLPackage.load(await fixture(`revisions/${file}`));
      const changes = (await pkg.getBody()).getTrackedChanges();
      for (let i = changes.length - 1; i >= 0; i--) assert.equal(changes[i][what](), true, `${file} #${i}: ${what}, last first`);
      assert.equal(pkg.body.getTrackedChanges().length, 0, `${file}: ${what}, last first`);
    }
  }

  // and first to last, across a join: accepting the deleted mark takes the next paragraph's content
  // into this one, and the insertion listed in it is still found there (before, its view acted on the
  // joined paragraph's own list, out of the document, and the w:ins stayed)
  const joined = await WordprocessingMLPackage.createPackage();
  const A = 'w:author="Author A" w:date="2026-10-20T00:00:00Z"';
  joined.getMainDocumentPart().setXml(`<w:document xmlns:w="${W}"><w:body>`
    + `<w:p><w:pPr><w:rPr><w:del w:id="1" ${A}/></w:rPr></w:pPr><w:r><w:t>One</w:t></w:r></w:p>`
    + `<w:p><w:r><w:t xml:space="preserve">Two </w:t></w:r><w:ins w:id="2" ${A}><w:r><w:t>added</w:t></w:r></w:ins></w:p>`
    + '<w:p><w:r><w:t>Three</w:t></w:r></w:p><w:sectPr/></w:body></w:document>');
  const forward = (await joined.getBody()).getTrackedChanges();
  assert.deepEqual(forward.map((c) => c.target.kind), ['mark', 'run']);
  assert.deepEqual(forward.map((c) => c.accept()), [true, true]);
  assert.deepEqual(joined.body.paragraphs.map((p) => p.text), ['OneTwo added', 'Three']);
  assert.equal(joined.body.getTrackedChanges().length, 0);
  assert.doesNotMatch(await joined.getMainDocumentPart().getXml(), /<w:ins /);
});


// --- CR-011: every story listed in docx4j's order, and filters on the listing and the resolve-all verbs ---

/** Three paragraphs, each with an insertion by its own author at its own date (withTracking writes w16du:dateUtc). */
const DATES = [1, 2, 3].map((day) => new Date(Date.UTC(2026, 9, day, 12, 0, 0)));
async function threeAuthors() {
  const pkg = await WordprocessingMLPackage.createPackage();
  for (const text of ['One', 'Two', 'Three']) pkg.body.insertParagraph(text, 'End');
  for (const [i, name] of ['Author A', 'Author B', 'Author C'].entries()) {
    await pkg.withTracking({ author: { name }, date: DATES[i] }, () => pkg.body.paragraphs[i].getRange('End').insertText(` by ${name.slice(-1)}`, 'End'));
  }
  return pkg;
}
const authorsOf = (changes) => changes.map((c) => c.author);

test('CR-011: a filter by date takes [from, to), a Date or an ISO string, and a change with no date matches no range', async () => {
  const pkg = await threeAuthors();
  assert.deepEqual(authorsOf(await pkg.getAllTrackedChanges()), ['Author A', 'Author B', 'Author C']);
  assert.deepEqual(authorsOf(await pkg.getAllTrackedChanges({ from: DATES[1] })), ['Author B', 'Author C'], 'from is inclusive');
  assert.deepEqual(authorsOf(await pkg.getAllTrackedChanges({ to: DATES[1] })), ['Author A'], 'to is exclusive');
  assert.deepEqual(authorsOf(await pkg.getAllTrackedChanges({ from: '2026-10-02T00:00:00Z', to: DATES[2] })), ['Author B'], 'a string, as JSON carries it');
  assert.equal(await pkg.acceptAllRevisions({ from: DATES[1], to: DATES[2] }), 1);
  assert.deepEqual(authorsOf(await pkg.getAllTrackedChanges()), ['Author A', 'Author C']);
  assert.deepEqual(pkg.body.paragraphs.map((p) => p.text), ['One by A', 'Two by B', 'Three by C']);

  const undated = await WordprocessingMLPackage.createPackage();
  undated.getMainDocumentPart().setXml(`<w:document xmlns:w="${W}"><w:body><w:p><w:ins w:id="1" w:author="X"><w:r><w:t>new</w:t></w:r></w:ins></w:p><w:sectPr/></w:body></w:document>`);
  await undated.getMainDocumentPart().getContents();
  assert.equal((await undated.getAllTrackedChanges()).length, 1);
  assert.equal((await undated.getAllTrackedChanges({ from: new Date(0) })).length, 0, 'no date, no match for a range');
  assert.equal((await undated.getAllTrackedChanges({ authors: ['X'] })).length, 1);
});

test('CR-011: a filter as a function over each piece, and types in Office JS\'s spelling or docx4j\'s', async () => {
  const pkg = await threeAuthors();
  assert.equal(await pkg.rejectAllRevisions((change) => change.author === 'Author B'), 1);
  assert.deepEqual(pkg.body.paragraphs.map((p) => p.text), ['One by A', 'Two', 'Three by C']);
  assert.deepEqual(authorsOf(await pkg.getAllTrackedChanges({ types: ['Added'] })), ['Author A', 'Author C']);
  assert.deepEqual(authorsOf(await pkg.getAllTrackedChanges({ types: ['ADDED'] })), ['Author A', 'Author C']);
  assert.deepEqual(await pkg.getAllTrackedChanges({ types: ['DELETED', 'Formatted'] }), []);
  assert.deepEqual(authorsOf(await pkg.getAllTrackedChanges({ authors: ['Author C'], kinds: ['RUN_INSERTION'], parts: ['/word/document.xml'] })), ['Author C']);
  assert.deepEqual(await pkg.getAllTrackedChanges({ parts: ['/word/footnotes.xml'] }), []);
  assert.deepEqual(authorsOf(await pkg.getAllTrackedChanges({ parts: [pkg.getMainDocumentPart()] })), ['Author A', 'Author C'], 'a part itself');
});

test('CR-011: a filter that is misread throws before anything is read or resolved', async () => {
  const pkg = await threeAuthors();
  await assert.rejects(() => pkg.acceptAllRevisions({ author: 'Author A' }), /Unknown tracked-change filter condition 'author'/);
  await assert.rejects(() => pkg.acceptAllRevisions({ kinds: ['RUN_INSERT'] }), /'kinds' has "RUN_INSERT"/);
  await assert.rejects(() => pkg.getAllTrackedChanges({ types: 'Added' }), /'types' is an array/);
  await assert.rejects(() => pkg.rejectAllRevisions({ from: 'yesterday' }), /'from' is not a date/);
  assert.throws(() => pkg.body.acceptAll({ within: 'x' }), TypeError, 'the range conditions are not here (D2)');
  assert.equal((await pkg.getAllTrackedChanges()).length, 3, 'nothing was resolved');
});

test('CR-011: kind, part and pieces; a kinds filter resolves a group in part, a deleted paragraph\'s text without its mark (docx4j U19)', async () => {
  const pkg = await WordprocessingMLPackage.load(await fixture('revisions/check22/22-deleted.docx'));
  const [first] = await pkg.getAllTrackedChanges();
  assert.deepEqual([first.type, first.kind, first.text, first.pieces.map((p) => p.kind), first.part], ['Deleted', 'DELETION', 'Two.\r', ['RUN_DELETION', 'PARAGRAPH_MARK_DELETION'], pkg.getMainDocumentPart()]);
  assert.equal(first.pieces[0].pieces[0], first.pieces[0], 'a change that is no group is its own one piece');
  const before = pkg.body.paragraphs.length;
  assert.equal(await pkg.acceptAllRevisions({ kinds: ['RUN_DELETION'] }), 2, 'the two changes with a deleted run');
  const left = await pkg.getAllTrackedChanges();
  assert.deepEqual(left.map((c) => c.kind), ['PARAGRAPH_MARK_DELETION', 'PARAGRAPH_MARK_DELETION', 'PARAGRAPH_MARK_DELETION'], 'the marks stay, each now a change of its own');
  assert.equal(pkg.body.paragraphs.length, before, 'no paragraph joined');
  assert.equal(pkg.body.paragraphs.find((p) => p.p.pPr?.rPr?.del)?.text, '', 'the deleted paragraph is empty, its mark still deleted');
});

test('CR-011: with a filter nothing is swept; with none, what no change owns is (a lone w:customXmlInsRangeStart)', async () => {
  for (const [filter, markers] of [[{ authors: ['Author A'] }, 1], [undefined, 0]]) {
    const pkg = await WordprocessingMLPackage.createPackage();
    pkg.getMainDocumentPart().setXml(`<w:document xmlns:w="${W}"><w:body>`
      + '<w:customXmlInsRangeStart w:id="7" w:author="Author A" w:date="2026-10-20T00:00:00Z"/>'
      + '<w:p><w:ins w:id="1" w:author="Author A" w:date="2026-10-20T00:00:00Z"><w:r><w:t>new</w:t></w:r></w:ins></w:p><w:sectPr/></w:body></w:document>');
    assert.equal((await pkg.getBody()).acceptAll(filter), 1);
    assert.equal((await pkg.getMainDocumentPart().getXml()).match(/customXmlInsRangeStart/g)?.length ?? 0, markers, JSON.stringify(filter));
  }
});

// docx4j's join (its CR-043, C10 and C10b): range markers between the two paragraphs go into the joined one
// where they stood. Before, the join stopped at the marker and only dropped the mark: found by the revisions
// goldens on check 20's broken moves (13-moveTo-no-ranges, a w:moveFromRangeEnd after the deleted paragraph)
test('CR-011: accepting a deleted mark joins across a bookmark end or a range end between the paragraphs', async () => {
  const A = 'w:author="Author A" w:date="2026-10-20T00:00:00Z"';
  const pkg = await WordprocessingMLPackage.createPackage();
  pkg.getMainDocumentPart().setXml(`<w:document xmlns:w="${W}"><w:body>`
    + `<w:p><w:pPr><w:rPr><w:del w:id="1" ${A}/></w:rPr></w:pPr><w:bookmarkStart w:id="0" w:name="b"/><w:r><w:t>One</w:t></w:r></w:p>`
    + '<w:bookmarkEnd w:id="0"/><w:moveFromRangeEnd w:id="5"/>'
    + '<w:p><w:r><w:t>Two</w:t></w:r></w:p><w:sectPr/></w:body></w:document>');
  assert.equal((await pkg.getBody()).acceptAll(), 1);
  assert.deepEqual(pkg.body.paragraphs.map((p) => p.text), ['OneTwo']);
  const xml = await pkg.getMainDocumentPart().getXml();
  assert.match(xml, /<w:p><w:bookmarkStart w:id="0" w:name="b"\/><w:r><w:t>One<\/w:t><\/w:r><w:bookmarkEnd w:id="0"\/><w:moveFromRangeEnd w:id="5"\/><w:r><w:t>Two<\/w:t><\/w:r><\/w:p>/);
});

/** A flat OPC package of a main part, headers and footers, and notes, each part's XML given. */
function flatPackage(parts) {
  const NS = `xmlns:w="${W}" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"`;
  const REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
  const RELS = 'application/vnd.openxmlformats-package.relationships+xml';
  const WML = 'application/vnd.openxmlformats-officedocument.wordprocessingml';
  const part = (name, type, xml) => `<pkg:part pkg:name="${name}" pkg:contentType="${type}"><pkg:xmlData>${xml}</pkg:xmlData></pkg:part>`;
  const rels = (r) => `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${r.map(([id, type, target]) => `<Relationship Id="${id}" Type="${REL}/${type}" Target="${target}"/>`).join('')}</Relationships>`;
  return '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><pkg:package xmlns:pkg="http://schemas.microsoft.com/office/2006/xmlPackage">'
    + part('/_rels/.rels', RELS, rels([['rId1', 'officeDocument', 'word/document.xml']]))
    + part('/word/_rels/document.xml.rels', RELS, rels(parts.slice(1).map(([id, type, name]) => [id, type, name])))
    + parts.map(([, type, name, xml]) => part(`/word/${name}`, `${WML}.${type === 'document' ? 'document.main' : type}+xml`, xml.replaceAll('NS', NS))).join('')
    + '</pkg:package>';
}

test('CR-011: headers and footers are listed in the order the sections reference them, then the others; a part with no markup is not read', async () => {
  const ins = (text) => `<w:p><w:ins w:id="${text.length}" w:author="Author A" w:date="2026-10-20T00:00:00Z"><w:r><w:t>${text}</w:t></w:r></w:ins></w:p>`;
  const flat = flatPackage([
    ['', 'document', 'document.xml', '<w:document NS><w:body>'
      + '<w:p><w:pPr><w:sectPr><w:footerReference w:type="default" r:id="rId4"/><w:headerReference w:type="default" r:id="rId3"/></w:sectPr></w:pPr><w:r><w:t>First section</w:t></w:r></w:p>'
      + '<w:p><w:r><w:t>Second section</w:t></w:r></w:p><w:sectPr><w:headerReference w:type="default" r:id="rId2"/></w:sectPr></w:body></w:document>'],
    ['rId2', 'header', 'header1.xml', `<w:hdr NS>${ins('h1')}</w:hdr>`],
    ['rId3', 'header', 'header2.xml', `<w:hdr NS>${ins('h2..')}</w:hdr>`],
    ['rId4', 'footer', 'footer1.xml', `<w:ftr NS>${ins('f1.')}</w:ftr>`],
    ['rId5', 'header', 'header3.xml', `<w:hdr NS>${ins('h3...')}</w:hdr>`],
    ['rId6', 'footer', 'footer2.xml', '<w:ftr NS><w:p><w:r><w:t>plain</w:t></w:r></w:p></w:ftr>'],
  ]);
  const pkg = await WordprocessingMLPackage.load(flat);
  const changes = await pkg.getAllTrackedChanges();
  assert.deepEqual(changes.map((c) => [c.part.partName.name, c.text]),
    [['/word/footer1.xml', 'f1.'], ['/word/header2.xml', 'h2..'], ['/word/header1.xml', 'h1'], ['/word/header3.xml', 'h3...']],
    'the first section\'s references in their order, then the second\'s, then the header no section references');
  const main = pkg.getMainDocumentPart();
  assert.equal(main.isUnmarshalled, false, 'the main part, which holds no revision, is read privately for the order');
  assert.equal(main.footerParts.find((p) => p.partName.name === '/word/footer2.xml').isUnmarshalled, false, 'a footer with no revision is not read');
  // acceptAllRevisions takes the same order: rejected, each story's insertion goes
  assert.equal(await pkg.rejectAllRevisions(), 4);
  assert.deepEqual(await pkg.getAllTrackedChanges(), []);
});

test('CR-011: a note whose reference a resolution took is no story any more, though it goes only on save', async () => {
  const flat = flatPackage([
    ['', 'document', 'document.xml', '<w:document NS><w:body><w:p><w:r><w:t>One</w:t></w:r>'
      + '<w:del w:id="90" w:author="Author A" w:date="2026-10-16T00:00:00Z"><w:r><w:footnoteReference w:id="1"/></w:r></w:del></w:p>'
      + '<w:p><w:r><w:footnoteReference w:id="2"/></w:r></w:p></w:body></w:document>'],
    ['rId2', 'footnotes', 'footnotes.xml', '<w:footnotes NS>'
      + '<w:footnote w:id="1"><w:p><w:ins w:id="91" w:author="Author B" w:date="2026-10-16T00:00:00Z"><w:r><w:t>in the note going</w:t></w:r></w:ins></w:p></w:footnote>'
      + '<w:footnote w:id="2"><w:p><w:ins w:id="92" w:author="Author B" w:date="2026-10-16T00:00:00Z"><w:r><w:t>in the note staying</w:t></w:r></w:ins></w:p></w:footnote></w:footnotes>'],
  ]);
  const pkg = await WordprocessingMLPackage.load(flat);
  assert.deepEqual((await pkg.getAllTrackedChanges()).map((c) => c.text), ['', 'in the note going', 'in the note staying']);
  assert.equal(await pkg.acceptAllRevisions({ authors: ['Author A'] }), 1);
  assert.deepEqual((await pkg.getAllTrackedChanges()).map((c) => c.text), ['in the note staying'], 'docx4j\'s listing, which has removed the note by now');
  assert.match(await pkg.getMainDocumentPart().footnotesPart.getXml(), /in the note going/, 'the entry itself goes on save (CR-002 section 44)');
  const back = await WordprocessingMLPackage.load(await pkg.save());
  assert.doesNotMatch(await back.getMainDocumentPart().footnotesPart.getXml(), /in the note going/);
});

// CR-002 section 54: comments as Word 365 resolves them (docx4j CR-043 section 15, d18693760 and
// a8bc6cda9). The fixtures are docx4j's (docx4j-core-tests revisions/, copied at a8bc6cda9): the editor's
// review-for-word.docx and Jason's Word 365 Reject All of it; docx4j-python's acceptance artefact 8 and
// Word 365's Accept All and Reject All of it; docx4j-25's probes U21 to U23 and Word 365's saves of them
// (Jason, 2026-10-21).
/** The main body as its paragraphs' text, and each comment as its text and the text it is on (Word renumbers comments), from the package as saved. */
const commentedOf = async (pkg) => {
  const body = await (await WordprocessingMLPackage.load(await pkg.save())).getBody();
  return {
    paragraphs: body.paragraphs.map((p) => p.text),
    comments: (await body.getComments()).map((c) => [c.content.trim(), c.getRanges().map((r) => r.text).join('|')]),
  };
};
const commentPartsOf = async (pkg) => {
  const main = (await WordprocessingMLPackage.load(await pkg.save())).getMainDocumentPart();
  return [main.commentsPart, main.commentsExtendedPart, main.commentsIdsPart, main.commentsExtensiblePart, main.peoplePart]
    .filter((part) => part !== undefined).map((part) => part.partName.name);
};

test('a comment whose range a resolution empties goes whole wherever its markers were, as Word 365 resolved them', async () => {
  // review-for-word: "Changed from arrears, as agreed." is on an inserted paragraph, every marker outside
  // its w:ins; Word 365's Reject All removed it, where Word 2010 and Word 15 kept it (section 38)
  const review = await WordprocessingMLPackage.load(await fixture('revisions/review/review-for-word.docx'));
  assert.ok((await commentedOf(review)).comments.some(([text]) => text === 'Changed from arrears, as agreed.'));
  await review.rejectAllRevisions();
  const word = await commentedOf(await WordprocessingMLPackage.load(await fixture('revisions/review/review-for-word-word365-rejected.docx')));
  assert.deepEqual(await commentedOf(review), word, 'review-for-word rejected: the text and the comments are Word 365\'s');
  assert.ok(!word.comments.some(([text]) => text === 'Changed from arrears, as agreed.'));
  // artefact 8: a comment on inserted "second", its range start, end and reference outside the w:ins
  for (const [verb, saved] of [['acceptAllRevisions', '8-word-accepted.docx'], ['rejectAllRevisions', '8-word-rejected.docx']]) {
    const pkg = await WordprocessingMLPackage.load(await fixture('revisions/python/artefact8/8-tracked-changes.docx'));
    await pkg[verb]();
    const theirs = await WordprocessingMLPackage.load(await fixture(`revisions/python/artefact8/${saved}`));
    assert.deepEqual(await commentedOf(pkg), await commentedOf(theirs), `artefact 8, ${verb}`);
    assert.deepEqual(await commentPartsOf(pkg), await commentPartsOf(theirs), `artefact 8, ${verb}: the comment parts Word kept`);
  }
  // U21: Accept All of a deletion whose comment's markers lie outside the w:del; the control comment stays
  const u21 = await WordprocessingMLPackage.load(await fixture('revisions/cr043/comments/c43-u21-accept-all-deletion-comment-outside.docx'));
  await u21.acceptAllRevisions();
  assert.deepEqual(await commentedOf(u21), await commentedOf(await WordprocessingMLPackage.load(await fixture('revisions/cr043/comments/c43-u21-word365-accepted.docx'))));
  assert.deepEqual((await commentedOf(u21)).comments, [['C43_U21_CONTROL', 'C43_U21_CONTROL_TEXT']]);
});

test('a comment whose range spans paragraphs goes whole once the joins have emptied it (U23); one still across a mark stays', async () => {
  const u23 = await WordprocessingMLPackage.load(await fixture('revisions/cr043/comments/c43-u23-reject-all-two-paragraph-insertion-commented.docx'));
  await u23.rejectAllRevisions();
  const word = await commentedOf(await WordprocessingMLPackage.load(await fixture('revisions/cr043/comments/c43-u23-word365-rejected.docx')));
  assert.deepEqual(await commentedOf(u23), word, 'the spanning comment went with the two inserted paragraphs, as Word 365\'s Reject All took it');
  assert.deepEqual(word.comments, [['C43_U23_CONTROL', 'C43_U23_AFTER_CONTROL']]);
  // through Body.rejectAll, which resolves the main story alone, the same
  const body = await WordprocessingMLPackage.load(await fixture('revisions/cr043/comments/c43-u23-reject-all-two-paragraph-insertion-commented.docx'));
  (await body.getBody()).rejectAll();
  assert.deepEqual(await commentedOf(body), word);
  // the inserted text rejected but not the marks: the range still crosses a paragraph mark, and the
  // comment stays (docx4j's U24, not measured)
  const marks = await WordprocessingMLPackage.load(await fixture('revisions/cr043/comments/c43-u23-reject-all-two-paragraph-insertion-commented.docx'));
  assert.equal(await marks.rejectAllRevisions({ kinds: ['RUN_INSERTION'] }), 1);
  assert.deepEqual((await commentedOf(marks)).comments.map(([text]) => text), ['C43_U23_SPANNING', 'C43_U23_CONTROL']);
});

test('with the last comment a resolution takes, the comment parts go, and people.xml once no tracked change is left (U22)', async () => {
  const name = 'revisions/cr043/comments/c43-u22-reject-one-last-comment-revisions-left.docx';
  const one = await WordprocessingMLPackage.load(await fixture(name));
  const changes = await one.getAllTrackedChanges();
  assert.deepEqual(changes.map((c) => c.type), ['Added', 'Deleted']);
  assert.equal(changes[0].reject(), true);
  const theirs = await WordprocessingMLPackage.load(await fixture('revisions/cr043/comments/c43-u22-word365-rejected-one.docx'));
  assert.deepEqual(await commentedOf(one), await commentedOf(theirs), 'the insertion rejected, as Word 365 rejected it alone');
  assert.deepEqual(await commentPartsOf(one), ['/word/people.xml'], 'the comment parts went with the only comment; people.xml stays while a deletion is tracked');
  assert.deepEqual(await commentPartsOf(theirs), ['/word/people.xml'], 'as in Word 365\'s save');
  // with nothing tracked left, people.xml goes too; so it did in Word 365's Reject All of artefact 8
  const all = await WordprocessingMLPackage.load(await fixture(name));
  await all.rejectAllRevisions();
  assert.deepEqual(await commentPartsOf(all), []);
  const back = await WordprocessingMLPackage.load(await all.save());
  for (const part of ['/word/comments.xml', '/word/commentsExtended.xml', '/word/commentsIds.xml', '/word/people.xml']) {
    assert.equal(back.parts.get(part), undefined, `${part} is gone`);
  }
  assert.doesNotMatch(await back.getMainDocumentPart().relationshipsPart.getXml(), /comments|people/, 'and the relationships to them');
  // the comments read before the save flush the removals: none is listed, and the parts have gone already
  const read = await WordprocessingMLPackage.load(await fixture(name));
  await read.rejectAllRevisions();
  assert.deepEqual(await (await read.getBody()).getComments(), []);
  assert.equal(read.getMainDocumentPart().commentsPart, undefined);
  // a removal creates no part: before, the entry's removal created the commentsExtended, commentsIds and
  // people parts a Word 2010 file lacks (the editor's measure-word2010.docx rejected, say)
  // (comment 1's start inside the w:ins, Word's form, which the rule before section 54 removed too)
  const ins = '<w:ins w:id="9" w:author="Author A" w:date="2026-10-21T00:00:00Z"><w:commentRangeStart w:id="1"/><w:r><w:t>inserted</w:t></w:r></w:ins>';
  const comment = (id, text) => `<w:comment w:id="${id}" w:author="Author B"><w:p><w:r><w:t>${text}</w:t></w:r></w:p></w:comment>`;
  const w2010 = await WordprocessingMLPackage.load(flatPackage([
    ['', 'document', 'document.xml', '<w:document NS><w:body>'
      + `<w:p><w:r><w:t xml:space="preserve">Kept </w:t></w:r>${ins}<w:commentRangeEnd w:id="1"/><w:r><w:commentReference w:id="1"/></w:r></w:p>`
      + '<w:p><w:commentRangeStart w:id="2"/><w:r><w:t>commented</w:t></w:r><w:commentRangeEnd w:id="2"/><w:r><w:commentReference w:id="2"/></w:r></w:p></w:body></w:document>'],
    ['rId2', 'comments', 'comments.xml', `<w:comments NS>${comment(1, 'Going')}${comment(2, 'Staying')}</w:comments>`],
  ]));
  await w2010.rejectAllRevisions();
  assert.deepEqual((await commentedOf(w2010)).comments, [['Staying', 'commented']]);
  assert.deepEqual(await commentPartsOf(w2010), ['/word/comments.xml'], 'the comments part, and no part it did not have');
});

// CR-002 section 76: what a tracked deletion's w:del is held by was read after its runs had gone into it, so it was its own
// parent, and an edit climbing from what replaced it never ended (`paragraph.text` set twice, from 0.6.0 to 0.9.0).
test('every w:del a tracked deletion makes is linked to what holds it, and the edits after it end (CR-002 section 76)', async () => {
  /** Every typed object whose PARENT isn't what holds it, by type. */
  const wrong = (root) => {
    const out = [];
    const walk = (value, owner) => {
      if (Array.isArray(value)) return value.forEach((v) => walk(v, owner));
      if (!value || typeof value !== 'object') return;
      if (value.name && 'value' in value) return walk(value.value, owner);
      if (!value.TYPE_NAME) return;
      if (owner && 'PARENT' in value && value.PARENT !== owner) out.push(`${value.TYPE_NAME} in ${owner.TYPE_NAME}`);
      for (const [key, v] of Object.entries(value)) if (key !== 'PARENT') walk(v, value);
    };
    walk(root);
    return out;
  };
  // in steps, the links looked at after each: a wrong one fails here, before an edit that would never end
  const EDITS = {
    'text set twice': ['two', (p) => { p.text = 'one'; }, (p) => { p.text = 'two'; }],
    'text set, then its start': ['Xone', (p) => { p.text = 'one'; }, (p) => p.insertText('X', 'Start')],
    'text set, then its end': ['oneX', (p) => { p.text = 'one'; }, (p) => p.insertText('X', 'End')],
    'a word replaced, and what replaced it': ['alpha C gamma', (p) => p.search('beta')[0].insertText('B', 'Replace'), (p) => p.search('B')[0].insertText('C', 'Replace')],
    'a word deleted, then text there': ['alpha Xgamma', (p) => p.search('beta ')[0].delete(), (p) => p.search('alpha ')[0].insertText('X', 'After')],
    'in a link': ['alpha b gamma', (p) => { p.search('beta')[0].hyperlink = 'https://example.com/'; }, (p) => p.search('eta')[0].insertText('X', 'Replace'), (p) => p.search('X')[0].delete()],
    // the same object twice: "alpha XY gamma" in 0.9.0, the editor's finding
    'in a control, by the same object': ['alpha Y gamma', (p) => { const c = p.search('beta')[0].insertContentControl('PlainText'); c.insertText('X', 'Replace'); c.insertText('Y', 'Replace'); }],
    'in a control': ['alpha Y gamma', (p) => p.search('beta')[0].insertContentControl('PlainText').insertText('X', 'Replace'), (p) => p.contentControls[0].insertText('Y', 'Replace')],
  };
  for (const [name, [expected, ...steps]] of Object.entries(EDITS)) {
    for (const other of [false, true]) {
      const pkg = await WordprocessingMLPackage.createPackage();
      const body = await pkg.getBody();
      if (other) { pkg.author = { name: 'Bob' }; pkg.changeTrackingMode = 'TrackAll'; }
      const p = body.insertParagraph('alpha beta gamma', 'End');
      pkg.author = { name: 'Ada' };
      pkg.changeTrackingMode = 'TrackAll';
      for (const [i, step] of steps.entries()) {
        step(p);
        assert.deepEqual(wrong(p.p), [], `${name}, ${other}, step ${i + 1}: linked`);
      }
      assert.equal(p.text, expected, `${name}, ${other}`);
    }
  }
});
